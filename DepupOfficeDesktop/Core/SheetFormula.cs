using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Runtime.CompilerServices;
using System.Text;
using System.Text.RegularExpressions;

namespace DepupOfficeDesktop.Core
{
    /// <summary>
    /// Mesin rumus gaya Excel — port langsung SheetFormula.kt (Android 4.4, "Editor Sheet tanpa batas") agar lembar
    /// yang dibuat/diedit di HP menghitung sama persis di PC. Diuji di SheetFormulaTests (port SheetFormulaTest.kt).
    ///
    /// Nilai: double, string, bool, <see cref="FErr"/>, atau null (sel kosong). Rumus diurai SEKALI menjadi pohon
    /// (disimpan per teks rumus), lalu dievaluasi — IF/IFERROR hanya menghitung cabang yang dipakai, seperti Excel.
    /// Hasil per sel disimpan sampai <see cref="Clear"/> (isi berubah). Rujukan melingkar = #SIKLUS!; rantai rumus
    /// sangat panjang dihitung bertahap dari atas. Berbeda dari JVM, stack overflow di .NET tidak bisa ditangkap,
    /// jadi kedalaman diperiksa dengan <see cref="RuntimeHelpers.EnsureSufficientExecutionStack"/>.
    /// </summary>
    public sealed class FormulaEngine
    {
        public interface ISource
        {
            string? Raw(int r, int c);
            int RowCount();
            int ColCount();
            /// <summary>Angka dari teks sel bergaya lokal ("Rp 15.000", "1.234,5"); null bila bukan angka.</summary>
            double? Number(string text);
        }

        public sealed class FErr
        {
            public string Code { get; }
            public FErr(string code) { Code = code; }
            public override string ToString() => Code;
        }

        private sealed class ErrEx : Exception { public readonly FErr Err; public ErrEx(FErr e) { Err = e; } }
        private sealed class DeepEx : Exception { }

        public static readonly FErr DIV0 = new("#DIV/0!"), VALUE = new("#VALUE!"), REF = new("#REF!"), NAME = new("#NAME?"),
            NA = new("#N/A"), NUM = new("#NUM!"), CIRC = new("#SIKLUS!"), ERROR = new("#ERROR!");
        private static readonly object NULL = new();
        private const int MAX_DEPTH = 1500;
        private const int MAX_NEST = 200;

        /// <summary>Fungsi yang dikenali (dipakai juga saat mengimpor: rumus dengan fungsi lain diimpor sebagai nilai).</summary>
        public static readonly HashSet<string> FUNCTIONS = new()
        {
            "SUM", "AVERAGE", "AVG", "MIN", "MAX", "COUNT", "COUNTA", "COUNTBLANK", "ABS", "ROUND", "ROUNDUP",
            "ROUNDDOWN", "INT", "MOD", "POWER", "SQRT", "PRODUCT", "SUMIF", "COUNTIF", "AVERAGEIF", "IF", "AND", "OR",
            "NOT", "IFERROR", "TRUE", "FALSE", "CONCAT", "CONCATENATE", "LEN", "UPPER", "LOWER", "PROPER", "TRIM",
            "LEFT", "RIGHT", "MID", "VALUE", "VLOOKUP", "HLOOKUP", "INDEX", "MATCH", "TODAY", "NOW", "DATE", "YEAR",
            "MONTH", "DAY", "ISBLANK", "ISNUMBER", "ISTEXT", "ISERROR", "PI"
        };

        private static readonly DateTime Epoch = new(1899, 12, 30, 0, 0, 0, DateTimeKind.Utc);

        /// <summary>Nomor seri tanggal Excel (1900) ↔ tanggal.</summary>
        public static double Serial(int y, int m, int d)
        {
            // seperti GregorianCalendar yang lenient: bulan/hari di luar rentang menggulir
            var t = new DateTime(1, 1, 1, 0, 0, 0, DateTimeKind.Utc).AddYears(Math.Clamp(y, 1, 9999) - 1).AddMonths(m - 1).AddDays(d - 1);
            return Math.Floor((t - Epoch).TotalDays);
        }

        public static int[] DateParts(double serial)
        {
            var t = Epoch.AddDays(Math.Floor(serial));
            return new[] { t.Year, t.Month, t.Day };
        }

        /// <summary>Rumus hanya memakai fungsi yang dikenali &amp; rujukan dalam lembar ini.</summary>
        public static bool Supported(string formula)
        {
            string f = formula.StartsWith('=') ? formula[1..] : formula;
            if (f.Contains('!') || f.Contains('[') || f.Contains('{')) return false;
            bool inStr = false;
            int i = 0;
            while (i < f.Length)
            {
                char ch = f[i];
                if (ch == '"') { inStr = !inStr; i++; continue; }
                if (!inStr && char.IsLetter(ch))
                {
                    int j = i;
                    while (j < f.Length && (char.IsLetterOrDigit(f[j]) || f[j] == '.' || f[j] == '_')) j++;
                    int k = j; while (k < f.Length && f[k] == ' ') k++;
                    if (k < f.Length && f[k] == '(' && !FUNCTIONS.Contains(f[i..j].ToUpperInvariant())) return false;
                    i = j; continue;
                }
                i++;
            }
            return !inStr;
        }

        // ---------- pohon rumus ----------

        private abstract class Node { }
        private sealed class NumN : Node { public readonly double V; public NumN(double v) { V = v; } }
        private sealed class StrN : Node { public readonly string V; public StrN(string v) { V = v; } }
        private sealed class BoolN : Node { public readonly bool V; public BoolN(bool v) { V = v; } }
        private sealed class ErrN : Node { public readonly FErr E; public ErrN(FErr e) { E = e; } }
        private sealed class RefN : Node { public readonly int R, C; public RefN(int r, int c) { R = r; C = c; } }
        private sealed class RangeN : Node { public readonly int R1, C1, R2, C2; public RangeN(int r1, int c1, int r2, int c2) { R1 = r1; C1 = c1; R2 = r2; C2 = c2; } }
        private sealed class Un : Node { public readonly char Op; public readonly Node A; public Un(char op, Node a) { Op = op; A = a; } }
        private sealed class Bin : Node { public readonly string Op; public readonly Node A, B; public Bin(string op, Node a, Node b) { Op = op; A = a; B = b; } }
        private sealed class Call : Node { public readonly string Name; public readonly List<Node> Args; public Call(string n, List<Node> a) { Name = n; Args = a; } }

        /// <summary>Rentang sebagai nilai argumen fungsi.</summary>
        private sealed class RangeV { public readonly int R1, C1, R2, C2; public RangeV(int r1, int c1, int r2, int c2) { R1 = r1; C1 = c1; R2 = r2; C2 = c2; } }

        private readonly ISource _src;
        private readonly Dictionary<string, Node> _trees = new();
        private readonly Dictionary<long, object> _cache = new();
        private readonly HashSet<long> _visiting = new();
        private int _depth;

        public FormulaEngine(ISource src) { _src = src; }

        public void Clear() => _cache.Clear();

        private static long Key(int r, int c) => ((long)r << 32) | (uint)c;

        /// <summary>Nilai sel (rumus dihitung).</summary>
        public object? Value(int r, int c)
        {
            if (TryCell(r, c, out var v)) return v;
            // rantai rumus sangat panjang: hitung rumus-rumus di atasnya dulu (berurutan), lalu coba lagi.
            // Dikerjakan SETELAH blok catch: di CoreCLR isi catch berjalan selagi frame-frame dalam masih ada di stack.
            for (int rr = 0; rr <= r; rr++)
            {
                int cols = _src.ColCount();
                for (int cc = 0; cc < cols; cc++)
                {
                    if (rr == r && cc >= c) break;
                    if (_src.Raw(rr, cc)?.StartsWith('=') == true) TryCell(rr, cc, out _);
                }
            }
            return TryCell(r, c, out v) ? v : ERROR;
        }

        private bool TryCell(int r, int c, out object? value)
        {
            try { value = CellValue(r, c); return true; }
            catch (Exception e) when (Deep(e)) { _visiting.Clear(); _depth = 0; value = null; return false; }
        }

        private object? CellValue(int r, int c)
        {
            if (r < 0 || c < 0) return REF;
            long k = Key(r, c);
            if (_cache.TryGetValue(k, out var hit)) return ReferenceEquals(hit, NULL) ? null : hit;
            string? raw = _src.Raw(r, c);
            object? v;
            if (string.IsNullOrEmpty(raw)) v = null;
            else if (!raw.StartsWith('=') || raw.Length == 1) v = Literal(raw);
            else
            {
                if (!_visiting.Add(k)) return CIRC;
                if (++_depth > MAX_DEPTH || !RuntimeHelpers.TryEnsureSufficientExecutionStack()) { _depth--; _visiting.Remove(k); throw new DeepEx(); }
                try { v = EvalCore(raw); } finally { _depth--; _visiting.Remove(k); }
            }
            _cache[k] = v ?? NULL;
            return v;
        }

        private object Literal(string raw)
        {
            if (_src.Number(raw) is double d) return d;
            return raw.Trim().ToUpperInvariant() switch { "TRUE" => true, "FALSE" => false, _ => raw };
        }

        /// <summary>Hitung teks rumus (tanpa sel asal) — mis. untuk pratinjau.</summary>
        public object? EvalFormula(string raw)
        {
            // panggilan dari luar (pratinjau): rumus yang terlalu dalam = #ERROR!, bukan pengecualian
            try { return EvalCore(raw); }
            catch (Exception e) when (Deep(e)) { _visiting.Clear(); _depth = 0; return ERROR; }
        }

        /// <summary>
        /// Rantai terlalu dalam (DeepEx / stack menipis) TIDAK ditangkap lalu dilempar ulang di sini: di .NET blok catch berjalan
        /// di atas stack yang sudah dalam, sehingga tangkap-lempar ulang di tiap tingkat rantai justru menghabiskan stack.
        /// </summary>
        private static bool Deep(Exception e) => e is DeepEx or InsufficientExecutionStackException;

        private object? EvalCore(string raw)
        {
            if (!_trees.TryGetValue(raw, out var tree))
            {
                try { tree = new Parser(raw[1..]).ParseAll(); } catch (Exception) { tree = new ErrN(ERROR); }
                _trees[raw] = tree;
            }
            try
            {
                var v = Eval(tree);
                return v is RangeV rv ? ScalarOf(rv) : v;
            }
            catch (ErrEx e) { return e.Err; }
            catch (Exception e) when (!Deep(e)) { return ERROR; }
        }

        // ---------- pengurai ----------

        private sealed class Parser
        {
            private readonly string _s;
            private int _p, _nest;
            private static readonly string[] Ops = { "<>", "<=", ">=", "=", "<", ">" };
            private static readonly string[] Errs = { "#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!" };

            public Parser(string s) { _s = s; }

            public Node ParseAll()
            {
                var n = Compare();
                Ws();
                if (_p < _s.Length) throw new ArgumentException("sisa: " + _s[_p..]);
                return n;
            }

            private void Ws() { while (_p < _s.Length && char.IsWhiteSpace(_s[_p])) _p++; }
            private bool Peek(string t) { Ws(); return _s.AsSpan(_p).StartsWith(t, StringComparison.Ordinal); }
            private bool Eat(string t) { if (Peek(t)) { _p += t.Length; return true; } return false; }

            private Node Compare()
            {
                // rumus bertingkat sangat dalam ("((((…") ditolak, bukan menghabiskan stack
                if (++_nest > MAX_NEST) throw new ArgumentException("terlalu dalam");
                try
                {
                    var a = Concat();
                    while (true)
                    {
                        var op = Ops.FirstOrDefault(Peek);
                        if (op == null) return a;
                        _p += op.Length;
                        a = new Bin(op, a, Concat());
                    }
                }
                finally { _nest--; }
            }

            private Node Concat()
            {
                var a = Add();
                while (Eat("&")) a = new Bin("&", a, Add());
                return a;
            }

            private Node Add()
            {
                var a = Mul();
                while (true)
                {
                    if (Eat("+")) a = new Bin("+", a, Mul());
                    else if (Eat("-")) a = new Bin("-", a, Mul());
                    else return a;
                }
            }

            private Node Mul()
            {
                var a = Pow();
                while (true)
                {
                    if (Eat("*")) a = new Bin("*", a, Pow());
                    else if (Eat("/")) a = new Bin("/", a, Pow());
                    else return a;
                }
            }

            private Node Pow()
            {
                var a = Unary();
                while (Eat("^")) a = new Bin("^", a, Unary());
                return a;
            }

            private Node Unary()
            {
                // "-" berturut-turut (---1) dihitung tanpa rekursi
                int neg = 0;
                while (true)
                {
                    if (Eat("-")) neg++;
                    else if (!Eat("+")) break;
                    if (neg > MAX_NEST) throw new ArgumentException("terlalu dalam");
                }
                var a = Primary();
                while (Eat("%")) a = new Un('%', a);
                for (int i = 0; i < neg; i++) a = new Un('-', a);
                return a;
            }

            private Node Primary()
            {
                Ws();
                if (_p >= _s.Length) throw new ArgumentException("kosong");
                char ch = _s[_p];
                if (ch == '(') { _p++; var n = Compare(); if (!Eat(")")) throw new ArgumentException(")"); return n; }
                if (ch == '"')
                {
                    _p++;
                    var sb = new StringBuilder();
                    while (_p < _s.Length)
                    {
                        if (_s[_p] == '"')
                        {
                            if (_p + 1 < _s.Length && _s[_p + 1] == '"') { sb.Append('"'); _p += 2; continue; }
                            _p++;
                            return new StrN(sb.ToString());
                        }
                        sb.Append(_s[_p]); _p++;
                    }
                    throw new ArgumentException("kutip");
                }
                if (char.IsDigit(ch) || ch == '.')
                {
                    int st = _p;
                    while (_p < _s.Length && (char.IsDigit(_s[_p]) || _s[_p] == '.')) _p++;
                    if (_p < _s.Length && (_s[_p] == 'E' || _s[_p] == 'e') && _p + 1 < _s.Length && (char.IsDigit(_s[_p + 1]) || _s[_p + 1] == '-' || _s[_p + 1] == '+'))
                    {
                        _p += 2; while (_p < _s.Length && char.IsDigit(_s[_p])) _p++;
                    }
                    if (!double.TryParse(_s[st.._p], NumberStyles.Float, CultureInfo.InvariantCulture, out var d)) throw new ArgumentException("angka");
                    return new NumN(d);
                }
                if (ch == '#')
                {
                    var code = Errs.FirstOrDefault(e => _p + e.Length <= _s.Length && string.Compare(_s, _p, e, 0, e.Length, StringComparison.OrdinalIgnoreCase) == 0)
                        ?? throw new ArgumentException("#");
                    _p += code.Length;
                    return new ErrN(new FErr(code));
                }
                if (ch == '$' || char.IsLetter(ch))
                {
                    int st = _p;
                    var a = Ref();
                    if (a != null)
                    {
                        if (Eat(":"))
                        {
                            var b = Ref() ?? throw new ArgumentException("rentang");
                            return new RangeN(a.Value.r, a.Value.c, b.r, b.c);
                        }
                        return new RefN(a.Value.r, a.Value.c);
                    }
                    _p = st;
                    while (_p < _s.Length && (char.IsLetterOrDigit(_s[_p]) || _s[_p] == '.' || _s[_p] == '_')) _p++;
                    string name = _s[st.._p].ToUpperInvariant();
                    if (Eat("("))
                    {
                        var args = new List<Node>();
                        if (!Eat(")"))
                        {
                            while (true)
                            {
                                Ws();
                                // argumen kosong (mis. VLOOKUP(a,b,2,)) = FALSE/0
                                args.Add(Peek(",") || Peek(")") ? new BoolN(false) : Compare());
                                if (Eat(",") || Eat(";")) continue;
                                if (Eat(")")) break;
                                throw new ArgumentException("argumen");
                            }
                        }
                        return new Call(name, args);
                    }
                    return name switch { "TRUE" => new BoolN(true), "FALSE" => new BoolN(false), _ => new ErrN(NAME) };
                }
                throw new ArgumentException("karakter " + ch);
            }

            /// <summary>Rujukan sel A1 / $A$1 pada posisi sekarang; null bila bukan.</summary>
            private (int r, int c)? Ref()
            {
                Ws();
                int st = _p;
                if (_p < _s.Length && _s[_p] == '$') _p++;
                int ls = _p;
                while (_p < _s.Length && char.IsLetter(_s[_p])) _p++;
                string letters = _s[ls.._p];
                if (letters.Length == 0 || letters.Length > 3) { _p = st; return null; }
                if (_p < _s.Length && _s[_p] == '$') _p++;
                int ds = _p;
                while (_p < _s.Length && char.IsDigit(_s[_p])) _p++;
                if (_p == ds || (_p < _s.Length && (_s[_p] == '(' || char.IsLetter(_s[_p]) || _s[_p] == '_'))) { _p = st; return null; }
                int col = 0;
                foreach (char c in letters) col = col * 26 + (char.ToUpperInvariant(c) - 'A' + 1);
                if (!int.TryParse(_s.AsSpan(ds, _p - ds), NumberStyles.None, CultureInfo.InvariantCulture, out int row) || row < 1) { _p = st; return null; }
                return (row - 1, col - 1);
            }
        }

        // ---------- evaluasi ----------

        private object? Eval(Node n)
        {
            RuntimeHelpers.EnsureSufficientExecutionStack();
            switch (n)
            {
                case NumN x: return x.V;
                case StrN x: return x.V;
                case BoolN x: return x.V;
                case ErrN x: throw new ErrEx(x.E);
                case RefN x: { var v = CellValue(x.R, x.C); if (v is FErr e) throw new ErrEx(e); return v; }
                case RangeN x: return new RangeV(Math.Min(x.R1, x.R2), Math.Min(x.C1, x.C2), Math.Max(x.R1, x.R2), Math.Max(x.C1, x.C2));
                case Un x: return x.Op == '-' ? -Num(Eval(x.A)) : Num(Eval(x.A)) / 100.0;
                case Bin x: return BinOp(x);
                case Call x: return CallFn(x.Name, x.Args);
                default: throw new ErrEx(ERROR);
            }
        }

        private object BinOp(Bin n)
        {
            var a = Scalar(Eval(n.A)); var b = Scalar(Eval(n.B));
            switch (n.Op)
            {
                case "+": return Num(a) + Num(b);
                case "-": return Num(a) - Num(b);
                case "*": return Num(a) * Num(b);
                case "/": { double d = Num(b); if (d == 0.0) throw new ErrEx(DIV0); return Num(a) / d; }
                case "^": { double v = Math.Pow(Num(a), Num(b)); if (double.IsNaN(v) || double.IsInfinity(v)) throw new ErrEx(NUM); return v; }
                case "&": return Str(a) + Str(b);
                default:
                    int cmp = CompareValues(a, b);
                    return n.Op switch { "=" => cmp == 0, "<>" => cmp != 0, "<" => cmp < 0, ">" => cmp > 0, "<=" => cmp <= 0, _ => cmp >= 0 };
            }
        }

        /// <summary>Urutan Excel: angka &lt; teks &lt; logika; teks tanpa membedakan huruf besar/kecil; kosong = 0 / "".</summary>
        private static int CompareValues(object? a, object? b)
        {
            object x = a ?? (b is string ? "" : 0.0);
            object y = b ?? (a is string ? "" : 0.0);
            static int Rank(object v) => v switch { double => 0, string => 1, _ => 2 };
            int ra = Rank(x), rb = Rank(y);
            if (ra != rb) return ra.CompareTo(rb);
            return x switch
            {
                double dx => dx.CompareTo((double)y),
                string sx => Math.Sign(string.CompareOrdinal(sx.ToLowerInvariant(), ((string)y).ToLowerInvariant())),
                _ => ((bool)x).CompareTo((bool)y)
            };
        }

        private object? ScalarOf(RangeV r)
        {
            if (r.R1 == r.R2 && r.C1 == r.C2)
            {
                var v = CellValue(r.R1, r.C1);
                if (v is FErr e) throw new ErrEx(e);
                return v;
            }
            throw new ErrEx(VALUE);
        }

        private object? Scalar(object? v) => v is RangeV r ? ScalarOf(r) : v;

        private double Num(object? v) => Scalar(v) switch
        {
            null => 0.0,
            double d => d,
            bool b => b ? 1.0 : 0.0,
            string s => string.IsNullOrWhiteSpace(s) ? 0.0 : _src.Number(s) ?? throw new ErrEx(VALUE),
            FErr e => throw new ErrEx(e),
            _ => throw new ErrEx(VALUE)
        };

        private string Str(object? v) => Scalar(v) switch
        {
            null => "",
            double d => FmtGeneral(d),
            bool b => b ? "TRUE" : "FALSE",
            FErr e => throw new ErrEx(e),
            var x => x.ToString() ?? ""
        };

        private bool Bool(object? v) => Scalar(v) switch
        {
            null => false,
            bool b => b,
            double d => d != 0.0,
            string s => s.ToUpperInvariant() switch { "TRUE" => true, "FALSE" => false, _ => throw new ErrEx(VALUE) },
            FErr e => throw new ErrEx(e),
            _ => throw new ErrEx(VALUE)
        };

        /// <summary>Seperti Excel: paling banyak 15 angka bermakna (0,1+0,2 = 0,3, bukan 0,30000000000000004).</summary>
        public static string FmtGeneral(double d)
        {
            if (d == Math.Floor(d) && Math.Abs(d) < 1e15) return ((long)d).ToString(CultureInfo.InvariantCulture);
            if (double.IsNaN(d) || double.IsInfinity(d)) return d.ToString(CultureInfo.InvariantCulture);
            string g = d.ToString("E14", CultureInfo.InvariantCulture);   // 15 angka bermakna: d.ddddddddddddddE+xxx
            int ePos = g.IndexOf('E');
            bool neg = g[0] == '-';
            string digits = g[(neg ? 1 : 0)..ePos].Replace(".", "").TrimEnd('0');
            int exp = int.Parse(g[(ePos + 1)..], CultureInfo.InvariantCulture);
            if (digits.Length == 0) return "0";
            // titik desimal sesudah angka pertama → geser sebanyak exp (toPlainString BigDecimal)
            int point = 1 + exp;
            string body = point <= 0 ? "0." + new string('0', -point) + digits
                : point >= digits.Length ? digits + new string('0', point - digits.Length)
                : digits[..point] + "." + digits[point..];
            return (neg ? "-" : "") + body;
        }

        /// <summary>Rentang dipotong ke area yang berisi (A1:A1000000 tidak menelusuri sejuta sel kosong).</summary>
        private void ForEachCell(RangeV r, Action<int, int, object?> f)
        {
            int bottom = Math.Min(r.R2, _src.RowCount() - 1), right = Math.Min(r.C2, _src.ColCount() - 1);
            for (int rr = r.R1; rr <= bottom; rr++) for (int cc = r.C1; cc <= right; cc++) f(rr, cc, CellValue(rr, cc));
        }

        /// <summary>Angka dari argumen agregat: di dalam rentang hanya sel angka; argumen langsung dikonversi.</summary>
        private List<double> Numbers(List<Node> args)
        {
            var output = new List<double>();
            foreach (var a in args)
            {
                // rujukan satu sel diperlakukan seperti rentang: teks di dalamnya diabaikan (SUM(A1) dengan A1 teks = 0)
                if (a is RefN rn)
                {
                    switch (CellValue(rn.R, rn.C)) { case double d: output.Add(d); break; case FErr e: throw new ErrEx(e); }
                    continue;
                }
                switch (Eval(a))
                {
                    case RangeV rv:
                        ForEachCell(rv, (_, _, x) => { if (x is double d) output.Add(d); else if (x is FErr e) throw new ErrEx(e); });
                        break;
                    case null: break;
                    case var v: output.Add(Num(v)); break;
                }
            }
            return output;
        }

        private double ArgNum(List<Node> args, int i, double? def = null) =>
            i < args.Count ? Num(Eval(args[i])) : def ?? throw new ErrEx(VALUE);

        private string ArgStr(List<Node> args, int i) => i < args.Count ? Str(Eval(args[i])) : throw new ErrEx(VALUE);

        private RangeV Range(Node n) => Eval(n) as RangeV ?? throw new ErrEx(VALUE);

        private static Node Arg(List<Node> a, int i) => i < a.Count ? a[i] : throw new ErrEx(VALUE);

        private static double RoundTo(double v, int digits, int mode)
        {
            double f = Math.Pow(10.0, digits);
            double x = v * f, ax = Math.Abs(x), sign = Math.Sign(x);
            double r = mode switch
            {
                0 => Math.Floor(ax + 0.5) * sign,               // Math.round Java: setengah ke atas
                1 => Math.Ceiling(ax - 1e-9) * sign,
                _ => Math.Floor(ax + 1e-9) * sign
            };
            return r / f;
        }

        /// <summary>Kriteria SUMIF/COUNTIF: "&gt;100", "&lt;&gt;x", "=teks", "teks*" (wildcard), atau nilai langsung.</summary>
        private Func<object?, bool> Criteria(object? c)
        {
            if (c is double cd) return v => v is double d && d == cd;
            if (c is bool cb) return v => v is bool b && b == cb;
            string s = c?.ToString() ?? "";
            string op = new[] { "<>", "<=", ">=", "=", "<", ">" }.FirstOrDefault(s.StartsWith) ?? "";
            string rest = s[op.Length..];
            if (_src.Number(rest) is double n)
                return v =>
                {
                    double? x = v switch { double d => d, string t => _src.Number(t), _ => null };
                    return op switch
                    {
                        "" or "=" => x == n,
                        "<>" => x != n,
                        "<" => x < n,
                        ">" => x > n,
                        "<=" => x <= n,
                        _ => x >= n
                    };
                };
            var rx = new Regex(Wildcard(rest), RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
            return v =>
            {
                string t = v switch { null => "", double d => FmtGeneral(d), bool b => b ? "TRUE" : "FALSE", _ => v.ToString() ?? "" };
                switch (op)
                {
                    case "<>": return !rx.IsMatch(t);
                    case "": case "=": return rest.Length == 0 && op == "=" ? t.Length == 0 : rx.IsMatch(t);
                    default:
                        int cmp = string.CompareOrdinal(t.ToLowerInvariant(), rest.ToLowerInvariant());
                        return op switch { "<" => cmp < 0, ">" => cmp > 0, "<=" => cmp <= 0, _ => cmp >= 0 };
                }
            };
        }

        /// <summary>Pola Excel (* = apa saja, ? = satu huruf, ~ = karakter berikutnya apa adanya) → regex.</summary>
        private static string Wildcard(string p)
        {
            var sb = new StringBuilder("^");
            for (int i = 0; i < p.Length; i++)
            {
                char ch = p[i];
                if (ch == '~' && i + 1 < p.Length) { sb.Append(Regex.Escape(p[i + 1].ToString())); i++; }
                else if (ch == '*') sb.Append(".*");
                else if (ch == '?') sb.Append('.');
                else sb.Append(Regex.Escape(ch.ToString()));
            }
            return sb.Append(@"\z").ToString();
        }

        private static string Proper(string s) =>
            string.Join(" ", s.ToLowerInvariant().Split(' ').Select(w => w.Length == 0 ? w : char.ToUpperInvariant(w[0]) + w[1..]));

        private object? CallFn(string name, List<Node> a)
        {
            switch (name)
            {
                case "IF":
                    return Bool(Eval(Arg(a, 0))) ? (a.Count > 1 ? Scalar(Eval(a[1])) : true) : (a.Count > 2 ? Scalar(Eval(a[2])) : false);
                case "IFERROR":
                    try { var v = Scalar(Eval(a[0])); if (v is FErr e) throw new ErrEx(e); return v; }
                    catch (ErrEx) { return a.Count > 1 ? Scalar(Eval(a[1])) : ""; }
                case "ISERROR":
                    try { return Scalar(Eval(a[0])) is FErr; } catch (ErrEx) { return true; }
            }
            switch (name)
            {
                case "SUM": return Numbers(a).Sum();
                case "AVERAGE": case "AVG": { var l = Numbers(a); if (l.Count == 0) throw new ErrEx(DIV0); return l.Sum() / l.Count; }
                case "MIN": { var l = Numbers(a); return l.Count == 0 ? 0.0 : l.Min(); }
                case "MAX": { var l = Numbers(a); return l.Count == 0 ? 0.0 : l.Max(); }
                case "PRODUCT": return Numbers(a).Aggregate(1.0, (x, y) => x * y);
                case "COUNT":
                {
                    int n = 0;
                    foreach (var x in a)
                    {
                        object? v;
                        try { v = Eval(x); } catch (ErrEx) { v = null; }
                        switch (v)
                        {
                            case RangeV rv: ForEachCell(rv, (_, _, y) => { if (y is double) n++; }); break;
                            case double: n++; break;
                            case string s: if (_src.Number(s) != null) n++; break;
                        }
                    }
                    return (double)n;
                }
                case "COUNTA":
                {
                    int n = 0;
                    foreach (var x in a)
                        switch (Eval(x))
                        {
                            case RangeV rv: ForEachCell(rv, (_, _, y) => { if (y != null && !(y is string s && s.Length == 0)) n++; }); break;
                            case null: break;
                            default: n++; break;
                        }
                    return (double)n;
                }
                case "COUNTBLANK":
                {
                    var r = Range(a[0]); int filled = 0;
                    ForEachCell(r, (_, _, y) => { if (y != null && !(y is string s && s.Length == 0)) filled++; });
                    return (double)(r.R2 - r.R1 + 1) * (r.C2 - r.C1 + 1) - filled;
                }
                case "ABS": return Math.Abs(ArgNum(a, 0));
                case "ROUND": return RoundTo(ArgNum(a, 0), (int)ArgNum(a, 1, 0.0), 0);
                case "ROUNDUP": return RoundTo(ArgNum(a, 0), (int)ArgNum(a, 1, 0.0), 1);
                case "ROUNDDOWN": return RoundTo(ArgNum(a, 0), (int)ArgNum(a, 1, 0.0), 2);
                case "INT": return Math.Floor(ArgNum(a, 0));
                case "MOD": { double d = ArgNum(a, 1); if (d == 0.0) throw new ErrEx(DIV0); double x = ArgNum(a, 0); return x - d * Math.Floor(x / d); }
                case "POWER": return Math.Pow(ArgNum(a, 0), ArgNum(a, 1));
                case "SQRT": { double x = ArgNum(a, 0); if (x < 0) throw new ErrEx(NUM); return Math.Sqrt(x); }
                case "PI": return Math.PI;
                case "SUMIF": case "AVERAGEIF": case "COUNTIF":
                {
                    var r = Range(a[0]); var test = Criteria(Scalar(Eval(a[1])));
                    var sumR = name != "COUNTIF" && a.Count > 2 ? Range(a[2]) : r;
                    double total = 0.0; int n = 0;
                    ForEachCell(r, (rr, cc, v) =>
                    {
                        if (!test(v)) return;
                        n++;
                        if (name != "COUNTIF" && CellValue(sumR.R1 + (rr - r.R1), sumR.C1 + (cc - r.C1)) is double t) total += t;
                    });
                    return name switch { "COUNTIF" => (double)n, "SUMIF" => total, _ => n == 0 ? throw new ErrEx(DIV0) : total / n };
                }
                case "AND":
                {
                    bool all = true;
                    foreach (var x in a)
                        if (Eval(x) is RangeV rv) ForEachCell(rv, (_, _, y) => { if (y is bool b && !b || y is double d && d == 0.0) all = false; });
                        else if (!Bool(Eval(x))) all = false;
                    return all;
                }
                case "OR":
                {
                    bool any = false;
                    foreach (var x in a)
                        if (Eval(x) is RangeV rv) ForEachCell(rv, (_, _, y) => { if (y is bool b && b || y is double d && d != 0.0) any = true; });
                        else if (Bool(Eval(x))) any = true;
                    return any;
                }
                case "NOT": return !Bool(Eval(a[0]));
                case "TRUE": return true;
                case "FALSE": return false;
                case "CONCAT": case "CONCATENATE":
                {
                    var sb = new StringBuilder();
                    foreach (var x in a)
                        if (Eval(x) is RangeV rv) ForEachCell(rv, (_, _, y) => { if (y is FErr e) throw new ErrEx(e); sb.Append(Str(y)); });
                        else sb.Append(Str(Eval(x)));
                    return sb.ToString();
                }
                case "LEN": return (double)ArgStr(a, 0).Length;
                case "UPPER": return ArgStr(a, 0).ToUpperInvariant();
                case "LOWER": return ArgStr(a, 0).ToLowerInvariant();
                case "PROPER": return Proper(ArgStr(a, 0));
                case "TRIM": return Regex.Replace(ArgStr(a, 0).Trim(), " +", " ");
                case "LEFT": { string s = ArgStr(a, 0); int n = Math.Max(0, (int)ArgNum(a, 1, 1.0)); return s[..Math.Min(n, s.Length)]; }
                case "RIGHT": { string s = ArgStr(a, 0); int n = Math.Max(0, (int)ArgNum(a, 1, 1.0)); return s[Math.Max(0, s.Length - n)..]; }
                case "MID":
                {
                    string s = ArgStr(a, 0); int st = (int)ArgNum(a, 1), n = (int)ArgNum(a, 2);
                    if (st < 1 || n < 0) throw new ErrEx(VALUE);
                    return st > s.Length ? "" : s.Substring(st - 1, Math.Min(s.Length, st - 1 + n) - (st - 1));
                }
                case "VALUE": return Num(Eval(a[0]));
                case "VLOOKUP": case "HLOOKUP":
                {
                    var key = Scalar(Eval(a[0])); var t = Range(a[1]); int idx = (int)ArgNum(a, 2);
                    bool approx = a.Count > 3 ? Bool(Eval(a[3])) : true;
                    bool vert = name == "VLOOKUP";
                    int n = vert ? Math.Min(t.R2, _src.RowCount() - 1) - t.R1 + 1 : Math.Min(t.C2, _src.ColCount() - 1) - t.C1 + 1;
                    if (idx < 1 || idx > (vert ? t.C2 - t.C1 + 1 : t.R2 - t.R1 + 1)) throw new ErrEx(REF);
                    int hit = -1;
                    for (int i = 0; i < n; i++)
                    {
                        var v = vert ? CellValue(t.R1 + i, t.C1) : CellValue(t.R1, t.C1 + i);
                        int cmp = v == null ? 1 : CompareValues(v, key);
                        if (cmp == 0) { hit = i; break; }
                        if (approx) { if (cmp < 0 && v != null) hit = i; else if (cmp > 0 && v != null) break; }
                    }
                    if (hit < 0) throw new ErrEx(NA);
                    return vert ? CellValue(t.R1 + hit, t.C1 + idx - 1) : CellValue(t.R1 + idx - 1, t.C1 + hit);
                }
                case "INDEX":
                {
                    var t = Range(a[0]); int r = (int)ArgNum(a, 1), c = (int)ArgNum(a, 2, 1.0);
                    int rr = t.R1 == t.R2 && a.Count == 2 ? 1 : r;
                    int cc = t.R1 == t.R2 && a.Count == 2 ? r : c;
                    if (rr < 1 || cc < 1 || t.R1 + rr - 1 > t.R2 || t.C1 + cc - 1 > t.C2) throw new ErrEx(REF);
                    return CellValue(t.R1 + rr - 1, t.C1 + cc - 1);
                }
                case "MATCH":
                {
                    var key = Scalar(Eval(a[0])); var t = Range(a[1]); int type = (int)ArgNum(a, 2, 1.0);
                    bool vert = t.C1 == t.C2;
                    int n = vert ? Math.Min(t.R2, _src.RowCount() - 1) - t.R1 + 1 : Math.Min(t.C2, _src.ColCount() - 1) - t.C1 + 1;
                    int hit = -1;
                    for (int i = 0; i < n; i++)
                    {
                        var v = vert ? CellValue(t.R1 + i, t.C1) : CellValue(t.R1, t.C1 + i);
                        if (v == null) continue;
                        int cmp = CompareValues(v, key);
                        if (type == 0) { if (cmp == 0) { hit = i; break; } }
                        else if (type > 0) { if (cmp <= 0) hit = i; else break; }
                        else { if (cmp >= 0) hit = i; else break; }
                    }
                    if (hit < 0) throw new ErrEx(NA);
                    return (double)(hit + 1);
                }
                case "TODAY": { var now = DateTime.Now; return Serial(now.Year, now.Month, now.Day); }
                case "NOW": { var now = DateTime.Now; return Serial(now.Year, now.Month, now.Day) + (now.Hour * 3600 + now.Minute * 60 + now.Second) / 86400.0; }
                case "DATE": return Serial((int)ArgNum(a, 0), (int)ArgNum(a, 1), (int)ArgNum(a, 2));
                case "YEAR": return (double)DateParts(ArgNum(a, 0))[0];
                case "MONTH": return (double)DateParts(ArgNum(a, 0))[1];
                case "DAY": return (double)DateParts(ArgNum(a, 0))[2];
                case "ISBLANK": return Scalar(Eval(a[0])) == null;
                case "ISNUMBER": try { return Scalar(Eval(a[0])) is double; } catch (ErrEx) { return false; }
                case "ISTEXT": try { return Scalar(Eval(a[0])) is string; } catch (ErrEx) { return false; }
                default: throw new ErrEx(NAME);
            }
        }
    }
}
