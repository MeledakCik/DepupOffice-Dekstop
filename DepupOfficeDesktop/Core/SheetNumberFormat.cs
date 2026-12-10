using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using DepupOfficeDesktop.Core.Office;

namespace DepupOfficeDesktop.Core
{
    /// <summary>
    /// Format angka sel editor Sheet. Kodenya kode format Excel yang sama dengan styles.xml (null = Umum) dan tampil lewat
    /// <see cref="NumFmt"/> dengan aturan Indonesia: titik ribuan, koma desimal, nama bulan &amp; hari bahasa Indonesia.
    /// Termasuk ketikan di sel bertanggal / berpersen ("10/12/2026", "15%") dan format yang dikenali dari angka berhias yang
    /// diketik apa adanya ("Rp 15.000") agar tetap tampil sama setelah disimpan sebagai angka .xlsx.
    /// </summary>
    public static class SheetFormat
    {
        public const string Number = "#,##0.00", Thousands = "#,##0", Percent = "0%", ShortDate = "dd/mm/yyyy",
            LongDate = "d mmmm yyyy", Time = "hh:mm", Text = "@";

        /// <summary>Kelompok format; urutannya sama dengan kotak "Format angka" di pita.</summary>
        public enum Kind { General, Number, Currency, Percent, ShortDate, LongDate, Time, Text, Custom }

        private static readonly CultureInfo Inv = CultureInfo.InvariantCulture;

        /// <summary>Mata uang dengan simbol pilihan: Rupiah tanpa desimal (Rp1.500.000), simbol lain dua desimal ($1.500,00).</summary>
        public static string Currency(string? symbol)
        {
            string s = string.IsNullOrWhiteSpace(symbol) ? "Rp" : symbol.Trim().Replace("\"", "");
            return s.Equals("Rp", StringComparison.OrdinalIgnoreCase) ? "\"Rp\"#,##0" : $"\"{s}\"#,##0.00";
        }

        /// <summary>Nilai dengan kode format (aturan Indonesia). <paramref name="color"/> = warna bagian ([Red]) sebagai RGB.</summary>
        public static string Display(double v, string code, out int? color)
        {
            try
            {
                var (text, c) = NumFmt.Format(v, code, false, NumLocale.Indonesian);
                color = c;
                return text;
            }
            catch (Exception ex) when (ex is not OutOfMemoryException)
            {
                // kode kustom yang rusak: angkanya tetap tampil
                color = null;
                return NumFmt.Format(v, "General", false, NumLocale.Indonesian).Text;
            }
        }

        public static string Display(double v, string code) => Display(v, code, out _);

        /// <summary>Teks sel lewat bagian teks kode format (bagian ke-4 atau "@"), selain itu apa adanya.</summary>
        public static string DisplayText(string text, string code) => NumFmt.FormatText(text, code);

        /// <summary>Kelompok kode format untuk kotak pilihan di pita (seperti kotak Format Angka Excel).</summary>
        public static Kind KindOf(string? code)
        {
            if (string.IsNullOrWhiteSpace(code) || code.Equals("General", StringComparison.OrdinalIgnoreCase)) return Kind.General;
            if (code.Trim() == Text) return Kind.Text;
            string first = Sections(code)[0];
            string plain = Plain(first);
            if (NumFmt.IsDateCode(code))
            {
                string low = plain.ToLowerInvariant();
                bool date = low.Contains('y') || low.Contains('d') || (low.Contains('m') && !low.Contains('h') && !low.Contains('s'));
                if (!date) return Kind.Time;
                return low.Contains("mmm") || low.Contains("ddd") ? Kind.LongDate : Kind.ShortDate;
            }
            if (plain.Contains('%')) return Kind.Percent;
            if (HasCurrency(first)) return Kind.Currency;
            // Angka = hanya slot angka, pemisah, tanda & kurung (warna/kondisi [..] boleh); ilmiah, pecahan, bersatuan = Kustom
            bool plainNumber = plain.IndexOfAny(DigitSlots) >= 0 && first.IndexOf('"') < 0
                && plain.All(ch => ch is '0' or '#' or '?' or '.' or ',' or '-' or '(' or ')' or ' ' or '+');
            return plainNumber ? Kind.Number : Kind.Custom;
        }

        private static readonly char[] DigitSlots = { '0', '#', '?' };
        private static readonly Regex LocaleOnly = new(@"\[\$-[^\]]*\]", RegexOptions.CultureInvariant);

        private static bool HasCurrency(string section)
        {
            string s = LocaleOnly.Replace(section, "");   // [$-421] hanya bahasa, bukan mata uang
            return s.Contains("Rp", StringComparison.OrdinalIgnoreCase) || s.Contains("IDR", StringComparison.OrdinalIgnoreCase)
                || s.IndexOfAny(new[] { '$', '€', '£', '¥' }) >= 0;
        }

        // ---------- ketikan & teks sunting ----------

        /// <summary>
        /// Teks yang disunting untuk sel bertanggal / berpersen, seperti Excel: 46366 → "10/12/2026" (ditambah jam bila ada),
        /// 0,15 → "15%". Isi lain, dan semua sel Umum, disunting apa adanya.
        /// </summary>
        public static string EditText(string valStr, string? code, string? currency = null)
        {
            if (code == null || valStr.Length == 0 || valStr.TrimStart().StartsWith('=')) return valStr;
            if (SheetNumber.Parse(valStr, currency) is not double v) return valStr;
            if (NumFmt.IsDateCode(code))
            {
                if (v < 0 || v >= 2958466) return valStr;
                long secs = (long)Math.Round(v * 86400, MidpointRounding.AwayFromZero);
                long day = secs / 86400, tod = secs % 86400;
                bool timeOnly = day == 0 && KindOf(code) == Kind.Time;
                string date = timeOnly ? "" : Display(day, ShortDate);
                string time = tod == 0 && !timeOnly ? "" : Display(tod / 86400.0, tod % 60 != 0 ? "hh:mm:ss" : "hh:mm");
                return (date + " " + time).Trim();
            }
            // "1,155%" akan terbaca 1155% (koma + tepat 3 angka = pemisah ribuan) → FromInvariant menjadikannya "1,1550%"
            if (KindOf(code) == Kind.Percent) return SheetNumber.FromInvariant((v * 100).ToString("0.##########", Inv)) + "%";
            return valStr;
        }

        /// <summary>
        /// Ketikan di sel bertanggal / berpersen menjadi angkanya, seperti Excel: "10/12/2026", "10-12-2026 14:30",
        /// "2026-12-10", "10 Desember 2026", "14:30", "15%" (juga "15" → 15%). null = disimpan apa adanya.
        /// </summary>
        public static double? ParseInput(string text, string? code, string? currency = null)
        {
            if (code == null) return null;
            string t = text.Trim();
            if (t.Length == 0 || t.StartsWith('=')) return null;
            if (NumFmt.IsDateCode(code)) return ParseDateTime(t);
            if (KindOf(code) == Kind.Percent)
            {
                if (t.EndsWith('%')) return SheetNumber.Parse(t[..^1].TrimEnd(), currency) is double p ? p / 100 : null;
                // sel persen: 15 berarti 15%, 0,15 juga 15% (aturan Excel)
                if (SheetNumber.Parse(t, currency) is double n) return Math.Abs(n) >= 1 ? n / 100 : n;
            }
            return null;
        }

        /// <summary>Angka sebagai isi sel editor (koma desimal, dibaca <see cref="SheetNumber.Parse"/> kembali persis sama).</summary>
        public static string ValueText(double v) => SheetNumber.FromInvariant(v.ToString("R", Inv));

        private static readonly Regex DayMonthYear = new(@"^(\d{1,2})[/.\-](\d{1,2})[/.\-](\d{4}|\d{2})(?:\s+(.+))?$", RegexOptions.CultureInvariant);
        private static readonly Regex IsoDate = new(@"^(\d{4})-(\d{1,2})-(\d{1,2})(?:[T\s]+(.+))?$", RegexOptions.CultureInvariant);
        private static readonly Regex NamedDate = new(@"^(?:[A-Za-z']+,?\s+)?(\d{1,2})\s+([A-Za-z]+)\.?\s+(\d{4})(?:\s+(.+))?$", RegexOptions.CultureInvariant);
        private static readonly Regex ClockTime = new(@"^(\d{1,2})[:.](\d{2})(?:[:.](\d{2}))?\s*([AaPp][Mm])?$", RegexOptions.CultureInvariant);

        /// <summary>Tanggal (hari/bulan/tahun, ISO, atau nama bulan Indonesia/Inggris), boleh disusul jam; atau jam saja.</summary>
        public static double? ParseDateTime(string text)
        {
            string t = text.Trim();
            int y, mo, d;
            string? rest;
            Match m;
            if ((m = IsoDate.Match(t)).Success)
            {
                y = int.Parse(m.Groups[1].Value, Inv); mo = int.Parse(m.Groups[2].Value, Inv); d = int.Parse(m.Groups[3].Value, Inv);
            }
            else if ((m = DayMonthYear.Match(t)).Success)
            {
                d = int.Parse(m.Groups[1].Value, Inv); mo = int.Parse(m.Groups[2].Value, Inv); y = int.Parse(m.Groups[3].Value, Inv);
                if (m.Groups[3].Value.Length == 2) y += y < 30 ? 2000 : 1900;   // seperti Excel: 00–29 → 20xx
            }
            else if ((m = NamedDate.Match(t)).Success)
            {
                d = int.Parse(m.Groups[1].Value, Inv); mo = MonthOf(m.Groups[2].Value); y = int.Parse(m.Groups[3].Value, Inv);
            }
            else return ClockOf(t);
            rest = m.Groups[4].Success ? m.Groups[4].Value : null;
            if (y < 1900 || y > 9999 || mo < 1 || mo > 12 || d < 1 || d > DateTime.DaysInMonth(y, mo)) return null;
            double serial = FormulaEngine.Serial(y, mo, d);
            if (rest == null) return serial;
            return ClockOf(rest) is double time ? serial + time : null;
        }

        private static double? ClockOf(string text)
        {
            var m = ClockTime.Match(text.Trim());
            if (!m.Success) return null;
            int h = int.Parse(m.Groups[1].Value, Inv), mi = int.Parse(m.Groups[2].Value, Inv);
            int s = m.Groups[3].Success ? int.Parse(m.Groups[3].Value, Inv) : 0;
            if (m.Groups[4].Success)
            {
                if (h < 1 || h > 12) return null;
                h = h % 12 + (char.ToUpperInvariant(m.Groups[4].Value[0]) == 'P' ? 12 : 0);
            }
            if (h > 23 || mi > 59 || s > 59) return null;
            return (h * 3600 + mi * 60 + s) / 86400.0;
        }

        private static int MonthOf(string name)
        {
            string n = name.ToLowerInvariant();
            foreach (var loc in new[] { NumLocale.Indonesian, NumLocale.Invariant })
                for (int i = 0; i < 12; i++)
                    if (n == loc.Months[i].ToLowerInvariant() || n == loc.MonthsShort[i].ToLowerInvariant()) return i + 1;
            return n switch { "agt" or "ags" => 8, "sept" => 9, "peb" or "pebruari" => 2, "nop" or "nopember" => 11, _ => 0 };
        }

        // ---------- format dari angka berhias ----------

        /// <summary>
        /// Format yang membuat angka berhias yang diketik apa adanya ("Rp 15.000", "1.500.000", "1,50") tampil sama setelah
        /// disimpan sebagai angka di .xlsx. null = Umum sudah sama (angka polos, desimal biasa) atau bukan angka.
        /// </summary>
        public static string? Infer(string raw, string? currency = null)
        {
            string s = raw.Trim();
            if (s.Length == 0 || s.StartsWith('=') || SheetNumber.Parse(s, currency) is not double) return null;
            if (s[0] is '-' or '+') s = s[1..].TrimStart();
            string? symbol = null;
            bool gap = false;
            foreach (var c in new[] { currency?.Trim(), "Rp", "IDR", "$", "€" })
            {
                if (string.IsNullOrEmpty(c) || !s.StartsWith(c, StringComparison.OrdinalIgnoreCase)) continue;
                symbol = s[..c.Length];
                s = s[c.Length..];
                gap = s.Length > 0 && char.IsWhiteSpace(s[0]);
                s = s.Trim();
                break;
            }
            if (s.Length > 0 && s[0] is '-' or '+') s = s[1..].TrimStart();
            if (s.Length == 0 || !s.All(ch => char.IsDigit(ch) || ch is '.' or ','))
                return null;   // berpangkat atau berspasi: Umum
            // pemisah ribuan / desimal: aturan yang sama dengan SheetNumber.Parse
            bool grouped;
            int decimals;
            bool dot = s.Contains('.'), comma = s.Contains(',');
            if (dot && comma)
            {
                int last = Math.Max(s.LastIndexOf('.'), s.LastIndexOf(','));
                grouped = true;
                decimals = s.Length - last - 1;
            }
            else if (dot || comma)
            {
                char sep = dot ? '.' : ',';
                int groups = s.Count(ch => ch == sep), last = s.LastIndexOf(sep), dec = s.Length - last - 1;
                string intPart = s[..s.IndexOf(sep)];
                bool cannotBeThousands = intPart.Length == 0 || intPart == "0" || intPart.Length > 3;
                bool isDecimal = groups == 1 && (cannotBeThousands || (dot ? dec != 3 : dec is (>= 1 and <= 2) or >= 4));
                grouped = !isDecimal;
                decimals = isDecimal ? dec : 0;
            }
            else { grouped = false; decimals = 0; }
            // angka polos tanpa nol di belakang koma: Umum menampilkannya sama persis
            if (symbol == null && !grouped && (decimals == 0 || !s.EndsWith('0'))) return null;
            string num = (grouped ? "#,##0" : "0") + (decimals > 0 ? "." + new string('0', Math.Min(decimals, 10)) : "");
            return symbol == null ? num : $"\"{symbol.Replace("\"", "")}{(gap ? " " : "")}\"{num}";
        }

        // ---------- kode kustom ----------

        private static readonly Regex BracketOk = new(
            @"^\[(Black|Blue|Cyan|Green|Magenta|Red|White|Yellow|Color\d{1,2}|\$[^\]]*|(<|>|=|<=|>=|<>)-?\d+([.,]\d+)?|h+|m+|s+)\]$",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
        private static readonly Regex Tokens = new(@"General|AM/PM|A/P|[Ee][+\-]", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

        /// <summary>
        /// Kode format kustom yang diterima Excel: maks. 4 bagian, kutip &amp; kurung siku tertutup, isi [..] dikenal
        /// (warna, kondisi, bahasa/mata uang, jam berjalan), dan huruf di luar kutip hanya kode tanggal/waktu. Kode lain
        /// membuat Excel "memperbaiki" berkas saat dibuka, jadi ditolak sebelum disimpan.
        /// </summary>
        public static bool IsValidCode(string code)
        {
            if (string.IsNullOrWhiteSpace(code) || code.Length > 255) return false;
            var parts = Sections(code);
            if (parts.Count > 4) return false;
            foreach (string sec in parts)
            {
                var plain = new StringBuilder(sec.Length);
                for (int i = 0; i < sec.Length; i++)
                {
                    char ch = sec[i];
                    if (ch == '"') { int e = sec.IndexOf('"', i + 1); if (e < 0) return false; i = e; continue; }
                    if (ch is '\\' or '_' or '*') { if (++i >= sec.Length) return false; continue; }
                    if (ch == '[')
                    {
                        int e = sec.IndexOf(']', i + 1);
                        if (e < 0 || !BracketOk.IsMatch(sec[i..(e + 1)])) return false;
                        i = e;
                        continue;
                    }
                    plain.Append(ch);
                }
                foreach (char ch in Tokens.Replace(plain.ToString(), ""))
                    if (!(char.IsDigit(ch) || "#?.,%@yYmMdDhHsS$-+/():!^&'~{}<>= ".IndexOf(ch) >= 0)) return false;
            }
            return true;
        }

        // ---------- tambah / kurangi desimal, pemisah ribuan ----------

        /// <summary>Tambah (+1) / kurangi (−1) desimal seperti Excel; Umum mulai dari jumlah desimal nilai contoh.</summary>
        public static string? AdjustDecimals(string? code, int delta, double? sample)
        {
            if (code != null && (code.Trim() == Text || NumFmt.IsDateCode(code))) return code;
            if (string.IsNullOrWhiteSpace(code) || code.Equals("General", StringComparison.OrdinalIgnoreCase))
            {
                int want = Math.Clamp((sample is double v ? DecimalsOf(v) : 0) + delta, 0, 10);
                return want == 0 ? "0" : "0." + new string('0', want);
            }
            if (delta > 0 && DecimalsOfCode(code) >= 15) return code;
            var parts = Sections(code);
            for (int i = 0; i < parts.Count; i++) parts[i] = AdjustSection(parts[i], delta);
            return string.Join(";", parts);
        }

        /// <summary>Pemisah ribuan (tombol "000"): "#,##0" dengan jumlah desimal kode sekarang.</summary>
        public static string WithGrouping(string? code)
        {
            int d = string.IsNullOrWhiteSpace(code) || code.Trim() == Text || NumFmt.IsDateCode(code) ? 0 : DecimalsOfCode(code);
            return Thousands + (d > 0 ? "." + new string('0', d) : "");
        }

        private static int DecimalsOf(double v)
        {
            string s = Math.Round(v, 10).ToString("0.##########", Inv);
            int i = s.IndexOf('.');
            return i < 0 ? 0 : s.Length - i - 1;
        }

        /// <summary>Jumlah tempat desimal bagian pertama kode.</summary>
        private static int DecimalsOfCode(string code)
        {
            string sec = Sections(code)[0];
            int count = 0;
            bool afterPoint = false;
            for (int i = 0; i < sec.Length; i++)
            {
                char ch = sec[i];
                if (Skip(sec, ref i)) continue;
                if ((ch is 'E' or 'e') && i + 1 < sec.Length && sec[i + 1] is '+' or '-') break;
                if (ch == '.') afterPoint = true;
                else if (afterPoint && ch is '0' or '#' or '?') count++;
            }
            return count;
        }

        private static string AdjustSection(string sec, int delta)
        {
            int lastDigit = -1, point = -1;
            for (int i = 0; i < sec.Length; i++)
            {
                char ch = sec[i];
                if (Skip(sec, ref i)) continue;
                if ((ch is 'E' or 'e') && i + 1 < sec.Length && sec[i + 1] is '+' or '-') break;   // angka sesudahnya pangkat
                if (ch is '0' or '#' or '?') lastDigit = i;
                else if (ch == '.' && point < 0) point = i;
            }
            if (lastDigit < 0) return sec;   // bagian tanpa angka, mis. "-" untuk nol pada format akuntansi
            if (delta > 0)
                return point >= 0 ? sec.Insert(Math.Max(lastDigit, point) + 1, "0") : sec.Insert(lastDigit + 1, ".0");
            if (point < 0 || point > lastDigit) return sec;
            sec = sec.Remove(lastDigit, 1);
            bool more = point + 1 < sec.Length && sec[point + 1] is '0' or '#' or '?';
            return more ? sec : sec.Remove(point, 1);   // desimal terakhir dihapus: titiknya juga
        }

        /// <summary>Lewati teks berkutip, karakter lolos (\x _x *x), dan [..]; true bila <paramref name="i"/> dipindah.</summary>
        private static bool Skip(string sec, ref int i)
        {
            char ch = sec[i];
            if (ch == '"') { int e = sec.IndexOf('"', i + 1); i = e < 0 ? sec.Length : e; return true; }
            if (ch is '\\' or '_' or '*') { i++; return true; }
            if (ch == '[') { int e = sec.IndexOf(']', i + 1); if (e > i) { i = e; return true; } }
            return false;
        }

        /// <summary>Isi bagian kode tanpa teks berkutip, karakter lolos, dan [..].</summary>
        private static string Plain(string sec)
        {
            var sb = new StringBuilder(sec.Length);
            for (int i = 0; i < sec.Length; i++)
            {
                if (Skip(sec, ref i)) continue;
                sb.Append(sec[i]);
            }
            return sb.ToString();
        }

        /// <summary>Bagian-bagian kode (dipisah ";" di luar teks berkutip).</summary>
        private static List<string> Sections(string code)
        {
            var list = new List<string>();
            var sb = new StringBuilder();
            bool quoted = false;
            for (int i = 0; i < code.Length; i++)
            {
                char ch = code[i];
                if (!quoted && ch == '\\' && i + 1 < code.Length) { sb.Append(ch).Append(code[++i]); continue; }
                if (ch == '"') quoted = !quoted;
                if (ch == ';' && !quoted) { list.Add(sb.ToString()); sb.Clear(); continue; }
                sb.Append(ch);
            }
            list.Add(sb.ToString());
            return list;
        }
    }
}
