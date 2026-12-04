using System.Globalization;
using System.Text;
using DepupOfficeDesktop.Core;
using Xunit;

namespace DepupOfficeDesktop.Tests;

/// <summary>
/// Uji silang dengan kode Android sungguhan (cloud.depup.office). Aktif hanya bila DEPUP_INTEROP_DIR diset:
///   1. desktop menulis desk_* (Dokumen Terlindungi, catatan berformat, xlsx berumus, hasil korpus rumus);
///   2. tes JVM Android membaca desk_* dan menulis android_*;
///   3. desktop dijalankan lagi dan memverifikasi android_*.
/// Tanpa variabel itu tes ini hanya memastikan korpus rumus dievaluasi tanpa galat tak terduga.
/// </summary>
public sealed class AndroidInteropTests
{
    public const string ACCESS = "7kq2-m9xd-4rtw", EDIT = "GuruRahasia!";
    public static readonly byte[] SecretPdf = Encoding.ASCII.GetBytes("%PDF-1.4 isi rahasia dari desktop");

    /// <summary>Lembar bersama. Baris 1 = judul; data di A2:E6.</summary>
    public static readonly string[][] Grid =
    {
        new[] { "Nama", "Nilai", "Kelas", "Harga", "Tanggal" },
        new[] { "Budi", "150", "A", "Rp 15.000", "45000" },
        new[] { "Sari", "80", "B", "1.234,5", "45292" },
        new[] { "andi", "95,5", "A", "", "teks" },
        new[] { "  Dewi  ", "-3", "C", "0", "" },
        new[] { "Eko", "x", "B", "2500", "1" },
    };

    /// <summary>Satu rumus per baris; setiap fungsi yang didukung dipakai minimal sekali.</summary>
    public static readonly string[] Corpus =
    {
        "=1+2*3", "=(1+2)*3", "=2^10", "=-2^2", "=50%", "=10/4", "=1/0", "=\"a\"&\"b\"&1", "=1<2", "=\"abc\"=\"ABC\"",
        "=B2+B3", "=D2+D3", "=B5*2", "=A2&B2", "=B6+1", "=Z99", "=A1:B2",
        "=SUM(B2:B6)", "=SUM(B2:B6;D2:D6)", "=AVERAGE(B2:B6)", "=AVG(B2:B3)", "=MIN(B2:B6)", "=MAX(B2:B6)",
        "=COUNT(A1:E6)", "=COUNTA(A1:E6)", "=COUNTBLANK(A1:E6)", "=ABS(B5)", "=ROUND(2.345;2)", "=ROUND(-2.5;0)",
        "=ROUNDUP(2.341;1)", "=ROUNDDOWN(-2.349;2)", "=INT(-3.5)", "=MOD(-7;3)", "=MOD(7;0)", "=POWER(2;0.5)",
        "=SQRT(16)", "=SQRT(-1)", "=PRODUCT(B2:B3)", "=SUMIF(C2:C6;\"A\";B2:B6)", "=SUMIF(B2:B6;\">=90\")",
        "=COUNTIF(C2:C6;\"b\")", "=COUNTIF(A2:A6;\"*i\")", "=COUNTIF(A2:A6;\"?ari\")", "=AVERAGEIF(C2:C6;\"<>A\";B2:B6)",
        "=IF(B2>100;\"Lulus\";\"Tidak\")", "=IF(B3>100;\"Lulus\")", "=IF(0;1;2)", "=AND(1;B2>0)", "=OR(0;FALSE)", "=NOT(B2)",
        "=IFERROR(1/0;\"aman\")", "=IFERROR(5;0)", "=TRUE()", "=FALSE()", "=TRUE", "=CONCAT(A2;\"-\";B2)",
        "=CONCATENATE(\"x\";1.5)", "=LEN(A5)", "=UPPER(A4)", "=LOWER(\"ABC\")", "=PROPER(\"halo dunia KITA\")",
        "=TRIM(A5)", "=LEFT(A2;2)", "=RIGHT(A3;10)", "=MID(\"abcdef\";2;3)", "=MID(\"abc\";0;1)", "=VALUE(\"12.5\")",
        "=VALUE(\"abc\")", "=VLOOKUP(\"sari\";A2:B6;2;FALSE)", "=VLOOKUP(\"zz\";A2:B6;2;FALSE)", "=VLOOKUP(90;B2:C6;2;TRUE)",
        "=HLOOKUP(\"Kelas\";A1:E6;3;FALSE)", "=INDEX(A1:E6;3;2)", "=INDEX(A1:E6;9;1)", "=MATCH(\"Eko\";A2:A6;0)",
        "=MATCH(100;B2:B3;1)", "=DATE(2026;12;3)", "=DATE(2026;14;1)", "=YEAR(E2)", "=MONTH(E3)", "=DAY(E3)",
        "=YEAR(E4)", "=ISBLANK(E5)", "=ISBLANK(A2)", "=ISNUMBER(B2)", "=ISNUMBER(B6)", "=ISTEXT(A2)",
        "=ISERROR(1/0)", "=PI()", "=ROUND(PI()*1000000;3)", "=0.1+0.2", "=1/3", "=123456789012345678", "=1E-7*3",
        "=NOPE(1)", "=SUM(", "=\"tak tertutup", "=1++2", "=--3", "=B2>=150", "=\"10\"+5", "=E2+1",
    };

    /// <summary>Bentuk kanonik yang juga dibuat oleh sisi Android (BigDecimal 15 digit, plain).</summary>
    public static string Canon(object? v) => v switch
    {
        null => "null",
        double d => "N:" + FormulaEngine.FmtGeneral(d),
        string s => "S:" + s,
        bool b => b ? "B:true" : "B:false",
        FormulaEngine.FErr e => "E:" + e.Code,
        _ => "?" + v
    };

    private sealed class Src : FormulaEngine.ISource
    {
        public string? Raw(int r, int c) => r < Grid.Length && c < Grid[r].Length ? Grid[r][c] : null;
        public int RowCount() => Grid.Length;
        public int ColCount() => Grid.Max(r => r.Length);
        // aturan angka sama dengan SheetFormulaTest.kt Android
        public double? Number(string text)
        {
            string t = text.Replace("Rp", "").Replace(".", "").Replace(',', '.').Trim();
            return double.TryParse(t, NumberStyles.Float, CultureInfo.InvariantCulture, out var d) ? d : null;
        }
    }

    public static List<string> EvaluateCorpus()
    {
        var eng = new FormulaEngine(new Src());
        return Corpus.Select(f => Canon(eng.EvalFormula(f))).ToList();
    }

    private static string? Dir()
    {
        var d = Environment.GetEnvironmentVariable("DEPUP_INTEROP_DIR");
        if (string.IsNullOrWhiteSpace(d)) return null;
        Directory.CreateDirectory(d);
        return d;
    }

    [Fact]
    public void CorpusEvaluatesWithoutUnexpectedFailures()
    {
        var res = EvaluateCorpus();
        Assert.Equal(Corpus.Length, res.Count);
        Assert.DoesNotContain(res, r => r.StartsWith('?'));
    }

    [Fact]
    public void WriteDesktopFilesForAndroid()
    {
        var dir = Dir();
        if (dir == null) return;

        // korpus rumus + hasil desktop
        File.WriteAllLines(Path.Combine(dir, "corpus.txt"), Corpus, new UTF8Encoding(false));
        File.WriteAllLines(Path.Combine(dir, "grid.tsv"), Grid.Select(r => string.Join('\t', r)), new UTF8Encoding(false));
        File.WriteAllLines(Path.Combine(dir, "desk_results.txt"), EvaluateCorpus(), new UTF8Encoding(false));

        // Dokumen Terlindungi v3
        ProtectedDoc.Protect(SecretPdf, ACCESS, EDIT, Path.Combine(dir, "desk_protected.pdf"), "11111111-2222-4333-8444-555555555555");

        // catatan berformat (tebal, miring, keduanya, daftar, checklist, emoji)
        var a = new Note(1001) { Title = "Rapat ✨", Body = "Agenda penting\n• Anggaran 😀\n1. Budi", Color = 2, Pinned = true };
        a.Marks = new() { new[] { 0, 6, Note.BOLD }, new[] { 7, 14, Note.ITALIC }, new[] { 17, 25, Note.BOLD | Note.ITALIC } };
        var b = new Note(1002) { Title = "Belanja", Checklist = true, Color = 0 };
        b.Items.Add(new NoteItem("Beras \"5kg\"", true));
        b.Items.Add(new NoteItem("Telur\\ayam", false));
        File.WriteAllText(Path.Combine(dir, "desk_notes.json"), NoteCodec.Encode(new[] { a, b }), new UTF8Encoding(false));

        // xlsx dengan rumus & hasil (teks, angka, boolean)
        var rows = Grid.Select(r => (IReadOnlyList<string>)r.ToList()).ToList();
        var eng = new FormulaEngine(new Src());
        var formulas = new Dictionary<(int, int), (string, object?)>();
        string[] fs = { "=SUM(B2:B6)", "=IF(B2>100;\"Lulus\";\"Tidak\")", "=VLOOKUP(\"sari\";A2:B6;2;FALSE)", "=B2>100", "=AVG(B2:B3)" };
        for (int i = 0; i < fs.Length; i++)
        {
            var v = eng.EvalFormula(fs[i]);
            formulas[(6, i)] = (XlsxWriter.ExcelFormula(fs[i]), v is FormulaEngine.FErr ? null : v);
        }
        rows.Add(Enumerable.Repeat("", 5).ToList());
        // sel gabungan A8:C8 + lebar kolom (A 20 karakter, D disembunyikan) seperti editor Sheet
        rows.Add(new[] { "Catatan gabungan PC", "", "", "", "" });
        XlsxWriter.Write(Path.Combine(dir, "desk_sheet.xlsx"), "Nilai", rows, null, 5, formulas,
            new Dictionary<int, float> { [0] = 20f, [1] = 8.42f, [2] = 8.42f, [3] = 0f, [4] = 8.42f }, new[] { new CellRange(7, 0, 7, 2) },
            (r, c) => (r, c) switch
            {
                (0, 0) => new SheetStyle(Bold: true, Italic: true),
                (0, 1) => new SheetStyle(Underline: true, Align: HAlign.RIGHT),
                (0, 2) => new SheetStyle(Strike: true),
                (1, 0) => new SheetStyle(Fill: unchecked((int)0xFFE4EAF3)),
                (7, 0) => new SheetStyle(Align: HAlign.CENTER),   // gabung & tengahkan
                _ => null
            });
    }

    /// <summary>Buka xlsx Android di editor Sheet: gabungan &amp; lebar kolom terpasang, halaman cetak ikut.</summary>
    private static void ShowLayoutInEditor(string path)
    {
        Exception? err = null;
        var th = new Thread(() =>
        {
            try
            {
                using var form = new DepupOfficeDesktop.Forms.SheetEditorForm(path);
                Assert.Equal(2, form.Merges.Count);
                Assert.Equal(20f * SheetUnits.DP_PER_CHAR, form.ColumnWidthDp(0), 1);
                Assert.Equal(0f, form.ColumnWidthDp(4));
                var doc = form.CurrentDoc();
                Assert.Equal(SheetLayout.ALIGN_CENTER, doc.Grids[0].Rows[7][0].Align);
                Assert.DoesNotContain(doc.Plan.Pages, p => p.Cols.Contains(4));   // kolom tersembunyi tidak dicetak
            }
            catch (Exception ex) { err = ex; }
        });
        th.SetApartmentState(ApartmentState.STA);
        th.Start(); th.Join();
        if (err != null) throw err;
    }

    [Fact]
    public void ReadAndroidFiles()
    {
        var dir = Dir();
        if (dir == null || !File.Exists(Path.Combine(dir, "android_results.txt"))) return;

        // 1. rumus: hasil Android identik baris demi baris
        var mine = EvaluateCorpus();
        var theirs = File.ReadAllLines(Path.Combine(dir, "android_results.txt"), Encoding.UTF8);
        var diff = Enumerable.Range(0, Corpus.Length)
            .Where(i => i >= theirs.Length || theirs[i] != mine[i])
            .Select(i => $"{Corpus[i]}  desktop={mine[i]}  android={(i < theirs.Length ? theirs[i] : "<tidak ada>")}")
            .ToList();
        Assert.True(diff.Count == 0, "Beda hasil rumus:\n" + string.Join("\n", diff));

        // 2. Dokumen Terlindungi buatan Android
        byte[] prot = File.ReadAllBytes(Path.Combine(dir, "android_protected.pdf"));
        Assert.True(ProtectedDoc.IsProtected(Path.Combine(dir, "android_protected.pdf")));
        Assert.Equal(3, ProtectedDoc.InfoOf(prot).Version);
        Assert.Equal(File.ReadAllBytes(Path.Combine(dir, "android_secret.bin")), ProtectedDoc.Open(prot, ACCESS.ToUpperInvariant()));
        Assert.Throws<SecurePackage.AccessCodeException>(() => ProtectedDoc.Open(prot, "AAAA-BBBB-CCCC"));
        Assert.True(ProtectedDoc.VerifyEditPassword(prot, EDIT, ACCESS));
        Assert.False(ProtectedDoc.VerifyEditPassword(prot, "salah", ACCESS));

        // 3. catatan buatan Android: format tetap, dan tulis ulang desktop = byte JSON Android yang sama secara makna
        string json = File.ReadAllText(Path.Combine(dir, "android_notes.json"), Encoding.UTF8);
        var notes = NoteCodec.Decode(json);
        Assert.Equal(2, notes.Count);
        var n = notes.Single(x => x.Id == 2001);
        Assert.Equal("Dari HP ✨", n.Title);
        Assert.Equal("Tebal miring\n• poin 😀", n.Body);
        Assert.Equal(new[] { "0,5,1", "6,12,2", "15,19,3" }, n.Marks.Select(m => string.Join(",", m)));
        Assert.True(n.Pinned);
        Assert.Equal(3, n.Color);
        var c = notes.Single(x => x.Id == 2002);
        Assert.True(c.Checklist);
        Assert.Equal(new[] { "Susu|True", "Roti \"tawar\"|False" }, c.Items.Select(i => $"{i.Text}|{i.Done}"));
        var again = System.Text.Json.Nodes.JsonNode.Parse(NoteCodec.Encode(notes))!.ToJsonString();
        var orig = System.Text.Json.Nodes.JsonNode.Parse(json)!.ToJsonString();
        Assert.Equal(Normalize(orig), Normalize(again));

        // 4. xlsx buatan Android: rumus tersimpan & dihitung ulang sama
        var sheet = OfficeReader.ReadXlsx(Path.Combine(dir, "android_sheet.xlsx"), preserveFormulas: true)!;
        // sel gabungan & lebar kolom dari XlsxWriter.kt Android
        Assert.Equal(new[] { new CellRange(7, 0, 7, 2), new CellRange(8, 3, 9, 4) }, sheet.Merges);
        Assert.Equal(20f * SheetUnits.DP_PER_CHAR, sheet.ColW[0], 1);
        Assert.Equal(15.5f * SheetUnits.DP_PER_CHAR, sheet.ColW[2], 1);
        Assert.Equal(0f, sheet.ColW[4]);
        Assert.Equal("Catatan gabungan HP", sheet.Rows[7][0]);
        // gaya sel dari styleOf Android (CellStyle → styles.xml)
        Assert.Equal(new SheetStyle(Bold: true, Align: HAlign.CENTER), sheet.Styles[(7, 0)]);
        Assert.Equal(new SheetStyle(Italic: true), sheet.Styles[(1, 0)]);
        Assert.Equal(new SheetStyle(Underline: true, Align: HAlign.RIGHT), sheet.Styles[(1, 1)]);
        Assert.Equal(new SheetStyle(Strike: true), sheet.Styles[(2, 0)]);
        Assert.Equal(new SheetStyle(Fill: unchecked((int)0xFFE4EAF3)), sheet.Styles[(3, 0)]);
        Assert.Equal(5, sheet.Styles.Count);
        ShowLayoutInEditor(Path.Combine(dir, "android_sheet.xlsx"));
        var values = OfficeReader.ReadXlsx(Path.Combine(dir, "android_sheet.xlsx"))!;
        Assert.Equal("Budi", sheet.Rows[1][0]);
        string[] expectF = File.ReadAllLines(Path.Combine(dir, "android_sheet_formulas.txt"), Encoding.UTF8);
        for (int i = 0; i < expectF.Length; i++)
        {
            var parts = expectF[i].Split('\t');   // formula \t canon hasil Android
            Assert.Equal("=" + parts[0], sheet.Rows[6][i]);
            // dibuka di editor Sheet aplikasi: hasil hitung ulang desktop = hasil Android
            string shown = ShowInEditor(Path.Combine(dir, "android_sheet.xlsx"), 6, i);
            // tampilan Android: NumberFormat id-ID maks. 6 desimal ("322,5", "1.234,5")
            string expect = parts[1] switch
            {
                "B:true" => "TRUE", "B:false" => "FALSE",
                var num when num.StartsWith("N:") => double.Parse(num[2..], CultureInfo.InvariantCulture).ToString("#,0.######", new CultureInfo("id-ID")),
                var t => t[2..]
            };
            Assert.True(shown.Equals(expect, StringComparison.OrdinalIgnoreCase), $"{parts[0]}: editor PC '{shown}', Android '{expect}'");
            // nilai tersimpan (yang dibaca aplikasi lain) = hasil Android
            string cached = values.Rows[6][i];
            string want = parts[1][2..];
            if (parts[1] == "B:true") want = "1"; else if (parts[1] == "B:false") want = "0";   // pembaca Android juga "1"/"0"
            Assert.True(cached == want || cached.Equals(want, StringComparison.OrdinalIgnoreCase), $"{parts[0]}: tersimpan '{cached}', Android '{want}'");
        }
    }

    private static string ShowInEditor(string path, int r, int c)
    {
        string? result = null; Exception? err = null;
        var th = new Thread(() =>
        {
            try
            {
                using var form = new DepupOfficeDesktop.Forms.SheetEditorForm(path);
                var any = System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic;
                result = (string)typeof(DepupOfficeDesktop.Forms.SheetEditorForm).GetMethod("DisplayValue", any)!.Invoke(form, new object[] { r, c })!;
            }
            catch (Exception ex) { err = ex; }
        });
        th.SetApartmentState(ApartmentState.STA);
        th.Start(); th.Join();
        if (err != null) throw err;
        return result!;
    }

    private static string Normalize(string json)
    {
        // urutan kunci bisa beda; bandingkan per catatan sebagai himpunan pasangan kunci-nilai
        var root = System.Text.Json.Nodes.JsonNode.Parse(json)!.AsObject();
        var sb = new StringBuilder("v=" + root["v"]);
        foreach (var n in root["notes"]!.AsArray())
            foreach (var kv in n!.AsObject().OrderBy(k => k.Key, StringComparer.Ordinal))
                sb.Append('|').Append(kv.Key).Append('=').Append(Sorted(kv.Value));
        return sb.ToString();
    }

    private static string Sorted(System.Text.Json.Nodes.JsonNode? n) => n switch
    {
        System.Text.Json.Nodes.JsonObject o => "{" + string.Join(",", o.OrderBy(k => k.Key, StringComparer.Ordinal).Select(k => k.Key + ":" + Sorted(k.Value))) + "}",
        System.Text.Json.Nodes.JsonArray a => "[" + string.Join(",", a.Select(Sorted)) + "]",
        null => "null",
        _ => n.ToJsonString()
    };

    private sealed class SheetSrc : FormulaEngine.ISource
    {
        private readonly IReadOnlyList<IReadOnlyList<string>> _rows;
        public SheetSrc(IReadOnlyList<IReadOnlyList<string>> rows) { _rows = rows; }
        public string? Raw(int r, int c) => r < _rows.Count && c < _rows[r].Count ? _rows[r][c] : null;
        public int RowCount() => _rows.Count;
        public int ColCount() => _rows.Count == 0 ? 0 : _rows.Max(r => r.Count);
        public double? Number(string text) => new Src().Number(text);
    }
}
