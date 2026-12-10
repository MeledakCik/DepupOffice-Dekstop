using System.Drawing;
using System.IO.Compression;
using System.Reflection;
using System.Windows.Forms;
using DepupOfficeDesktop.Controls;
using DepupOfficeDesktop.Core;
using DepupOfficeDesktop.Core.Office;
using DepupOfficeDesktop.Forms;
using Xunit;

namespace DepupOfficeDesktop.Tests;

/// <summary>
/// Format angka &amp; garis tepi sel Spreadsheet: tampilan cara Indonesia, ketikan tanggal/persen, tombol desimal, .xlsx
/// bolak-balik tanpa kehilangan, templat, dan editornya (pita, bilah rumus, garis di grid).
/// </summary>
[Collection(StorageCollection.Name)]
public sealed class SheetNumberFormatTests : IDisposable
{
    private readonly TestStorage _t = new();
    public void Dispose() => _t.Dispose();

    /// <summary>Kamis, 10 Desember 2026 sebagai nomor seri Excel.</summary>
    private const double Dec10 = 46366;
    private const BindingFlags Any = BindingFlags.Instance | BindingFlags.NonPublic;

    private static void Sta(Action body)
    {
        Exception? err = null;
        var th = new Thread(() => { try { body(); } catch (Exception ex) { err = ex; } });
        th.SetApartmentState(ApartmentState.STA);
        th.Start(); th.Join();
        if (err != null) throw err;
    }

    private static T Get<T>(SheetEditorForm f, string name) => (T)typeof(SheetEditorForm).GetField(name, Any)!.GetValue(f)!;
    private static List<List<SheetCell>> Matrix(SheetEditorForm f) => Get<List<List<SheetCell>>>(f, "_matrix");
    private static DataGridView Grid(SheetEditorForm f) => Get<DataGridView>(f, "_grid");
    private static string Show(SheetEditorForm f, int r, int c) => (string)typeof(SheetEditorForm).GetMethod("DisplayValue", Any)!.Invoke(f, new object[] { r, c })!;
    private static void Call(SheetEditorForm f, string name, params object[] args) => typeof(SheetEditorForm).GetMethod(name, Any)!.Invoke(f, args);

    private static void Border(SheetEditorForm f, string kind)
    {
        var type = typeof(SheetEditorForm).GetNestedType("BorderKind", BindingFlags.NonPublic)!;
        Call(f, "SetBorderSelection", Enum.Parse(type, kind));
    }

    private static SheetEditorForm Shown(string? template = null)
    {
        var form = new SheetEditorForm(null, template) { ShowInTaskbar = false, StartPosition = FormStartPosition.Manual, Location = new Point(-4000, -4000) };
        form.Show();
        Application.DoEvents();
        return form;
    }

    private static void Select(DataGridView grid, int top, int left, int bottom, int right)
    {
        grid.CurrentCell = grid.Rows[top].Cells[left];
        grid.ClearSelection();
        for (int r = top; r <= bottom; r++)
            for (int c = left; c <= right; c++) grid.Rows[r].Cells[c].Selected = true;
        Application.DoEvents();
    }

    private static string Entry(string xlsx, string name)
    {
        using var z = ZipFile.OpenRead(xlsx);
        using var sr = new StreamReader(z.GetEntry(name)!.Open());
        return sr.ReadToEnd();
    }

    // ================= tampilan =================

    [Theory]
    [InlineData(1234567.891, "#,##0.00", "1.234.567,89")]
    [InlineData(1500000d, "\"Rp\"#,##0", "Rp1.500.000")]
    [InlineData(-1500000d, "\"Rp\"#,##0", "-Rp1.500.000")]
    [InlineData(15000d, "\"Rp \"#,##0", "Rp 15.000")]
    [InlineData(0.155, "0.0%", "15,5%")]
    [InlineData(Dec10, "dd/mm/yyyy", "10/12/2026")]
    [InlineData(Dec10, "d mmmm yyyy", "10 Desember 2026")]
    [InlineData(Dec10, "dddd, d mmm yyyy", "Kamis, 10 Des 2026")]
    [InlineData(Dec10 + 14.5 / 24, "dd/mm/yyyy hh:mm", "10/12/2026 14:30")]
    [InlineData(0.5, "hh:mm", "12:00")]
    [InlineData(2.5, "General", "2,5")]
    [InlineData(12345678901234d, "General", "1,23457E+13")]
    [InlineData(-1500d, "#,##0;[Red]-#,##0", "-1.500")]
    public void EditorShowsNumbersTheIndonesianWay(double value, string code, string expected) =>
        Assert.Equal(expected, SheetFormat.Display(value, code));

    [Fact]
    public void RedNegativesCarryTheirColour()
    {
        Assert.Equal("-1.500", SheetFormat.Display(-1500, "#,##0;[Red]-#,##0", out int? color));
        Assert.Equal(0xFF0000, color);
        SheetFormat.Display(1500, "#,##0;[Red]-#,##0", out color);
        Assert.Null(color);
    }

    [Fact]
    public void ReaderKeepsAndroidOutputButHonoursIndonesianLocaleCodes()
    {
        // Pembaca tetap sama dengan Android (titik desimal, nama Inggris) …
        Assert.Equal("1,234,567.89", NumFmt.Format(1234567.891, "#,##0.00", false).Text);
        Assert.Equal("10 December 2026", NumFmt.Format(Dec10, "d mmmm yyyy", false).Text);
        // … kecuali kode berbahasa Indonesia [$-421]: Excel memakai nama Indonesia di komputer mana pun
        Assert.Equal("Kamis, 10 Desember 2026", NumFmt.Format(Dec10, "[$-421]dddd, dd mmmm yyyy", false).Text);
        Assert.Equal("Nama: Budi", SheetFormat.DisplayText("Budi", "\"Nama: \"@"));
        Assert.Equal("Budi", SheetFormat.DisplayText("Budi", "#,##0"));
    }

    // ================= ketikan & sunting =================

    [Fact]
    public void TypingInDateAndPercentCellsStoresTheNumber()
    {
        Assert.Equal(Dec10, SheetFormat.ParseInput("10/12/2026", SheetFormat.ShortDate));
        Assert.Equal(Dec10, SheetFormat.ParseInput("10-12-26", SheetFormat.ShortDate));
        Assert.Equal(Dec10, SheetFormat.ParseInput("2026-12-10", SheetFormat.ShortDate));
        Assert.Equal(Dec10, SheetFormat.ParseInput("10 Desember 2026", SheetFormat.LongDate));
        Assert.Equal(Dec10, SheetFormat.ParseInput("Kamis, 10 Des 2026", SheetFormat.LongDate));
        Assert.Equal(Dec10, SheetFormat.ParseInput("10 Dec 2026", SheetFormat.LongDate));
        Assert.Equal(Dec10 + 14.5 / 24, SheetFormat.ParseInput("10/12/2026 14:30", SheetFormat.ShortDate)!.Value, 9);
        Assert.Equal(14.5 / 24, SheetFormat.ParseInput("14:30", SheetFormat.Time)!.Value, 9);
        Assert.Equal(14.5 / 24, SheetFormat.ParseInput("2:30 PM", SheetFormat.Time)!.Value, 9);
        Assert.Null(SheetFormat.ParseInput("31/02/2026", SheetFormat.ShortDate));   // tanggal mustahil tetap teks
        Assert.Null(SheetFormat.ParseInput("besok", SheetFormat.ShortDate));

        Assert.Equal(0.15, SheetFormat.ParseInput("15%", SheetFormat.Percent));
        Assert.Equal(0.15, SheetFormat.ParseInput("15", SheetFormat.Percent));     // aturan Excel: 15 di sel persen = 15%
        Assert.Equal(0.15, SheetFormat.ParseInput("0,15", SheetFormat.Percent));   // … dan 0,15 juga 15%
        Assert.Equal(0.155, SheetFormat.ParseInput("15,5%", "0.0%")!.Value, 12);

        Assert.Null(SheetFormat.ParseInput("10/12/2026", null));                   // sel Umum: tetap teks, seperti Android
        Assert.Null(SheetFormat.ParseInput("=A1*2", SheetFormat.Percent));
        Assert.Null(SheetFormat.ParseInput("1500000", SheetFormat.Currency("Rp"))); // angka biasa tidak perlu diubah
    }

    [Fact]
    public void EditingShowsDatesAndPercentsLikeExcelAndReadsThemBack()
    {
        Assert.Equal("10/12/2026", SheetFormat.EditText("46366", SheetFormat.LongDate));
        Assert.Equal("10/12/2026 14:30", SheetFormat.EditText(SheetFormat.ValueText(Dec10 + 14.5 / 24), SheetFormat.ShortDate));
        Assert.Equal("14:30", SheetFormat.EditText(SheetFormat.ValueText(14.5 / 24), SheetFormat.Time));
        Assert.Equal("15,5%", SheetFormat.EditText("0,155", "0.0%"));
        Assert.Equal("1500000", SheetFormat.EditText("1500000", SheetFormat.Currency("Rp")));
        Assert.Equal("catatan", SheetFormat.EditText("catatan", SheetFormat.Percent));

        // 1,155% tidak boleh terbaca balik sebagai 1155% (koma + tepat 3 angka = pemisah ribuan)
        string edit = SheetFormat.EditText(SheetFormat.ValueText(0.01155), SheetFormat.Percent);
        Assert.Equal(0.01155, SheetFormat.ParseInput(edit, SheetFormat.Percent)!.Value, 12);
        foreach (double v in new[] { 0.125, 1.234, 1234.5, Dec10 + 0.75, 1e-7, 12345678.9 })
            Assert.Equal(v, SheetNumber.Parse(SheetFormat.ValueText(v)));
    }

    [Fact]
    public void DecoratedTypedNumbersKeepTheirLookInExcel()
    {
        Assert.Equal("\"Rp \"#,##0", SheetFormat.Infer("Rp 15.000"));
        Assert.Equal("\"Rp\"#,##0", SheetFormat.Infer("Rp15.000"));
        Assert.Equal("\"Rp\"#,##0.00", SheetFormat.Infer("Rp1.500,50"));
        Assert.Equal("#,##0", SheetFormat.Infer("1.500.000"));
        Assert.Equal("0.00", SheetFormat.Infer("1,50"));
        Assert.Null(SheetFormat.Infer("1500000"));     // angka polos: Umum menampilkannya sama persis
        Assert.Null(SheetFormat.Infer("1,5"));
        Assert.Null(SheetFormat.Infer("INV-001"));
        Assert.Null(SheetFormat.Infer("=SUM(A1:A3)"));
    }

    [Fact]
    public void DecimalButtonsAndFormatKindsFollowExcel()
    {
        Assert.Equal("0.0", SheetFormat.AdjustDecimals(null, +1, 12));
        Assert.Equal("0.000", SheetFormat.AdjustDecimals(null, +1, 1.25));
        Assert.Equal("0.0", SheetFormat.AdjustDecimals(null, -1, 1.25));
        Assert.Equal("#,##0.0", SheetFormat.AdjustDecimals("#,##0", +1, 5));
        Assert.Equal("#,##0", SheetFormat.AdjustDecimals("#,##0.0", -1, 5));
        Assert.Equal("\"Rp\"#,##0.0", SheetFormat.AdjustDecimals("\"Rp\"#,##0", +1, 5));
        Assert.Equal("0.0%;[Red]-0.0%", SheetFormat.AdjustDecimals("0%;[Red]-0%", +1, 0.5));
        Assert.Equal(SheetFormat.ShortDate, SheetFormat.AdjustDecimals(SheetFormat.ShortDate, +1, Dec10));
        Assert.Equal("#,##0.00", SheetFormat.WithGrouping("0.00"));
        Assert.Equal("#,##0", SheetFormat.WithGrouping(null));
        Assert.Equal("\"Rp\"#,##0", SheetFormat.Currency("Rp"));
        Assert.Equal("\"$\"#,##0.00", SheetFormat.Currency("$"));

        Assert.Equal(SheetFormat.Kind.General, SheetFormat.KindOf(null));
        Assert.Equal(SheetFormat.Kind.Number, SheetFormat.KindOf("#,##0.00"));
        Assert.Equal(SheetFormat.Kind.Number, SheetFormat.KindOf("#,##0;[Red]-#,##0"));
        Assert.Equal(SheetFormat.Kind.Currency, SheetFormat.KindOf(SheetFormat.Currency("Rp")));
        Assert.Equal(SheetFormat.Kind.Currency, SheetFormat.KindOf("[$Rp-421]#,##0"));
        Assert.Equal(SheetFormat.Kind.Percent, SheetFormat.KindOf("0.0%"));
        Assert.Equal(SheetFormat.Kind.ShortDate, SheetFormat.KindOf("dd/mm/yyyy"));
        Assert.Equal(SheetFormat.Kind.LongDate, SheetFormat.KindOf("[$-421]dddd, dd mmmm yyyy"));
        Assert.Equal(SheetFormat.Kind.Time, SheetFormat.KindOf("hh:mm"));
        Assert.Equal(SheetFormat.Kind.Text, SheetFormat.KindOf("@"));
        Assert.Equal(SheetFormat.Kind.Custom, SheetFormat.KindOf("0.00E+00"));
        Assert.Equal(SheetFormat.Kind.Custom, SheetFormat.KindOf("0.0 \"kg\""));
    }

    [Fact]
    public void CustomCodesExcelWouldRejectAreCaughtBeforeSaving()
    {
        foreach (var ok in new[] { "#,##0.00", "\"Rp\"#,##0;[Red]-\"Rp\"#,##0", "0.0 \"kg\"", "[$-421]dddd, dd mmmm yyyy", "[$Rp-421]#,##0",
                     "[h]:mm:ss", "h:mm AM/PM", "0.00E+00", "# ?/?", "[<1000]0;#,##0", "_(* #,##0_);_(* (#,##0)", "@", "\"No. \"@", "dd/mm/yyyy" })
            Assert.True(SheetFormat.IsValidCode(ok), ok);
        foreach (var bad in new[] { "0 kg", "Rp#,##0", "\"Rp#,##0", "[Merah]0", "0;0;0;0;0", "0*", "[Red", "" })
            Assert.False(SheetFormat.IsValidCode(bad), bad);
    }

    // ================= .xlsx =================

    [Fact]
    public void FormatsBordersAndLongIdsSurviveXlsxRoundTrip()
    {
        string path = _t.F("format.xlsx");
        IReadOnlyList<string>[] rows =
        [
            ["Tanggal", "Jumlah", "Persen", "NIK", "Kode"],
            ["46366", "1500000", "0,155", "3201234567890001", "12345"],
        ];
        int topMedium = SheetBorder.Set(SheetBorder.Set(0, SheetBorder.TOP, SheetBorder.MEDIUM), SheetBorder.LEFT, SheetBorder.DASHED);
        int doubleBottom = SheetBorder.Set(0, SheetBorder.BOTTOM, SheetBorder.DOUBLE);
        var styles = new Dictionary<(int, int), SheetStyle>
        {
            [(0, 0)] = new(Bold: true, Border: topMedium),
            [(1, 0)] = new(NumFmt: SheetFormat.LongDate),
            [(1, 1)] = new(NumFmt: SheetFormat.Currency("Rp"), Border: SheetBorder.All(SheetBorder.THIN)),
            [(1, 2)] = new(NumFmt: "0.0%", Border: doubleBottom),
            [(1, 4)] = new(NumFmt: SheetFormat.Text),
        };
        XlsxWriter.Write(path, "Uji", rows, new HashSet<int>(), 5, styleOf: (r, c) => styles.TryGetValue((r, c), out var s) ? s : null);

        string css = Entry(path, "xl/styles.xml"), xml = Entry(path, "xl/worksheets/sheet1.xml");
        Assert.Contains("formatCode=\"d mmmm yyyy\"", css);
        Assert.Contains("formatCode=\"&quot;Rp&quot;#,##0\"", css);
        Assert.Contains("formatCode=\"0.0%\"", css);
        Assert.Contains("numFmtId=\"49\"", css);                       // Teks = format bawaan Excel
        Assert.Contains("<top style=\"medium\">", css);
        Assert.Contains("<left style=\"dashed\">", css);
        Assert.Contains("<bottom style=\"double\">", css);
        Assert.Matches("<c r=\"B2\" s=\"\\d+\"><v>1500000</v>", xml);   // angka tetap angka
        Assert.Matches("<c r=\"C2\" s=\"\\d+\"><v>0.155</v>", xml);
        Assert.Contains("<t xml:space=\"preserve\">3201234567890001</t>", xml);   // NIK utuh, tidak jadi 3201234567890000
        Assert.Contains("<t xml:space=\"preserve\">12345</t>", xml);             // sel Teks tetap teks

        var book = OfficeReader.ReadXlsxBook(path)!;
        Assert.Empty(book.Unsupported);
        var back = book.Sheets[0];
        Assert.Equal(SheetFormat.LongDate, back.Styles[(1, 0)].NumFmt);
        Assert.Equal(SheetFormat.Currency("Rp"), back.Styles[(1, 1)].NumFmt);
        Assert.Equal(SheetBorder.All(SheetBorder.THIN), back.Styles[(1, 1)].Border);
        Assert.Equal("0.0%", back.Styles[(1, 2)].NumFmt);
        Assert.Equal(doubleBottom, back.Styles[(1, 2)].Border);
        Assert.Equal(topMedium, back.Styles[(0, 0)].Border);
        Assert.True(back.Styles[(0, 0)].Bold);
        Assert.Equal(SheetFormat.Text, back.Styles[(1, 4)].NumFmt);
        Assert.Equal("46366", back.Rows[1][0]);
        Assert.Equal("0,155", back.Rows[1][2]);
        Assert.Equal("3201234567890001", back.Rows[1][3]);
    }

    [Fact]
    public void ColouredOrDiagonalBordersAreReportedButBlackOnesAreNot()
    {
        string path = _t.F("garis.xlsx");
        const string S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        const string R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        const string PR = "http://schemas.openxmlformats.org/package/2006/relationships";
        string Styles(string border) =>
            $"<styleSheet xmlns=\"{S}\"><fonts count=\"1\"><font><sz val=\"11\"/></font></fonts><fills count=\"1\"><fill><patternFill patternType=\"none\"/></fill></fills>" +
            $"<borders count=\"2\"><border/>{border}</borders><cellXfs count=\"2\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/>" +
            "<xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"1\" applyBorder=\"1\"/></cellXfs></styleSheet>";
        List<string> Lost(string border)
        {
            File.Delete(path);
            using (var z = ZipFile.Open(path, ZipArchiveMode.Create))
            {
                void Put(string name, string text) { using var w = new StreamWriter(z.CreateEntry(name).Open()); w.Write(text); }
                Put("[Content_Types].xml", "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"/>");
                Put("_rels/.rels", $"<Relationships xmlns=\"{PR}\"><Relationship Id=\"rId1\" Type=\"{R}/officeDocument\" Target=\"xl/workbook.xml\"/></Relationships>");
                Put("xl/_rels/workbook.xml.rels", $"<Relationships xmlns=\"{PR}\"><Relationship Id=\"rId1\" Type=\"{R}/worksheet\" Target=\"worksheets/sheet1.xml\"/>" +
                    $"<Relationship Id=\"rId2\" Type=\"{R}/styles\" Target=\"styles.xml\"/></Relationships>");
                Put("xl/workbook.xml", $"<workbook xmlns=\"{S}\" xmlns:r=\"{R}\"><sheets><sheet name=\"A\" sheetId=\"1\" r:id=\"rId1\"/></sheets></workbook>");
                Put("xl/styles.xml", Styles(border));
                Put("xl/worksheets/sheet1.xml", $"<worksheet xmlns=\"{S}\"><sheetData><row r=\"1\"><c r=\"A1\" s=\"1\"><v>1</v></c></row></sheetData></worksheet>");
            }
            var book = OfficeReader.ReadXlsxBook(path)!;
            return book.Unsupported.Where(u => u.Contains("garis")).ToList();
        }

        Assert.Empty(Lost("<border><left style=\"thin\"><color indexed=\"64\"/></left><right style=\"thin\"><color auto=\"1\"/></right>" +
                          "<top style=\"hair\"><color rgb=\"FF000000\"/></top><bottom style=\"double\"><color theme=\"1\"/></bottom><diagonal/></border>"));
        Assert.Single(Lost("<border><bottom style=\"thin\"><color rgb=\"FFFF0000\"/></bottom><diagonal/></border>"));
        Assert.Single(Lost("<border diagonalUp=\"1\"><left/><right/><top/><bottom/><diagonal style=\"thin\"/></border>"));
    }

    // ================= editor =================

    [Fact]
    public void TemplatesUseCurrencyDatesPercentsAndBorders()
    {
        Sta(() =>
        {
            using (var form = Shown())
            {
                var m = Matrix(form);
                Assert.Equal("Total", m[0][3].ValStr);
                Assert.Equal("Rp120.000", Show(form, 1, 2));
                Assert.Equal("Rp1.440.000", Show(form, 1, 3));
                Assert.Equal("Rp5.427.500", Show(form, 5, 3));
                Assert.Equal("-", Show(form, 5, 2));
                Assert.Equal(SheetBorder.All(SheetBorder.THIN), m[3][1].Border);
            }
            using (var form = Shown(SheetEditorForm.TEMPLATE_INVOICE))
            {
                string[] months = { "Jan", "Feb", "Mar", "Apr", "Mei", "Jun", "Jul", "Agu", "Sep", "Okt", "Nov", "Des" };
                var due = DateTime.Today.AddDays(14);
                Assert.Equal($"{due.Day} {months[due.Month - 1]} {due.Year}", Show(form, 1, 2));
                Assert.Equal("Rp15.000.000", Show(form, 1, 3));
                Assert.Equal("Rp23.500.000", Show(form, 3, 3));
            }
            using (var form = Shown(SheetEditorForm.TEMPLATE_PRESENSI))
            {
                Assert.Equal("Kehadiran", Matrix(form)[0][4].ValStr);
                Assert.Equal("100%", Show(form, 1, 4));
                Assert.Equal("95%", Show(form, 2, 4));   // 21 ÷ 22
            }
        });
    }

    [Fact]
    public void EditorAppliesFormatsTypesSavesAndReopens()
    {
        string xlsx = _t.F("laporan.xlsx"), csv = _t.F("laporan.csv");
        Sta(() =>
        {
            using var form = Shown(SheetEditorForm.TEMPLATE_BLANK);
            var grid = Grid(form);
            var m = Matrix(form);
            var fx = Get<TextBox>(form, "_formulaEt");
            var box = Get<ComboBox>(form, "_numFmtBox");
            Assert.Contains(UiRobot.All(form.ToolsRow).OfType<OfficeButton>(), b => b.AccessibleName == "Format mata uang (Ctrl+Shift+4)");
            Assert.Contains(UiRobot.All(form.ToolsRow).OfType<OfficeButton>(), b => b.AccessibleName == "Garis tepi sel");

            // A1 tanggal: ketikan "10/12/2026" disimpan sebagai tanggal sungguhan, bilah rumus menampilkannya sebagai tanggal
            Select(grid, 0, 0, 0, 0);
            form.SetNumFmtSelection(SheetFormat.ShortDate);
            Assert.Equal("Tanggal pendek", box.Text);
            fx.Text = "10/12/2026";
            Assert.Equal("46366", m[0][0].ValStr);
            Assert.Equal("10/12/2026", Show(form, 0, 0));
            Select(grid, 1, 1, 1, 1);
            Assert.Equal("Umum", box.Text);
            Select(grid, 0, 0, 0, 0);
            Assert.Equal("10/12/2026", fx.Text);

            // B1 persen lewat Ctrl+Shift+5: 15 → 15%, tambah desimal → 15,0%
            Select(grid, 0, 1, 0, 1);
            form.ActiveControl = grid;
            var args = new object[] { new Message(), Keys.Control | Keys.Shift | Keys.D5 };
            Assert.True((bool)typeof(SheetEditorForm).GetMethod("ProcessCmdKey", Any)!.Invoke(form, args)!);
            Assert.Equal(SheetFormat.Percent, m[0][1].NumFmt);
            fx.Text = "15";
            Assert.Equal("0,15", m[0][1].ValStr);
            Assert.Equal("15%", Show(form, 0, 1));
            form.AdjustDecimalsSelection(+1);
            Assert.Equal("15,0%", Show(form, 0, 1));

            // C1 rupiah, D1 pemisah ribuan (bisa diurungkan)
            Select(grid, 0, 2, 0, 2);
            fx.Text = "1500000";
            form.SetNumFmtSelection(SheetFormat.Currency("Rp"));
            Assert.Equal("Mata uang", box.Text);
            Assert.Equal("Rp1.500.000", Show(form, 0, 2));
            Select(grid, 0, 3, 0, 3);
            fx.Text = "1234567";
            form.ThousandsSelection();
            Assert.Equal("1.234.567", Show(form, 0, 3));
            form.Undo();
            Assert.Null(m[0][3].NumFmt);
            Assert.Equal("1234567", Show(form, 0, 3));

            // garis luar A1:B2 hanya di tepi luar; Tanpa garis menghapusnya lagi termasuk sisi tetangga
            Select(grid, 0, 0, 1, 1);
            Border(form, "Outside");
            int thin = SheetBorder.THIN;
            Assert.Equal(thin, SheetBorder.Get(m[0][0].Border, SheetBorder.TOP));
            Assert.Equal(thin, SheetBorder.Get(m[0][0].Border, SheetBorder.LEFT));
            Assert.Equal(0, SheetBorder.Get(m[0][0].Border, SheetBorder.RIGHT));
            Assert.Equal(thin, SheetBorder.Get(m[1][1].Border, SheetBorder.BOTTOM));
            Assert.Equal(thin, SheetBorder.Get(m[1][1].Border, SheetBorder.RIGHT));
            Select(grid, 0, 2, 1, 2);
            Border(form, "None");
            Assert.Equal(0, SheetBorder.Get(m[0][1].Border, SheetBorder.RIGHT));   // tepi bersama dengan C1 ikut hilang
            form.Undo();
            Assert.Equal(thin, SheetBorder.Get(m[0][1].Border, SheetBorder.RIGHT));

            // .xlsx: angka tetap angka, format & garis ikut, dibuka lagi tanpa peringatan kehilangan
            Assert.True(form.SaveTo(xlsx));
            var book = OfficeReader.ReadXlsxBook(xlsx)!;
            Assert.Empty(book.Unsupported);
            var sheet = book.Sheets[0];
            Assert.Equal("46366", sheet.Rows[0][0]);
            Assert.Equal(SheetFormat.ShortDate, sheet.Styles[(0, 0)].NumFmt);
            Assert.Equal("0.0%", sheet.Styles[(0, 1)].NumFmt);
            Assert.Equal(m[0][0].Border, sheet.Styles[(0, 0)].Border);
            Assert.Equal(m[1][1].Border, sheet.Styles[(1, 1)].Border);
            Assert.Contains("<v>1500000</v>", Entry(xlsx, "xl/worksheets/sheet1.xml"));

            // CSV: nilai seperti yang tampak, seperti CSV dari Excel
            Assert.True(form.SaveTo(csv));
            string text = File.ReadAllText(csv);
            Assert.Contains("10/12/2026", text);
            Assert.Contains("15,0%", text);
            Assert.Contains("Rp1.500.000", text);

            // Jumlah otomatis di bawah angka rupiah ikut rupiah
            Select(grid, 1, 2, 1, 2);
            fx.Text = "2500000";
            form.SetNumFmtSelection(SheetFormat.Currency("Rp"));
            Select(grid, 2, 2, 2, 2);
            Call(form, "AutoSumActive");
            Assert.Equal(SheetFormat.Currency("Rp"), m[2][2].NumFmt);
            Assert.Equal("Rp2.500.000", Show(form, 2, 2));
        });

        var reopened = OfficeReader.ReadXlsxBook(xlsx)!.Sheets[0];
        Assert.Equal(SheetFormat.Currency("Rp"), reopened.Styles[(0, 2)].NumFmt);
    }

    [Fact]
    public void CellBordersArePaintedOnTheGrid()
    {
        Sta(() =>
        {
            using var form = Shown(SheetEditorForm.TEMPLATE_BLANK);
            var grid = Grid(form);
            Select(grid, 0, 0, 1, 1);
            Border(form, "Outside");
            Select(grid, 0, 3, 0, 3);   // pilihan & bingkai sel aktif (D1) jauh dari garis yang diperiksa

            using var bmp = new Bitmap(grid.Width, grid.Height);
            grid.DrawToBitmap(bmp, new Rectangle(0, 0, bmp.Width, bmp.Height));
            var a1 = grid.GetCellDisplayRectangle(0, 0, false);
            var b2 = grid.GetCellDisplayRectangle(1, 1, false);
            var c4 = grid.GetCellDisplayRectangle(2, 3, false);
            bool Dark(int x, int y) => bmp.GetPixel(x, y).GetBrightness() < 0.3f;

            Assert.True(Dark(b2.Left + b2.Width / 2, b2.Bottom - 1), "garis bawah B2");
            Assert.True(Dark(b2.Right - 1, b2.Top + b2.Height / 2), "garis kanan B2");
            Assert.True(Dark(a1.Left, a1.Top + a1.Height / 2), "garis kiri A1");
            Assert.True(Dark(a1.Left + a1.Width / 2, a1.Top), "garis atas A1");
            Assert.False(Dark(a1.Right - 1, a1.Top + a1.Height / 2), "di dalam rentang tidak ada garis");
            Assert.False(Dark(c4.Left + c4.Width / 2, c4.Bottom - 1), "sel tanpa garis tepi hanya garis kisi");
        });
    }
}
