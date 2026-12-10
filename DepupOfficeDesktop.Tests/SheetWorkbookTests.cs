using System.IO.Compression;
using System.Reflection;
using System.Text;
using System.Windows.Forms;
using DepupOfficeDesktop.Core;
using DepupOfficeDesktop.Forms;
using Xunit;

namespace DepupOfficeDesktop.Tests;

/// <summary>
/// Buku kerja Excel di editor PC: semua lembar terbaca dalam urutan tab, angka desimal tidak berubah, rumus Excel yang
/// tidak dihitung editor tetap utuh, Simpan menimpa berkas yang sama tanpa membuat PDF, CSV tetap memakai pemisahnya.
/// </summary>
[Collection(StorageCollection.Name)]
public sealed class SheetWorkbookTests : IDisposable
{
    private readonly TestStorage _t = new();
    public void Dispose() => _t.Dispose();

    private const string S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private const string R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private const string PR = "http://schemas.openxmlformats.org/package/2006/relationships";
    private const BindingFlags Any = BindingFlags.Instance | BindingFlags.NonPublic;

    private static void Sta(Action body)
    {
        Exception? err = null;
        var th = new Thread(() => { try { body(); } catch (Exception ex) { err = ex; } });
        th.SetApartmentState(ApartmentState.STA);
        th.Start(); th.Join();
        if (err != null) throw err;
    }

    private static List<List<SheetCell>> Matrix(SheetEditorForm f) => (List<List<SheetCell>>)typeof(SheetEditorForm).GetField("_matrix", Any)!.GetValue(f)!;
    private static string Show(SheetEditorForm f, int r, int c) => (string)typeof(SheetEditorForm).GetMethod("DisplayValue", Any)!.Invoke(f, new object[] { r, c })!;

    private static SheetEditorForm OpenShown(string path)
    {
        var form = new SheetEditorForm(path) { ShowInTaskbar = false, StartPosition = FormStartPosition.Manual, Location = new System.Drawing.Point(-4000, -4000) };
        form.Show();
        return form;
    }

    private static void Zip(string path, params (string Name, string Xml)[] parts)
    {
        using var z = ZipFile.Open(path, ZipArchiveMode.Create);
        foreach (var (name, xml) in parts)
        {
            using var w = new StreamWriter(z.CreateEntry(name).Open(), new UTF8Encoding(false));
            w.Write(xml);
        }
    }

    private static string Entry(string xlsx, string name)
    {
        using var z = ZipFile.OpenRead(xlsx);
        using var sr = new StreamReader(z.GetEntry(name)!.Open());
        return sr.ReadToEnd();
    }

    /// <summary>
    /// Buku kerja ala Excel: tab "Ringkasan" (sheet3.xml) di depan, "Data 2024" (sheet1.xml), "Rahasia" (tersembunyi);
    /// rumus bersama, rumus lintas lembar &amp; XLOOKUP, angka 0.125 dan 1.234, format tanggal, format bersyarat, grafik.
    /// </summary>
    private string ExcelLikeBook()
    {
        string path = _t.F($"buku_{Guid.NewGuid():N}.xlsx");
        Zip(path,
            ("[Content_Types].xml", "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"/>"),
            ("_rels/.rels", $"<Relationships xmlns=\"{PR}\"><Relationship Id=\"rId1\" Type=\"{R}/officeDocument\" Target=\"xl/workbook.xml\"/></Relationships>"),
            ("xl/_rels/workbook.xml.rels", $"<Relationships xmlns=\"{PR}\">" +
                $"<Relationship Id=\"rId1\" Type=\"{R}/worksheet\" Target=\"worksheets/sheet1.xml\"/>" +
                $"<Relationship Id=\"rId2\" Type=\"{R}/worksheet\" Target=\"worksheets/sheet2.xml\"/>" +
                $"<Relationship Id=\"rId3\" Type=\"{R}/worksheet\" Target=\"/xl/worksheets/sheet3.xml\"/>" +
                $"<Relationship Id=\"rId4\" Type=\"{R}/styles\" Target=\"styles.xml\"/>" +
                $"<Relationship Id=\"rId5\" Type=\"{R}/sharedStrings\" Target=\"sharedStrings.xml\"/></Relationships>"),
            ("xl/workbook.xml", $"<workbook xmlns=\"{S}\" xmlns:r=\"{R}\"><sheets>" +
                "<sheet name=\"Ringkasan\" sheetId=\"3\" r:id=\"rId3\"/>" +
                "<sheet name=\"Data 2024\" sheetId=\"1\" r:id=\"rId1\"/>" +
                "<sheet name=\"Rahasia\" sheetId=\"2\" state=\"hidden\" r:id=\"rId2\"/></sheets></workbook>"),
            ("xl/sharedStrings.xml", $"<sst xmlns=\"{S}\"><si><t>Nama</t></si><si><t>Nilai</t></si><si><t>Budi</t></si><si><t>Sari</t></si><si><t>kode</t></si></sst>"),
            ("xl/styles.xml", $"<styleSheet xmlns=\"{S}\"><fonts count=\"1\"><font><sz val=\"11\"/><color theme=\"1\"/><name val=\"Calibri\"/></font></fonts>" +
                "<fills count=\"2\"><fill><patternFill patternType=\"none\"/></fill><fill><patternFill patternType=\"gray125\"/></fill></fills>" +
                "<borders count=\"1\"><border><left/><right/><top/><bottom/><diagonal/></border></borders>" +
                "<cellXfs count=\"2\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/><xf numFmtId=\"14\" fontId=\"0\" fillId=\"0\" borderId=\"0\" applyNumberFormat=\"1\"/></cellXfs></styleSheet>"),
            ("xl/worksheets/sheet1.xml", $"<worksheet xmlns=\"{S}\"><sheetData>" +
                "<row r=\"1\"><c r=\"A1\" t=\"s\"><v>0</v></c><c r=\"B1\" t=\"s\"><v>1</v></c></row>" +
                "<row r=\"2\"><c r=\"A2\" t=\"s\"><v>2</v></c><c r=\"B2\"><v>0.125</v></c><c r=\"C2\"><f t=\"shared\" ref=\"C2:C3\" si=\"0\">B2*2</f><v>0.25</v></c></row>" +
                "<row r=\"3\"><c r=\"A3\" t=\"s\"><v>3</v></c><c r=\"B3\"><v>1.234</v></c><c r=\"C3\"><f t=\"shared\" si=\"0\"/><v>2.468</v></c></row>" +
                "<row r=\"4\"><c r=\"B4\"><f>SUM(B2:B3)</f><v>1.359</v></c><c r=\"D4\" s=\"1\"><v>45292</v></c></row>" +
                "</sheetData><conditionalFormatting sqref=\"B2:B3\"><cfRule type=\"cellIs\" dxfId=\"0\" priority=\"1\" operator=\"greaterThan\"><formula>1</formula></cfRule></conditionalFormatting></worksheet>"),
            ("xl/worksheets/sheet2.xml", $"<worksheet xmlns=\"{S}\"><sheetData><row r=\"1\"><c r=\"A1\" t=\"s\"><v>4</v></c><c r=\"B1\"><v>42</v></c></row></sheetData></worksheet>"),
            ("xl/worksheets/sheet3.xml", $"<worksheet xmlns=\"{S}\"><sheetData><row r=\"1\">" +
                "<c r=\"A1\"><f>'Data 2024'!B4*10</f><v>13.59</v></c>" +
                "<c r=\"B1\"><f>_xlfn.XLOOKUP(\"Sari\",'Data 2024'!A2:A3,'Data 2024'!B2:B3)</f><v>1.234</v></c>" +
                "</row></sheetData></worksheet>"),
            ("xl/charts/chart1.xml", "<c:chartSpace xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\"/>"));
        return path;
    }

    [Fact]
    public void AllSheetsAreReadInTabOrderWithTheirNames()
    {
        string path = ExcelLikeBook();
        var book = OfficeReader.ReadXlsxBook(path)!;
        Assert.Equal(new[] { "Ringkasan", "Data 2024", "Rahasia" }, book.Sheets.Select(s => s.Name));
        Assert.Equal(new[] { false, false, true }, book.Sheets.Select(s => s.Hidden));

        var data = book.Sheets[1];
        Assert.Equal("0,125", data.Rows[1][1]);            // koma desimal, sama dengan hasil rumus di editor
        Assert.Equal("1,2340", data.Rows[2][1]);           // 1.234 dari Excel tidak terbaca seribu dua ratus …
        Assert.Equal(1.234, SheetNumber.Parse(data.Rows[2][1]));
        Assert.Equal("=B2*2", data.Rows[1][2]);
        Assert.Equal("=B3*2", data.Rows[2][2]);            // rumus bersama Excel diurai per sel
        Assert.Equal("=SUM(B2:B3)", data.Rows[3][1]);

        var summary = book.Sheets[0];
        Assert.Equal("'Data 2024'!B4*10", summary.KeptFormulas[(0, 0)]);
        Assert.Equal("13,59", summary.Rows[0][0]);
        Assert.StartsWith("_xlfn.XLOOKUP(", summary.KeptFormulas[(0, 1)]);

        Assert.Contains("grafik", book.Unsupported);
        Assert.Contains("format bersyarat", book.Unsupported);
        // format tanggal bawaan Excel (id 14) kini dibawa editor, tidak lagi dilaporkan hilang
        Assert.DoesNotContain(book.Unsupported, u => u.StartsWith("format angka"));
        Assert.Equal("dd/mm/yyyy", data.Styles[(3, 3)].NumFmt);
        Assert.Equal("45292", data.Rows[3][3]);
        Assert.Empty(book.Skipped);

        // pemakai lama (penampil, grafik): lembar pertama = tab paling kiri, bukan sheet1.xml
        var first = OfficeReader.ReadXlsx(path)!;
        Assert.Equal("Ringkasan", first.Name);
        Assert.Equal("13.59", first.Rows[0][0]);
    }

    [Fact]
    public void EditorShowsEverySheetAndSavesThemInPlaceWithoutPdf()
    {
        string path = ExcelLikeBook();
        string dir = Path.GetDirectoryName(path)!;
        Sta(() =>
        {
            using var form = OpenShown(path);
            Assert.Equal(3, form.SheetCount);
            Assert.Equal("Ringkasan", form.SheetName(0));
            Assert.Equal(0, form.ActiveSheet);
            Assert.Equal("13,59", Show(form, 0, 0));
            Assert.NotEmpty(form.LossyItems);

            form.SwitchSheet(1);
            Assert.Equal("Budi", Matrix(form)[1][0].ValStr);
            Assert.Equal("1,359", Show(form, 3, 1));          // 0,125 + 1,234 (dulu 125 + 1234)
            Assert.Equal("2,468", Show(form, 2, 2));
            Matrix(form)[1][0].ValStr = "Budi S.";

            Assert.True(form.SaveTo(path));
            Assert.False(form.IsDirty);
            Assert.Equal(path, form.SavePath);
            Assert.Empty(form.LossyItems);                    // berkas itu kini hasil editor ini sendiri
            form.Close();
        });

        Assert.Empty(Directory.GetFiles(dir, "*.pdf"));
        Assert.Empty(_t.OutFiles("*.pdf"));                 // dulu: "LAPORAN SPREADSHEET EXCEL" otomatis di folder hasil
        Assert.Empty(Directory.GetFiles(dir, "*.tmp"));
        var back = OfficeReader.ReadXlsxBook(path)!;
        Assert.Equal(new[] { "Ringkasan", "Data 2024", "Rahasia" }, back.Sheets.Select(s => s.Name));
        Assert.Equal(new[] { false, false, true }, back.Sheets.Select(s => s.Hidden));
        Assert.Equal("Budi S.", back.Sheets[1].Rows[1][0]);
        Assert.Equal("0,125", back.Sheets[1].Rows[1][1]);
        Assert.Equal("1,2340", back.Sheets[1].Rows[2][1]);
        Assert.Equal("=B3*2", back.Sheets[1].Rows[2][2]);
        Assert.Equal("'Data 2024'!B4*10", back.Sheets[0].KeptFormulas[(0, 0)]);
        Assert.Equal("13,59", back.Sheets[0].Rows[0][0]);
        Assert.Equal("42", back.Sheets[2].Rows[0][1]);
        string wb = Entry(path, "xl/workbook.xml");
        Assert.Contains("fullCalcOnLoad=\"1\"", wb);
        Assert.Contains("state=\"hidden\"", wb);
        Assert.Contains("<v>0.125</v>", Entry(path, "xl/worksheets/sheet2.xml"));
    }

    [Fact]
    public void RenamingOrDeletingASheetUpdatesKeptFormulas()
    {
        string path = ExcelLikeBook();
        Sta(() =>
        {
            using var form = OpenShown(path);
            form.RenameSheet(1, "Data Baru");
            Assert.Equal("'Data Baru'!B4*10", Matrix(form)[0][0].KeptFormula);
            Assert.Contains("'Data Baru'!A2:A3", Matrix(form)[0][1].KeptFormula);
            Assert.NotNull(form.SheetNameProblem("rahasia", 1));     // nama sudah dipakai lembar lain (tanpa beda huruf besar/kecil)
            Assert.NotNull(form.SheetNameProblem("a/b", 1));
            Assert.Null(form.SheetNameProblem("Data Lain", 1));

            form.DeleteSheet(1, ask: false);
            Assert.Equal(2, form.SheetCount);
            Assert.Equal("#REF!B4*10", Matrix(form)[0][0].KeptFormula);
            Assert.True(form.IsDirty);

            form.AddSheet();
            Assert.Equal(3, form.SheetCount);
            Assert.Equal(1, form.ActiveSheet);                // lembar baru di kanan lembar aktif dan langsung dibuka
            Assert.Equal("Lembar3", form.SheetName(1));
            SetField(form, "_dirty", false);
            form.Close();
        });
    }

    private static void SetField(SheetEditorForm f, string field, object value) => typeof(SheetEditorForm).GetField(field, Any)!.SetValue(f, value);

    [Fact]
    public void CtrlSSavesTheOpenFileAndKeepsCsvSeparator()
    {
        string xlsx = _t.F("rekap.xlsx");
        XlsxWriter.Write(xlsx, "Rekap", new[] { new[] { "Nama", "Nilai" }, new[] { "Ani", "3.14159" } }, null, 2);
        string csv = _t.F("data.csv");
        File.WriteAllText(csv, "kota;jumlah\nBandung;1,5\n", new UTF8Encoding(false));
        Sta(() =>
        {
            using (var form = OpenShown(xlsx))
            {
                Assert.Empty(form.LossyItems);                // berkas buatan editor sendiri: aman ditimpa
                Matrix(form)[1][0].ValStr = "Ani R.";
                SetField(form, "_dirty", true);
                var msg = Message.Create(form.Handle, 0x0100, (IntPtr)(int)Keys.S, IntPtr.Zero);
                var args = new object[] { msg, Keys.Control | Keys.S };
                Assert.True((bool)typeof(SheetEditorForm).GetMethod("ProcessCmdKey", Any)!.Invoke(form, args)!);
                Assert.False(form.IsDirty);
                form.Close();
            }
            using (var form = OpenShown(csv))
            {
                Assert.Equal("data", form.SheetName(0));
                Matrix(form)[1][0].ValStr = "Bogor";
                Assert.True(form.SaveTo(csv));
                form.Close();
            }
        });

        var back = OfficeReader.ReadXlsx(xlsx)!;
        Assert.Equal("Ani R.", back.Rows[1][0]);
        Assert.Equal("3.14159", back.Rows[1][1]);         // dulu tersimpan 314159
        Assert.Contains("<v>3.14159</v>", Entry(xlsx, "xl/worksheets/sheet1.xml"));
        Assert.Equal("kota;jumlah\r\nBogor;1,5\r\n", File.ReadAllText(csv));
        Assert.Empty(Directory.GetFiles(_t.In, "*.pdf"));
        Assert.Empty(_t.OutFiles("*.pdf"));
    }

    [Fact]
    public void WriterKeepsSheetOrderAndMakesNamesValid()
    {
        string path = _t.F("nama.xlsx");
        var rows = new[] { new[] { "x" } };
        XlsxWriter.WriteBook(path, new[]
        {
            new XlsxWriter.SheetOut("Data", rows),
            new XlsxWriter.SheetOut("data", rows),
            new XlsxWriter.SheetOut("A/B: [C]", rows) { Hidden = true },
            new XlsxWriter.SheetOut("", rows),
            new XlsxWriter.SheetOut("History", rows),
            new XlsxWriter.SheetOut("'Kutip'", rows),
            new XlsxWriter.SheetOut(new string('n', 40), rows),
        }, activeSheet: 2);
        var book = OfficeReader.ReadXlsxBook(path)!;
        Assert.Equal(new[] { "Data", "data (2)", "A_B_ _C_", "Sheet4", "Sheet5", "Kutip", new string('n', 31) }, book.Sheets.Select(s => s.Name));
        Assert.True(book.Sheets[2].Hidden);
        string wb = Entry(path, "xl/workbook.xml");
        Assert.DoesNotContain("activeTab", wb);              // tab aktif tersembunyi → tab tampak pertama
        Assert.Contains("tabSelected=\"1\"", Entry(path, "xl/worksheets/sheet1.xml"));
    }

    [Fact]
    public void NumbersReadTheSameInEditorAndFile()
    {
        Assert.Equal(0.125, SheetNumber.Parse("0.125"));
        Assert.Equal(0.125, SheetNumber.Parse("0,125"));
        Assert.Equal(1234, SheetNumber.Parse("1.234"));
        Assert.Equal(1.234, SheetNumber.Parse("1.2340"));
        Assert.Equal(1.5, SheetNumber.Parse("1,5"));
        Assert.Equal(1.5, SheetNumber.Parse("1.5"));
        Assert.Equal(3.14159, SheetNumber.Parse("3.14159"));
        Assert.Equal(1234.567, SheetNumber.Parse("1234.567"));
        Assert.Equal(15000, SheetNumber.Parse("Rp 15.000"));
        Assert.Equal(15000, SheetNumber.Parse("$15.000", "$"));
        Assert.Equal(1234.5, SheetNumber.Parse("1.234,5"));
        Assert.Equal(1234.5, SheetNumber.Parse("1,234.5"));
        Assert.Equal(12345678, SheetNumber.Parse("12.345.678"));
        Assert.Equal(-0.5, SheetNumber.Parse("-0.5"));
        Assert.Equal(0.001, SheetNumber.Parse("1E-3"));
        Assert.Null(SheetNumber.Parse("007"));
        Assert.Null(SheetNumber.Parse("abc"));
        Assert.Null(SheetNumber.Parse("12-3"));

        Assert.Equal("1,2340", SheetNumber.FromInvariant("1.234"));
        Assert.Equal("-12,3450", SheetNumber.FromInvariant("-12.345"));
        Assert.Equal("0,125", SheetNumber.FromInvariant("0.125"));
        Assert.Equal("3,14159", SheetNumber.FromInvariant("3.14159"));
        Assert.Equal("1234,5", SheetNumber.FromInvariant("1234.5"));
        Assert.Equal("0.3", SheetNumber.Shorten("0.30000000000000004"));
        Assert.Equal(1.234, SheetNumber.Parse(SheetNumber.FromInvariant("1.234")));
        Assert.Equal("45292", SheetNumber.FromInvariant("45292"));
        Assert.Equal("1.2345678901234567E+20", SheetNumber.FromInvariant("1.2345678901234567E+20"));
    }

    [Fact]
    public void FormulaReferencesShiftAndFollowSheetNames()
    {
        Assert.Equal("='AB12'!B2+C3", FormulaRefs.Shift("='AB12'!A1+B2", 1, 1));
        Assert.Equal("=SUM(B:B)", FormulaRefs.Shift("=SUM(A:A)", 0, 1));
        Assert.Equal("=SUM($A:$A)", FormulaRefs.Shift("=SUM($A:$A)", 0, 1));
        Assert.Equal("=SUM(2:3)", FormulaRefs.Shift("=SUM(1:2)", 1, 0));
        Assert.Equal("=ZZZ1+A2", FormulaRefs.Shift("=ZZZ1+A1", 1, 0));
        Assert.Equal("=\"it's A1\"&B2", FormulaRefs.Shift("=\"it's A1\"&A1", 1, 1));

        Assert.Equal("Ringkas!B4*10+Data!A1", FormulaRefs.RenameSheet("'Data 2024'!B4*10+Data!A1", "data 2024", "Ringkas"));
        Assert.Equal("'Baru Sekali'!A1&\"Data!A1\"", FormulaRefs.RenameSheet("Data!A1&\"Data!A1\"", "Data", "Baru Sekali"));
        Assert.Equal("[1]Data!A1", FormulaRefs.RenameSheet("[1]Data!A1", "Data", "Lain"));
        Assert.Equal("#REF!A1+B1", FormulaRefs.DropSheet("Data!A1+B1", "data"));
        Assert.Equal("'AB12'", FormulaRefs.QuoteSheet("AB12"));
        Assert.Equal("Data", FormulaRefs.QuoteSheet("Data"));
        Assert.Equal("'It''s'", FormulaRefs.QuoteSheet("It's"));
    }
}
