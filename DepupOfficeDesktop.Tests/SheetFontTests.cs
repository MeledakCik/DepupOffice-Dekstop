using System.Drawing;
using System.IO.Compression;
using System.Reflection;
using System.Text;
using System.Windows.Forms;
using DepupOfficeDesktop.Core;
using DepupOfficeDesktop.Forms;
using Xunit;

namespace DepupOfficeDesktop.Tests;

/// <summary>
/// Huruf sel Spreadsheet (warna, ukuran, jenis), teks terbungkus, perataan tegak, dan tinggi baris: terbaca dari berkas
/// Excel tanpa peringatan "hilang saat disimpan", tertulis kembali apa adanya, dan bisa diatur di editor.
/// </summary>
[Collection(StorageCollection.Name)]
public sealed class SheetFontTests : IDisposable
{
    private readonly TestStorage _t = new();
    public void Dispose() => _t.Dispose();

    private const string S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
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
    private static DataGridView Grid(SheetEditorForm f) => (DataGridView)typeof(SheetEditorForm).GetField("_grid", Any)!.GetValue(f)!;
    private static Dictionary<int, float> RowH(SheetEditorForm f) => (Dictionary<int, float>)typeof(SheetEditorForm).GetField("_rowH", Any)!.GetValue(f)!;
    private static void Call(SheetEditorForm f, string name, params object[] args) => typeof(SheetEditorForm).GetMethod(name, Any)!.Invoke(f, args);

    private static SheetEditorForm OpenShown(string? path, string? template = null)
    {
        var form = new SheetEditorForm(path, template) { ShowInTaskbar = false, StartPosition = FormStartPosition.Manual, Location = new Point(-4000, -4000) };
        form.Show();
        return form;
    }

    /// <summary>Tutup tanpa dialog "Simpan perubahan?" (perubahan uji sengaja tidak disimpan).</summary>
    internal static void CloseClean(SheetEditorForm f)
    {
        typeof(SheetEditorForm).GetField("_dirty", Any)!.SetValue(f, false);
        f.Close();
    }

    private static void Select(SheetEditorForm f, int r, int c)
    {
        var g = Grid(f);
        g.ClearSelection();
        g.CurrentCell = g.Rows[r].Cells[c];
        g.Rows[r].Cells[c].Selected = true;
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

    /// <summary>Buku kerja ala Excel: huruf bawaan Arial 10, warna tema + tint, isi warna tema, perataan tegak, tinggi baris.</summary>
    private string ExcelStyledBook()
    {
        string path = _t.F("gaya.xlsx");
        Zip(path,
            ("[Content_Types].xml", "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"/>"),
            ("_rels/.rels", "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.xml\"/></Relationships>"),
            ("xl/workbook.xml", $"<workbook xmlns=\"{S}\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"><sheets><sheet name=\"Data\" sheetId=\"1\" r:id=\"rId1\"/></sheets></workbook>"),
            ("xl/_rels/workbook.xml.rels", "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet1.xml\"/>" +
                "<Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/>" +
                "<Relationship Id=\"rId3\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme\" Target=\"theme/theme1.xml\"/></Relationships>"),
            ("xl/theme/theme1.xml", "<a:theme xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"><a:themeElements><a:clrScheme name=\"Uji\">" +
                "<a:dk1><a:sysClr val=\"windowText\" lastClr=\"000000\"/></a:dk1><a:lt1><a:sysClr val=\"window\" lastClr=\"FFFFFF\"/></a:lt1>" +
                "<a:dk2><a:srgbClr val=\"0E2841\"/></a:dk2><a:lt2><a:srgbClr val=\"E8E8E8\"/></a:lt2><a:accent1><a:srgbClr val=\"156082\"/></a:accent1>" +
                "<a:accent2><a:srgbClr val=\"E97132\"/></a:accent2></a:clrScheme></a:themeElements></a:theme>"),
            ("xl/styles.xml", $"<styleSheet xmlns=\"{S}\">" +
                "<fonts count=\"4\">" +
                "<font><sz val=\"10\"/><color theme=\"1\"/><name val=\"Arial\"/></font>" +
                "<font><b/><sz val=\"16\"/><color theme=\"4\"/><name val=\"Arial\"/></font>" +                       // judul: aksen 1, 16 pt
                "<font><sz val=\"10\"/><color rgb=\"FFC00000\"/><name val=\"Times New Roman\"/></font>" +
                "<font><sz val=\"10\"/><color theme=\"1\"/><name val=\"Arial\"/><vertAlign val=\"superscript\"/></font>" +
                "</fonts>" +
                "<fills count=\"3\"><fill><patternFill patternType=\"none\"/></fill><fill><patternFill patternType=\"gray125\"/></fill>" +
                "<fill><patternFill patternType=\"solid\"><fgColor theme=\"5\" tint=\"0.59999389629810485\"/></patternFill></fill></fills>" +
                "<borders count=\"1\"><border/></borders>" +
                "<cellXfs count=\"5\"><xf fontId=\"0\" fillId=\"0\" borderId=\"0\"/>" +
                "<xf fontId=\"1\" fillId=\"2\" borderId=\"0\" applyAlignment=\"1\"><alignment vertical=\"center\"/></xf>" +
                "<xf fontId=\"2\" fillId=\"0\" borderId=\"0\" applyAlignment=\"1\"><alignment vertical=\"top\" wrapText=\"1\"/></xf>" +
                "<xf fontId=\"0\" fillId=\"0\" borderId=\"0\" applyAlignment=\"1\"><alignment vertical=\"bottom\"/></xf>" +
                "<xf fontId=\"3\" fillId=\"0\" borderId=\"0\"/></cellXfs></styleSheet>"),
            ("xl/worksheets/sheet1.xml", $"<worksheet xmlns=\"{S}\"><sheetData>" +
                "<row r=\"1\" ht=\"30\" customHeight=\"1\"><c r=\"A1\" s=\"1\" t=\"inlineStr\"><is><t>Laporan</t></is></c></row>" +
                "<row r=\"2\" ht=\"26.25\"><c r=\"A2\" s=\"2\" t=\"inlineStr\"><is><t>Catatan panjang yang dibungkus</t></is></c><c r=\"B2\" s=\"3\"><v>5</v></c></row>" +
                "<row r=\"3\" hidden=\"1\"><c r=\"A3\"><v>7</v></c></row>" +
                "<row r=\"4\"><c r=\"A4\" s=\"4\" t=\"inlineStr\"><is><t>x2</t></is></c></row>" +
                "</sheetData></worksheet>"));
        return path;
    }

    [Fact]
    public void ExcelFontsWrapAlignmentAndRowHeightsAreReadWithoutLossWarnings()
    {
        var book = OfficeReader.ReadXlsxBook(ExcelStyledBook())!;
        Assert.Equal("Arial", book.FontName);
        Assert.Equal(10f, book.FontSize);
        var sh = book.Sheets[0];

        var title = sh.Styles[(0, 0)];
        Assert.True(title.Bold);
        Assert.Equal(16f, title.FontSize);
        Assert.Null(title.FontName);                                       // = huruf bawaan buku kerja
        Assert.Equal(unchecked((int)0xFF156082), title.FontColor);         // tema 4 = aksen 1 dari theme1.xml
        Assert.Equal(VAlign.CENTER, title.VertAlign);
        // isi warna tema (aksen 2) + tint 0,6 terbaca sebagai rgb yang lebih terang
        var fill = Color.FromArgb(title.Fill);
        Assert.True(fill.R >= 0xE9 && fill.G > 0x71 && fill.B > 0x32, $"isi {fill}");
        Assert.NotEqual(0xE97132, title.Fill & 0xFFFFFF);

        var note = sh.Styles[(1, 0)];
        Assert.Equal("Times New Roman", note.FontName);
        Assert.Equal(unchecked((int)0xFFC00000), note.FontColor);
        Assert.True(note.Wrap);
        Assert.Equal(VAlign.TOP, note.VertAlign);
        Assert.Equal(VAlign.BOTTOM, sh.Styles[(1, 1)].VertAlign);

        Assert.Equal(30f, sh.RowH[0]);
        Assert.False(sh.RowH.ContainsKey(1));                              // tinggi pas otomatis Excel: dihitung ulang
        Assert.Equal(0f, sh.RowH[2]);                                      // baris tersembunyi

        // yang dulu selalu diperingatkan kini dibawa editor; superskrip belum
        Assert.Equal(new[] { "huruf superskrip / subskrip di sel" }, book.Unsupported.ToArray());
    }

    [Fact]
    public void WriterKeepsFontsWrapAlignmentRowHeightsAndBookFont()
    {
        string path = _t.F("tulis.xlsx");
        var styles = new Dictionary<(int, int), SheetStyle>
        {
            [(0, 0)] = new(Bold: true, FontSize: 18f, FontColor: unchecked((int)0xFF1F4E79), VertAlign: VAlign.CENTER),
            [(1, 0)] = new(Wrap: true, VertAlign: VAlign.TOP, FontName: "Georgia"),
            [(1, 1)] = new(Align: HAlign.RIGHT),
        };
        XlsxWriter.WriteBook(path, new[]
        {
            new XlsxWriter.SheetOut("Uji", new IReadOnlyList<string>[] { new[] { "Judul", "" }, new[] { "Teks panjang sekali", "12" }, new[] { "x", "" } })
            {
                ColumnCount = 2,
                StyleOf = (r, c) => styles.TryGetValue((r, c), out var st) ? st : null,
                RowHeights = new Dictionary<int, float> { [0] = 32.5f, [2] = 0f }
            }
        }, 0, "Aptos Narrow", 11f);

        string sheet = Entry(path, "xl/worksheets/sheet1.xml"), st = Entry(path, "xl/styles.xml");
        Assert.Contains("<row r=\"1\" ht=\"32.5\" customHeight=\"1\">", sheet);
        Assert.Contains("<row r=\"3\" hidden=\"1\">", sheet);
        Assert.Contains("<name val=\"Aptos Narrow\"/>", st);                // huruf bawaan buku kerja tetap
        Assert.Contains("<sz val=\"18\"/><color rgb=\"FF1F4E79\"/>", st);
        Assert.Contains("<name val=\"Georgia\"/>", st);
        Assert.Contains("<alignment vertical=\"top\" wrapText=\"1\"/>", st);
        Assert.Contains("<alignment horizontal=\"right\"/>", st);           // tidak lagi ditambah vertical="center" sendiri

        var back = OfficeReader.ReadXlsxBook(path)!;
        Assert.Empty(back.Unsupported);
        Assert.Equal("Aptos Narrow", back.FontName);
        var s = back.Sheets[0];
        Assert.Equal(styles[(0, 0)], s.Styles[(0, 0)]);
        Assert.Equal(styles[(1, 0)], s.Styles[(1, 0)]);
        Assert.Equal(styles[(1, 1)], s.Styles[(1, 1)]);
        Assert.Equal(32.5f, s.RowH[0]);
        Assert.Equal(0f, s.RowH[2]);
    }

    [Fact]
    public void EditorSetsFontsWrapAlignmentAndRowHeightsAndSavesThem() => Sta(() =>
    {
        string path = ExcelStyledBook();
        using var form = OpenShown(path);
        var m = Matrix(form);
        Assert.Equal(16f, m[0][0].FontSize);
        Assert.Equal("Times New Roman", m[1][0].FontName);
        Assert.True(m[1][0].Wrap);

        // baris bertinggi khusus & tersembunyi tampak di grid; baris teks terbungkus ikut meninggi
        var grid = Grid(form);
        Assert.True(grid.Rows[0].Height > grid.RowTemplate.Height);
        Assert.False(grid.Rows[2].Visible);

        Select(form, 3, 1);
        form.SetFontNameSelection("Georgia");
        form.SetFontSizeSelection(14f);
        form.SetFontColorSelection(Color.FromArgb(0x38, 0x76, 0x1D));
        form.ToggleWrapSelection();
        form.SetVAlignSelection(VAlign.TOP);
        var c = m[3][1];
        Assert.Equal("Georgia", c.FontName);
        Assert.Equal(14f, c.FontSize);
        Assert.Equal(Color.FromArgb(0x38, 0x76, 0x1D).ToArgb(), c.FontColor.ToArgb());
        Assert.True(c.Wrap);
        Assert.Equal(VAlign.TOP, c.VertAlign);

        form.SetFontNameSelection("arial");                                // = huruf bawaan buku kerja → bawaan
        Assert.Null(c.FontName);
        form.SetFontSizeSelection(10f);
        Assert.Equal(0f, c.FontSize);
        form.StepFontSelection(+1);
        Assert.Equal(11f, c.FontSize);
        form.Undo();
        Assert.Equal(0f, Matrix(form)[3][1].FontSize);

        RowH(form)[3] = 40f;
        Call(form, "RenderGrid");
        Assert.True(Grid(form).Rows[3].Height > Grid(form).RowTemplate.Height);
        Call(form, "ShowAllRows");
        Assert.True(Grid(form).Rows[2].Visible);

        string outPath = Path.ChangeExtension(path, ".salin.xlsx");
        Assert.True(form.SaveTo(outPath));
        var back = OfficeReader.ReadXlsxBook(outPath)!;
        Assert.Equal("Arial", back.FontName);
        Assert.Equal(10f, back.FontSize);
        var sh = back.Sheets[0];
        Assert.Equal(16f, sh.Styles[(0, 0)].FontSize);
        Assert.Equal("Times New Roman", sh.Styles[(1, 0)].FontName);
        Assert.True(sh.Styles[(3, 1)].Wrap);
        Assert.Equal(VAlign.TOP, sh.Styles[(3, 1)].VertAlign);
        Assert.Equal(unchecked((int)0xFF38761D), sh.Styles[(3, 1)].FontColor);
        Assert.Equal(30f, sh.RowH[0]);
        Assert.Equal(40f, sh.RowH[3]);
        Assert.False(sh.RowH.ContainsKey(2));                             // ditampilkan lagi sebelum disimpan
        form.Close();
    });

    [Fact]
    public void ClearFormatResetsFontsAndPrintUsesCellFonts() => Sta(() =>
    {
        using var form = OpenShown(null, SheetEditorForm.TEMPLATE_BLANK);
        var m = Matrix(form);
        Select(form, 0, 0);
        Grid(form).CurrentCell = Grid(form).Rows[0].Cells[0];
        m[0][0].ValStr = "Judul besar";
        form.SetFontSizeSelection(22f);
        form.SetVAlignSelection(VAlign.BOTTOM);
        RowH(form)[0] = 40f;

        // cetak: huruf 2× ukuran bawaan dan tinggi baris khusus ikut ke halaman
        var doc = form.CurrentDoc();
        var cell = doc.Grids[0].Rows[0][0];
        Assert.Equal(2f, cell.Scale, 2);
        Assert.Equal(VAlign.BOTTOM, cell.VertAlign);
        Assert.Equal(40f * SheetLayout.ROW_PT, doc.Plan.RowH[0][0], 2);

        Call(form, "ClearFormatSelection");
        Assert.Equal(0f, m[0][0].FontSize);
        Assert.Equal(VAlign.AUTO, m[0][0].VertAlign);
        Assert.True(m[0][0].FontColor.IsEmpty);
        CloseClean(form);
    });

    [Fact]
    public void PrintLayoutGrowsRowsForLargeFontsAndHidesRows()
    {
        var big = new SheetLayout.Cell("Besar", Scale: 2f);
        var g = new SheetLayout.Grid("Uji", new IReadOnlyList<SheetLayout.Cell>[]
        {
            new[] { big, new SheetLayout.Cell("a") },
            new[] { new SheetLayout.Cell("tersembunyi"), new SheetLayout.Cell("b") },
            new[] { new SheetLayout.Cell("c"), new SheetLayout.Cell("d") },
        }, RowHeights: new Dictionary<int, float> { [1] = 0f });
        var plan = SheetLayout.MakePlan(new[] { g }, (t, b) => t.Length * 5f);
        Assert.Equal(2 * SheetLayout.LINE + 2 * SheetLayout.PAD_Y, plan.RowH[0][0], 2);
        Assert.Equal(0f, plan.RowH[0][1]);
        Assert.DoesNotContain(1, plan.Pages[0].Rows);
        Assert.Equal(VAlign.CENTER, SheetLayout.EffectiveVAlign(VAlign.TOP, tallRow: false));
        Assert.Equal(VAlign.BOTTOM, SheetLayout.EffectiveVAlign(VAlign.AUTO, tallRow: true));
        Assert.Equal(VAlign.TOP, SheetLayout.EffectiveVAlign(VAlign.TOP, tallRow: true));
    }
}
