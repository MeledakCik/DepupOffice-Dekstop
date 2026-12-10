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
/// Urutkan, Saring, dan Bekukan panel di editor Spreadsheet: perilakunya di grid, cetak, dan berkas .xlsx (dibaca kembali
/// tanpa peringatan "hilang saat disimpan").
/// </summary>
[Collection(StorageCollection.Name)]
public sealed class SheetDataTests : IDisposable
{
    private readonly TestStorage _t = new();
    public void Dispose() => _t.Dispose();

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

    private static SheetEditorForm OpenShown(string path)
    {
        var form = new SheetEditorForm(path, null) { ShowInTaskbar = false, StartPosition = FormStartPosition.Manual, Location = new Point(-4000, -4000) };
        form.Show();
        return form;
    }

    private static void Select(SheetEditorForm f, int r, int c)
    {
        var g = Grid(f);
        g.ClearSelection();
        g.CurrentCell = g.Rows[r].Cells[c];
        g.Rows[r].Cells[c].Selected = true;
    }

    /// <summary>Tutup tanpa dialog "Simpan perubahan?" (perubahan uji sengaja tidak disimpan).</summary>
    private static void CloseClean(SheetEditorForm f)
    {
        typeof(SheetEditorForm).GetField("_dirty", Any)!.SetValue(f, false);
        f.Close();
    }

    private string Book(string name, params string[][] rows)
    {
        string path = _t.F(name);
        XlsxWriter.WriteBook(path, new[] { new XlsxWriter.SheetOut("Data", rows) });
        return path;
    }

    private static string SheetXml(string path)
    {
        using var z = ZipFile.OpenRead(path);
        using var r = new StreamReader(z.GetEntry("xl/worksheets/sheet1.xml")!.Open(), Encoding.UTF8);
        return r.ReadToEnd();
    }

    private static string Part(string path, string name)
    {
        using var z = ZipFile.OpenRead(path);
        using var r = new StreamReader(z.GetEntry(name)!.Open(), Encoding.UTF8);
        return r.ReadToEnd();
    }

    private static List<string> Column(SheetEditorForm f, int c) => Matrix(f).Select(row => c < row.Count ? row[c].ValStr : "").ToList();

    [Fact]
    public void SortOrdersNumbersBeforeBlanksKeepsRowsTogetherAndShiftsFormulas() => Sta(() =>
    {
        string path = Book("urut.xlsx",
            new[] { "Nama", "Nilai", "Dua kali" },
            new[] { "Budi", "70", "" },
            new[] { "ani", "90", "" },
            new[] { "Citra", "", "" },
            new[] { "Dodi", "85", "" });
        using var form = OpenShown(path);
        var m = Matrix(form);
        for (int r = 1; r <= 4; r++) m[r][2].ValStr = $"=B{r + 1}*2";

        // kolom kunci = kolom sel aktif; baris judul tebal tidak ikut diurutkan; sel kosong selalu paling bawah
        Select(form, 2, 1);
        form.SortSelection(descending: false);
        m = Matrix(form);
        Assert.Equal(new[] { "Nama", "Budi", "Dodi", "ani", "Citra" }, Column(form, 0).Take(5));
        Assert.Equal(new[] { "Nilai", "70", "85", "90", "" }, Column(form, 1).Take(5));
        Assert.Equal("=B3*2", m[2][2].ValStr);                              // rumus Dodi pindah dari baris 5 ke baris 3

        form.SortSelection(descending: true);
        Assert.Equal(new[] { "Nama", "ani", "Dodi", "Budi", "Citra" }, Column(form, 0).Take(5));

        // teks: urutan abjad tanpa membedakan huruf besar/kecil
        Select(form, 1, 0);
        form.SortSelection(descending: false);
        Assert.Equal(new[] { "Nama", "ani", "Budi", "Citra", "Dodi" }, Column(form, 0).Take(5));
        Assert.Equal(new[] { "Nilai", "90", "70", "", "85" }, Column(form, 1).Take(5));
        Assert.Equal("=B2*2", Matrix(form)[1][2].ValStr);

        form.Undo();
        Assert.Equal(new[] { "Nama", "ani", "Dodi", "Budi", "Citra" }, Column(form, 0).Take(5));
        Assert.Equal("A1:C5", form.CurrentRegion(1, 0)?.Ref());           // wilayah data di sekitar sel (tanpa baris/kolom kosong)
        CloseClean(form);
    });

    [Fact]
    public void FilterHidesRowsPrintsAndSavesThemAndReopensWithTheSameRows() => Sta(() =>
    {
        string path = Book("saring.xlsx",
            new[] { "Kota", "Jumlah" },
            new[] { "Bandung", "5" },
            new[] { "Jakarta", "7" },
            new[] { "Bandung", "2" },
            new[] { "", "4" },
            new[] { "Surabaya", "1" });
        using var form = OpenShown(path);
        Select(form, 0, 0);
        form.ToggleFilter();
        Assert.Equal("A1:B6", form.FilterRange?.Ref());

        form.SetFilterColumn(0, new[] { "bandung" });                       // tanpa membedakan huruf besar/kecil
        Assert.Equal(new[] { 2, 4, 5 }, form.FilteredRows.OrderBy(x => x));
        var grid = Grid(form);
        Assert.True(grid.Rows[1].Visible);
        Assert.False(grid.Rows[2].Visible);
        Assert.False(grid.Rows[5].Visible);

        // cetak hanya baris yang tampak
        var doc = form.CurrentDoc();
        Assert.DoesNotContain(2, doc.Plan.Pages[0].Rows);
        Assert.Contains(3, doc.Plan.Pages[0].Rows);

        // sel kosong ikut ditampilkan
        form.SetFilterColumn(0, new[] { "Bandung", "" });
        Assert.Equal(new[] { 2, 5 }, form.FilteredRows.OrderBy(x => x));

        string outPath = Path.ChangeExtension(path, ".salin.xlsx");
        Assert.True(form.SaveTo(outPath));
        string xml = SheetXml(outPath);
        Assert.Contains("<autoFilter ref=\"A1:B6\"><filterColumn colId=\"0\"><filters blank=\"1\"><filter val=\"Bandung\"/></filters></filterColumn></autoFilter>", xml);
        Assert.Contains("<row r=\"3\" hidden=\"1\"", xml);
        Assert.Contains("_xlnm._FilterDatabase", Part(outPath, "xl/workbook.xml"));

        var back = OfficeReader.ReadXlsxBook(outPath)!;
        Assert.Empty(back.Unsupported);
        var sh = back.Sheets[0];
        Assert.Equal("A1:B6", sh.FilterRange?.Ref());
        Assert.True(sh.FilterShown[0].SetEquals(new[] { "Bandung", "" }));
        Assert.Equal(new[] { 2, 5 }, sh.FilterHidden.OrderBy(x => x));
        Assert.Empty(sh.RowH);                                             // baris tersaring bukan baris yang disembunyikan manual
        CloseClean(form);

        // dibuka lagi: saringan dan baris tersembunyinya kembali
        using var again = OpenShown(outPath);
        Assert.Equal("A1:B6", again.FilterRange?.Ref());
        Assert.Equal(new[] { 2, 5 }, again.FilteredRows.OrderBy(x => x));
        Assert.False(Grid(again).Rows[2].Visible);

        // urut di dalam saringan, lalu hapus pilihan saringan & matikan saringan
        Select(again, 1, 1);
        again.SortSelection(descending: false);
        Assert.Equal(new[] { "Kota", "Surabaya", "Bandung", "", "Bandung", "Jakarta" }, Column(again, 0).Take(6));
        Assert.Equal(new[] { 1, 5 }, again.FilteredRows.OrderBy(x => x));    // disaring ulang sesudah diurutkan
        again.ClearFilterCriteria();
        Assert.Empty(again.FilteredRows);
        Assert.True(Grid(again).Rows[1].Visible);
        again.ToggleFilter();
        Assert.Null(again.FilterRange);
        again.Undo();
        Assert.Equal("A1:B6", again.FilterRange?.Ref());
        CloseClean(again);
    });

    [Fact]
    public void ExcelFiltersAndFrozenPanesAreReadAndAdvancedFiltersAreReported() => Sta(() =>
    {
        string path = Book("excel.xlsx",
            new[] { "Nama", "Nilai" },
            new[] { "a", "1" },
            new[] { "b", "5" },
            new[] { "c", "9" });
        using (var z = ZipFile.Open(path, ZipArchiveMode.Update))
        {
            var e = z.GetEntry("xl/worksheets/sheet1.xml")!;
            string xml;
            using (var r = new StreamReader(e.Open(), Encoding.UTF8)) xml = r.ReadToEnd();
            e.Delete();
            Assert.Contains("workbookViewId=\"0\"/>", xml);
            xml = xml.Replace("workbookViewId=\"0\"/>", "workbookViewId=\"0\"><pane ySplit=\"1\" topLeftCell=\"A2\" activePane=\"bottomLeft\" state=\"frozen\"/></sheetView>")
                     .Replace("<row r=\"2\"", "<row r=\"2\" hidden=\"1\"")
                     .Replace("</sheetData>", "</sheetData><autoFilter ref=\"A1:B4\"><filterColumn colId=\"1\"><customFilters><customFilter operator=\"greaterThan\" val=\"3\"/></customFilters></filterColumn></autoFilter>");
            using var w = new StreamWriter(z.CreateEntry("xl/worksheets/sheet1.xml").Open(), new UTF8Encoding(false));
            w.Write(xml);
        }
        var book = OfficeReader.ReadXlsxBook(path)!;
        var sh = book.Sheets[0];
        Assert.Equal(1, sh.FreezeRows);
        Assert.Equal(0, sh.FreezeCols);
        Assert.Equal("A1:B4", sh.FilterRange?.Ref());
        Assert.Empty(sh.FilterShown);                                      // saringan angka tidak dibawa
        Assert.Equal(new[] { 1 }, sh.FilterHidden);
        Assert.Equal(new[] { "saringan angka, tanggal, atau warna" }, book.Unsupported);

        using var form = OpenShown(path);
        Assert.Equal((1, 0), form.Freeze);
        Assert.True(Grid(form).Rows[0].Frozen);
        Assert.False(Grid(form).Rows[1].Visible);                          // seperti di Excel sampai saringan diterapkan ulang
        form.ReapplyFilter();
        Assert.Empty(form.FilteredRows);
        Assert.True(Grid(form).Rows[1].Visible);
        CloseClean(form);
    });

    [Fact]
    public void FreezePanesApplyToTheGridAndAreSaved() => Sta(() =>
    {
        string path = Book("beku.xlsx",
            new[] { "Nama", "Jan", "Feb" },
            new[] { "a", "1", "2" },
            new[] { "b", "3", "4" });
        using var form = OpenShown(path);
        form.SetFreeze(1, 1);
        var grid = Grid(form);
        Assert.True(grid.Rows[0].Frozen);
        Assert.False(grid.Rows[1].Frozen);
        Assert.True(grid.Columns[0].Frozen);
        Assert.False(grid.Columns[1].Frozen);
        Assert.True(form.IsDirty);

        string outPath = Path.ChangeExtension(path, ".salin.xlsx");
        Assert.True(form.SaveTo(outPath));
        Assert.Contains("<pane xSplit=\"1\" ySplit=\"1\" topLeftCell=\"B2\" activePane=\"bottomRight\" state=\"frozen\"/>", SheetXml(outPath));
        var back = OfficeReader.ReadXlsxBook(outPath)!;
        Assert.Empty(back.Unsupported);
        Assert.Equal(1, back.Sheets[0].FreezeRows);
        Assert.Equal(1, back.Sheets[0].FreezeCols);

        // bekukan di sel aktif, lalu lepas
        Select(form, 2, 2);
        form.SetFreeze(2, 2);
        Assert.True(grid.Rows[1].Frozen);
        Assert.True(grid.Columns[1].Frozen);
        Assert.False(grid.Columns[2].Frozen);
        form.SetFreeze(0, 0);
        Assert.False(grid.Rows[0].Frozen);
        Assert.False(grid.Columns[0].Frozen);
        Assert.Equal((0, 0), form.Freeze);
        CloseClean(form);
    });
}
