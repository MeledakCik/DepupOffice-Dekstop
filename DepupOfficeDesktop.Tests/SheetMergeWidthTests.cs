using System.IO.Compression;
using System.Reflection;
using System.Windows.Forms;
using DepupOfficeDesktop.Core;
using DepupOfficeDesktop.Forms;
using Xunit;

namespace DepupOfficeDesktop.Tests;

/// <summary>Sel gabungan &amp; lebar kolom editor Sheet — model, .xlsx (format Android), tata letak cetak.</summary>
public sealed class SheetMergeWidthTests
{
    private static void Sta(Action body)
    {
        Exception? err = null;
        var th = new Thread(() => { try { body(); } catch (Exception ex) { err = ex; } });
        th.SetApartmentState(ApartmentState.STA);
        th.Start(); th.Join();
        if (err != null) throw err;
    }

    private const BindingFlags Any = BindingFlags.Instance | BindingFlags.NonPublic;
    private static List<List<SheetCell>> Matrix(SheetEditorForm f) => (List<List<SheetCell>>)typeof(SheetEditorForm).GetField("_matrix", Any)!.GetValue(f)!;
    private static DataGridView Grid(SheetEditorForm f) => (DataGridView)typeof(SheetEditorForm).GetField("_grid", Any)!.GetValue(f)!;
    private static void Call(SheetEditorForm f, string name, params object[] args) => typeof(SheetEditorForm).GetMethod(name, Any)!.Invoke(f, args);

    [Fact]
    public void CellRangeParsesAndFormatsLikeExcel()
    {
        Assert.Equal(new CellRange(0, 0, 1, 2), CellRange.Parse("A1:C2"));
        Assert.Equal(new CellRange(0, 0, 1, 2), CellRange.Parse("c2:$A$1"));
        Assert.Equal(new CellRange(9, 27, 9, 27), CellRange.Parse("AB10"));
        Assert.Null(CellRange.Parse("A0"));
        Assert.Null(CellRange.Parse("hello"));
        Assert.Equal("B2:D5", new CellRange(1, 1, 4, 3).Ref());
        Assert.True(new CellRange(0, 0, 1, 1).Intersects(new CellRange(1, 1, 3, 3)));
        Assert.False(new CellRange(0, 0, 1, 1).Intersects(new CellRange(2, 0, 3, 3)));
    }

    [Fact]
    public void XlsxKeepsMergesAndColumnWidths()
    {
        string path = Path.Combine(Path.GetTempPath(), $"merge_{Guid.NewGuid():N}.xlsx");
        try
        {
            IReadOnlyList<string>[] rows = [["Judul laporan", "", ""], ["A", "B", "C"], ["1", "2", "3"]];
            var widths = new Dictionary<int, float> { [0] = 20f, [1] = 0f, [2] = SheetUnits.DEFAULT_COL_W / SheetUnits.DP_PER_CHAR };
            XlsxWriter.Write(path, "Uji", rows, new HashSet<int> { 1 }, 3, null, widths, [new CellRange(0, 0, 0, 2)]);

            string xml;
            using (var zip = ZipFile.OpenRead(path))
            using (var rd = new StreamReader(zip.GetEntry("xl/worksheets/sheet1.xml")!.Open())) xml = rd.ReadToEnd();
            Assert.Contains("<mergeCells count=\"1\"><mergeCell ref=\"A1:C1\"/></mergeCells>", xml);
            Assert.Contains("<col min=\"1\" max=\"1\" width=\"20\" customWidth=\"1\"/>", xml);
            Assert.Contains("hidden=\"1\"", xml);
            Assert.True(xml.IndexOf("</sheetData>", StringComparison.Ordinal) < xml.IndexOf("<mergeCells", StringComparison.Ordinal));   // urutan skema OOXML
            Assert.Contains("<c r=\"A1\" s=\"2\"", xml);   // sel kiri-atas gabungan rata tengah

            var sheet = OfficeReader.ReadXlsx(path, preserveFormulas: true)!;
            Assert.Equal([new CellRange(0, 0, 0, 2)], sheet.Merges);
            Assert.Equal(20f * SheetUnits.DP_PER_CHAR, sheet.ColW[0], 2);
            Assert.Equal(0f, sheet.ColW[1]);
            Assert.Equal(SheetUnits.DEFAULT_COL_W, sheet.ColW[2], 0);   // customWidth="1" → dicatat (sama dengan XlsxBookReader.kt)
        }
        finally { File.Delete(path); }
    }

    [Fact]
    public void ReaderExtendsColumnsToMergeAndDropsMergesBelowData()
    {
        string path = Path.Combine(Path.GetTempPath(), $"merge2_{Guid.NewGuid():N}.xlsx");
        try
        {
            IReadOnlyList<string>[] rows = [["x"], ["y"]];
            XlsxWriter.Write(path, "Uji", rows, null, 1, null, null, [new CellRange(0, 0, 0, 4), new CellRange(20, 0, 21, 1)]);
            var sheet = OfficeReader.ReadXlsx(path)!;
            Assert.Single(sheet.Merges);
            Assert.All(sheet.Rows, r => Assert.Equal(5, r.Count));
        }
        finally { File.Delete(path); }
    }

    [Fact]
    public void MergeKeepsTopLeftValueAndUndoRestoresEverything()
    {
        Sta(() =>
        {
            using var form = new SheetEditorForm();
            var m = Matrix(form);
            string before = m[1][1].ValStr;
            form.ToggleMerge(new CellRange(1, 0, 2, 1), askFirst: false);
            Assert.Equal([new CellRange(1, 0, 2, 1)], form.Merges);
            Assert.Equal("Depup Cloud Pro", m[1][0].ValStr);
            Assert.Equal("", m[1][1].ValStr);
            Assert.Equal("", m[2][0].ValStr);

            form.Undo();
            Assert.Empty(form.Merges);
            Assert.Equal(before, m[1][1].ValStr);
            form.Redo();
            Assert.Single(form.Merges);

            // memilih sel mana pun di dalam gabungan lalu Gabung Sel lagi = pisahkan
            form.ToggleMerge(new CellRange(2, 1, 2, 1));
            Assert.Empty(form.Merges);
            Assert.Equal("", m[1][1].ValStr);   // isi yang terhapus tidak kembali saat dipisah (seperti Excel)
        });
    }

    [Fact]
    public void SingleCellIsNotMergedAndRemovingColumnsTrimsMerges()
    {
        Sta(() =>
        {
            using var form = new SheetEditorForm();
            form.ToggleMerge(new CellRange(0, 0, 0, 0));
            Assert.Empty(form.Merges);

            form.ToggleMerge(new CellRange(0, 2, 0, 3), askFirst: false);
            Assert.Single(form.Merges);
            // "- Kolom": kolom D hilang → gabungan C1:D1 tinggal satu sel → dibuang
            typeof(SheetEditorForm).GetField("_numCols", Any)!.SetValue(form, 3);
            foreach (var row in Matrix(form)) if (row.Count > 3) row.RemoveRange(3, row.Count - 3);
            Call(form, "RenderGrid");
            Assert.Empty(form.Merges);
        });
    }

    [Fact]
    public void ColumnWidthsDriveGridAndPagesAndUndo()
    {
        Sta(() =>
        {
            using var form = new SheetEditorForm();
            var grid = Grid(form);
            // templat bawaan memakai lebar Android: A=160, C=110, D=120 dp
            Assert.Equal(160f, form.ColumnWidthDp(0));
            Assert.Equal(SheetUnits.DEFAULT_COL_W, form.ColumnWidthDp(1));
            Assert.Equal((int)Math.Round(160 * SheetUnits.PX_PER_DP * Theme.Scale), grid.Columns[0].Width);

            form.SetColumnWidths([1], 200f);
            Assert.Equal(200f, form.ColumnWidthDp(1));
            Assert.Equal((int)Math.Round(200 * SheetUnits.PX_PER_DP * Theme.Scale), grid.Columns[1].Width);
            var doc = form.CurrentDoc();
            Assert.Equal(200f * SheetUnits.PT_PER_DP, doc.Plan.ColW[0][1], 2);   // halaman = lebar editor

            form.Undo();
            Assert.Equal(SheetUnits.DEFAULT_COL_W, form.ColumnWidthDp(1));

            // seret batas kolom di grid → model ikut + bisa diurungkan
            grid.Columns[2].Width = (int)Math.Round(300 * SheetUnits.PX_PER_DP * Theme.Scale);
            Assert.Equal(300f, form.ColumnWidthDp(2), 0);
            Assert.True(form.CanUndo);
            form.Undo();
            Assert.Equal(110f, form.ColumnWidthDp(2));
        });
    }

    [Fact]
    public void AutoFitWidensForLongTextAndIgnoresMergedCells()
    {
        Sta(() =>
        {
            using var form = new SheetEditorForm();
            var m = Matrix(form);
            m[2][1].ValStr = "Teks yang sangat panjang sekali untuk satu kolom sempit";
            Assert.True(form.FitColumnDp(1) > 250f);
            form.ToggleMerge(new CellRange(2, 1, 2, 2), askFirst: false);
            Assert.True(form.FitColumnDp(1) < 150f);
        });
    }

    [Fact]
    public void OpeningXlsxRestoresMergesAndWidthsInEditor()
    {
        string path = Path.Combine(Path.GetTempPath(), $"open_{Guid.NewGuid():N}.xlsx");
        try
        {
            IReadOnlyList<string>[] rows = [["Rekap", "", ""], ["Nama", "Nilai", "Ket"], ["Ani", "90", "Lulus"]];
            XlsxWriter.Write(path, "Rekap", rows, new HashSet<int> { 1 }, 3, null,
                new Dictionary<int, float> { [0] = 25f }, [new CellRange(0, 0, 0, 2)]);
            Sta(() =>
            {
                using var form = new SheetEditorForm(path);
                Assert.Equal([new CellRange(0, 0, 0, 2)], form.Merges);
                Assert.Equal(25f * SheetUnits.DP_PER_CHAR, form.ColumnWidthDp(0), 1);
                var doc = form.CurrentDoc();
                var g = doc.Grids[0];
                Assert.Equal(SheetLayout.ALIGN_CENTER, g.Rows[0][0].Align);
                // teks gabungan dibungkus selebar seluruh area (3 kolom), jadi tetap satu baris
                Assert.Single(doc.Plan.Lines[0][0][0]);
            });
        }
        finally { File.Delete(path); }
    }

    [Fact]
    public void CoveredCellsRedirectToAnchorOrSkipPastMerge()
    {
        Sta(() =>
        {
            using var form = new SheetEditorForm { ShowInTaskbar = false, StartPosition = FormStartPosition.Manual, Location = new System.Drawing.Point(-4000, -4000) };
            form.Show();
            var grid = Grid(form);
            void Go(int r, int c) { grid.CurrentCell = grid.Rows[r].Cells[c]; for (int k = 0; k < 5; k++) Application.DoEvents(); }
            form.ToggleMerge(new CellRange(1, 1, 2, 2), askFirst: false);   // B2:C3

            Go(4, 3);                       // dari luar
            Go(2, 2);                       // klik sel tertutup C3 → pindah ke B2
            Assert.Equal((1, 1), (grid.CurrentCell.RowIndex, grid.CurrentCell.ColumnIndex));
            Go(1, 2);                       // panah kanan dari B2 → lewati gabungan ke D2
            Assert.Equal((1, 3), (grid.CurrentCell.RowIndex, grid.CurrentCell.ColumnIndex));
            Go(1, 1);
            Go(2, 1);                       // panah bawah dari B2 → lewati ke B4
            Assert.Equal((3, 1), (grid.CurrentCell.RowIndex, grid.CurrentCell.ColumnIndex));
            // tanpa Close(): lembar sudah berubah, Close() akan memunculkan dialog "tutup tanpa menyimpan?"
        });
    }

    /// <summary>Pita alat gaya Excel: tab berganti isi, alat berlaku ke seluruh pilihan, bisa diurungkan, tanda ikut sel aktif.</summary>
    [Fact]
    public void RibbonTabsAndToolsWorkOnSelection()
    {
        Sta(() =>
        {
            using var form = new SheetEditorForm { ShowInTaskbar = false, StartPosition = FormStartPosition.Manual, Location = new System.Drawing.Point(-4000, -4000) };
            form.Show();
            var grid = Grid(form);
            var m = Matrix(form);
            string Names() => string.Join("|", DepupOfficeDesktop.Tests.UiRobot.All(form.ToolsRow)
                .OfType<DepupOfficeDesktop.Controls.OfficeButton>().Select(b => b.AccessibleName));
            Assert.Contains("Tebal (Ctrl+B)", Names());
            form.RibbonTab = 1;
            Assert.Contains("Tambah baris di akhir lembar", Names());
            Assert.DoesNotContain("Tebal", Names());
            form.RibbonTab = 3;
            Assert.Contains("Urutkan tabel menurut kolom sel aktif, terkecil ke terbesar", Names());
            form.RibbonTab = 4;
            Assert.Contains("Pratinjau halaman A4 seperti hasil cetak", Names());
            form.RibbonTab = 0;

            // pilih B2:C3 lalu Tebal → keempat sel tebal; Urungkan mengembalikan
            grid.CurrentCell = grid.Rows[1].Cells[1];
            grid.ClearSelection();
            for (int r = 1; r <= 2; r++) for (int c = 1; c <= 2; c++) grid.Rows[r].Cells[c].Selected = true;
            form.ToggleBoldSelection();
            Assert.True(m[1][1].IsBold && m[1][2].IsBold && m[2][1].IsBold && m[2][2].IsBold);
            var bold = DepupOfficeDesktop.Tests.UiRobot.All(form.ToolsRow).OfType<DepupOfficeDesktop.Controls.OfficeButton>().First(b => b.AccessibleName == "Tebal (Ctrl+B)");
            Assert.True(bold.Checked);
            form.Undo();
            Assert.False(m[1][1].IsBold || m[2][2].IsBold);

            grid.CurrentCell = grid.Rows[1].Cells[1];
            grid.ClearSelection();
            for (int r = 1; r <= 2; r++) for (int c = 1; c <= 2; c++) grid.Rows[r].Cells[c].Selected = true;
            form.FillSelection(Theme.SHEET_TOTAL);
            Assert.Equal(Theme.SHEET_TOTAL, m[2][2].BgColor);
            form.ClearContentsSelection();
            Assert.Equal("", m[1][1].ValStr);
            Assert.Equal("", m[2][2].ValStr);
            Assert.NotEqual("", m[3][1].ValStr);   // di luar pilihan tidak tersentuh
            form.ClearFormatSelection();
            Assert.Equal(System.Drawing.Color.White, m[2][2].BgColor);
            form.Undo(); form.Undo();
            Assert.NotEqual("", m[1][1].ValStr);
        });
    }

    [Fact]
    public void XlsxKeepsCellStylesLikeAndroid()
    {
        string path = Path.Combine(Path.GetTempPath(), $"style_{Guid.NewGuid():N}.xlsx");
        try
        {
            IReadOnlyList<string>[] rows = [["Judul", "Miring", "Garis"], ["Coret", "Kanan", ""]];
            var styles = new Dictionary<(int, int), SheetStyle>
            {
                [(0, 0)] = new(Bold: true, Align: HAlign.CENTER, Fill: unchecked((int)0xFFE8E6E1)),
                [(0, 1)] = new(Italic: true),
                [(0, 2)] = new(Underline: true, Align: HAlign.LEFT),
                [(1, 0)] = new(Strike: true, Bold: true, Italic: true),
                [(1, 1)] = new(Align: HAlign.RIGHT),
                [(1, 2)] = new(Fill: unchecked((int)0xFFE4EAF3)),   // sel kosong berwarna tetap tersimpan
            };
            XlsxWriter.Write(path, "Gaya", rows, null, 3, styleOf: (r, c) => styles.TryGetValue((r, c), out var st) ? st : null);

            string css;
            using (var zip = ZipFile.OpenRead(path))
            using (var rd = new StreamReader(zip.GetEntry("xl/styles.xml")!.Open())) css = rd.ReadToEnd();
            Assert.Contains("<font><b/><i/><strike/><sz", css);
            Assert.Contains("<font><u/><sz", css);
            Assert.Contains("<fgColor rgb=\"FFE8E6E1\"/>", css);
            Assert.Contains("horizontal=\"right\"", css);

            var sheet = OfficeReader.ReadXlsx(path, preserveFormulas: true)!;
            foreach (var (k, v) in styles) Assert.Equal(v, sheet.Styles[k]);
            Assert.Equal(styles.Count, sheet.Styles.Count);
            Assert.Empty(sheet.BoldRows);   // berkas bergaya: tidak ada tebak "baris pertama = judul"
        }
        finally { File.Delete(path); }
    }

    [Fact]
    public void StyleToolsToggleOnSelectionAlignTogglesBackAndFileReopens()
    {
        string path = Path.Combine(Path.GetTempPath(), $"style2_{Guid.NewGuid():N}.xlsx");
        try
        {
            Sta(() =>
            {
                using var form = new SheetEditorForm { ShowInTaskbar = false, StartPosition = FormStartPosition.Manual, Location = new System.Drawing.Point(-4000, -4000) };
                form.Show();
                var grid = Grid(form);
                var m = Matrix(form);
                grid.CurrentCell = grid.Rows[1].Cells[0];
                grid.ClearSelection();
                grid.Rows[1].Cells[0].Selected = grid.Rows[2].Cells[0].Selected = true;

                Call(form, "ToggleItalicSelection");
                Call(form, "ToggleUnderlineSelection");
                Call(form, "ToggleStrikeSelection");
                Assert.True(m[1][0].IsItalic && m[2][0].IsItalic && m[2][0].IsUnderline && m[1][0].IsStrike);
                var italic = DepupOfficeDesktop.Tests.UiRobot.All(form.ToolsRow).OfType<DepupOfficeDesktop.Controls.OfficeButton>().First(b => b.AccessibleName == "Miring (Ctrl+I)");
                Assert.True(italic.Checked);

                form.SetAlignSelection(HAlign.CENTER);
                Assert.Equal(HAlign.CENTER, m[2][0].Align);
                form.SetAlignSelection(HAlign.CENTER);              // ditekan lagi → otomatis (Android setAlign)
                Assert.Equal(HAlign.AUTO, m[2][0].Align);
                form.SetAlignSelection(HAlign.RIGHT);
                form.Undo();
                Assert.Equal(HAlign.AUTO, m[1][0].Align);
                form.Redo();

                // gabung → sel kiri-atas rata tengah, halaman cetak ikut gaya
                form.ToggleMerge(new CellRange(0, 1, 0, 2), askFirst: false);
                Assert.Equal(HAlign.CENTER, m[0][1].Align);
                var cells = form.CurrentDoc().Grids[0].Rows;
                Assert.True(cells[1][0].Italic && cells[1][0].Strike && cells[2][0].Underline);
                Assert.Equal(HAlign.RIGHT, cells[1][0].Align);

                // tulis seperti Ekspor lalu buka lagi
                var snap = m.Select(r => r.Select(c => c.Style).ToArray()).ToArray();
                XlsxWriter.Write(path, "Uji", m.Select(r => (IReadOnlyList<string>)r.Select(c => c.ValStr).ToList()).ToList(), null, 4,
                    styleOf: (r, c) => r < snap.Length && c < snap[r].Length ? snap[r][c] : null);

                // hapus format = semua gaya kembali bawaan
                grid.CurrentCell = grid.Rows[1].Cells[0];
                grid.ClearSelection();
                grid.Rows[1].Cells[0].Selected = true;
                form.ClearFormatSelection();
                Assert.Equal(SheetStyle.Default, m[1][0].Style);
            });
            Sta(() =>
            {
                using var again = new SheetEditorForm(path);
                var m = Matrix(again);
                Assert.True(m[1][0].IsItalic && m[1][0].IsStrike && m[2][0].IsUnderline);
                Assert.Equal(HAlign.RIGHT, m[1][0].Align);
                Assert.True(m[0][0].IsBold);                      // judul templat tetap tebal + abu-abu
                Assert.Equal(Theme.SHEET_HEAD.ToArgb(), m[0][0].BgColor.ToArgb());
                Assert.False(m[1][1].IsBold);                     // tidak ada tebakan "baris tebal"
            });
        }
        finally { File.Delete(path); }
    }

    [Fact]
    public void LayoutSkipsHiddenColumnsAndWrapsMergedTextAcrossSpan()
    {
        var rows = new List<IReadOnlyList<SheetLayout.Cell>>
        {
            new[] { new SheetLayout.Cell("Judul yang cukup panjang untuk dua kolom"), new SheetLayout.Cell(""), new SheetLayout.Cell("") },
            new[] { new SheetLayout.Cell("a"), new SheetLayout.Cell("b"), new SheetLayout.Cell("c") },
        };
        var grid = new SheetLayout.Grid("G", rows, [120f, 120f, 0f], [new CellRange(0, 0, 0, 1)]);
        using var doc = new SheetLayout.Doc("G", [grid]);
        Assert.Equal([0, 1], doc.Plan.Pages[0].Cols);     // kolom C tersembunyi tidak dicetak
        Assert.Single(doc.Plan.Lines[0][0][0]);           // 240 pt cukup untuk satu baris
        Assert.Empty(doc.Plan.Lines[0][0][1]);            // sel tertutup kosong
        using var bmp = doc.Render(0, 600);               // gambar tanpa galat
        Assert.True(bmp.Width > 0);
    }
}
