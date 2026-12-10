using System.Drawing;
using System.Reflection;
using System.Windows.Forms;
using DepupOfficeDesktop.Controls;
using DepupOfficeDesktop.Core;
using DepupOfficeDesktop.Forms;
using Xunit;

namespace DepupOfficeDesktop.Tests;

/// <summary>Pita gaya Microsoft Office di editor Word, Excel, dan Presentasi + perilaku Excel baru (grid penuh, papan klip, fungsi).</summary>
public sealed class OfficeRibbonTests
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
    private static T Get<T>(object o, string field) => (T)o.GetType().GetField(field, Any)!.GetValue(o)!;
    private static List<List<SheetCell>> Matrix(SheetEditorForm f) => Get<List<List<SheetCell>>>(f, "_matrix");
    private static DataGridView Grid(SheetEditorForm f) => Get<DataGridView>(f, "_grid");

    private static T Hidden<T>(T f) where T : Form
    {
        f.ShowInTaskbar = false; f.StartPosition = FormStartPosition.Manual; f.Location = new Point(-4000, -4000); f.Size = new Size(1300, 860);
        return f;
    }

    /// <summary>Setiap tab pita bisa dibuka, berisi kelompok berketerangan, dan tombolnya tidak saling tumpang tindih.</summary>
    private static void AssertAllTabsBuild(Form form)
    {
        var ribbon = UiRobot.All(form).OfType<OfficeRibbon>().Single();
        for (int i = 0; i < ribbon.Tabs.Count; i++)
        {
            ribbon.SelectedIndex = i;
            Application.DoEvents();
            var groups = ribbon.Body.Controls.OfType<OfficeRibbonGroup>().ToList();
            Assert.NotEmpty(groups);
            Assert.All(groups, g => Assert.False(string.IsNullOrWhiteSpace(g.Text)));
            foreach (var g in groups)
            {
                var items = g.Controls.Cast<Control>().ToList();
                Assert.All(items, c => Assert.True(c.Width > 0 && c.Height > 0, $"{ribbon.Tabs[i]}/{g.Text}: {c.AccessibleName} tanpa ukuran"));
                for (int a = 0; a < items.Count; a++)
                    for (int b = a + 1; b < items.Count; b++)
                        Assert.False(items[a].Bounds.IntersectsWith(items[b].Bounds), $"{ribbon.Tabs[i]}/{g.Text}: {items[a].AccessibleName} menumpuk {items[b].AccessibleName}");
            }
            // kelompok berjajar tanpa tumpang tindih
            for (int k = 1; k < groups.Count; k++) Assert.True(groups[k].Left >= groups[k - 1].Right);
        }
        ribbon.SelectedIndex = 0;
    }

    [Fact]
    public void WordRibbonHasOfficeTabsAndFormatsSelection()
    {
        Sta(() =>
        {
            using var form = Hidden(new DocEditorForm());
            form.Show();
            Application.DoEvents();
            var ribbon = UiRobot.All(form).OfType<OfficeRibbon>().Single();
            Assert.Equal(new[] { "Beranda", "Sisipkan", "Tata letak", "Tinjau", "Tampilan" }, ribbon.Tabs);
            AssertAllTabsBuild(form);
            var box = UiRobot.All(form).OfType<RichTextBox>().First();
            box.Focus();
            box.Text = "Halo dunia";
            box.SelectAll();
            var bold = ribbon.Body.Controls.OfType<OfficeRibbonGroup>().SelectMany(g => g.Buttons).First(b => b.AccessibleName == "Tebal (Ctrl+B)");
            bold.PerformClick();
            Application.DoEvents();
            Assert.True(bold.Checked);   // tombol tertekan mengikuti teks terpilih
            // zoom lewat bilah status
            var status = UiRobot.All(form).OfType<OfficeStatusBar>().Single();
            status.SetZoom(150, notify: true);
            Assert.Equal(150, status.Zoom);
            // tanpa Close(): dokumen sudah berubah, Close() akan menanyakan simpan
        });
    }

    [Fact]
    public void SlideRibbonHasPowerPointTabs()
    {
        Sta(() =>
        {
            using var form = Hidden(new SlideEditorForm());
            form.Show();
            Application.DoEvents();
            var ribbon = UiRobot.All(form).OfType<OfficeRibbon>().Single();
            Assert.Equal(new[] { "Beranda", "Sisipkan", "Desain", "Peragaan slide" }, ribbon.Tabs);
            AssertAllTabsBuild(form);
            // tab Desain: tema aktif tertekan
            ribbon.SelectedIndex = 2;
            Application.DoEvents();
            Assert.Single(ribbon.Body.Controls.OfType<OfficeRibbonGroup>().SelectMany(g => g.Buttons), b => b.Checked);
            form.Close();
        });
    }

    [Fact]
    public void SheetRibbonHasExcelTabs()
    {
        Sta(() =>
        {
            using var form = Hidden(new SheetEditorForm());
            form.Show();
            Application.DoEvents();
            var ribbon = UiRobot.All(form).OfType<OfficeRibbon>().Single();
            Assert.Equal(new[] { "Beranda", "Sisipkan", "Rumus", "Data", "Tampilan" }, ribbon.Tabs);
            AssertAllTabsBuild(form);
        });
    }

    [Fact]
    public void SheetGridFillsWindowAndTypingBeyondDataExtendsSheet()
    {
        Sta(() =>
        {
            using var form = Hidden(new SheetEditorForm());
            form.Show();
            Application.DoEvents();
            var grid = Grid(form);
            var m = Matrix(form);
            int cols = Get<int>(form, "_numCols"), rows = m.Count;
            Assert.True(grid.ColumnCount > cols, "kolom kosong tambahan seperti Excel");
            Assert.True(grid.RowCount > rows, "baris kosong tambahan seperti Excel");

            // pindah ke sel kosong saja tidak memperluas lembar
            grid.CurrentCell = grid.Rows[rows + 3].Cells[cols + 2];
            Application.DoEvents();
            Assert.Equal(rows, m.Count);
            Assert.Equal(cols, Get<int>(form, "_numCols"));

            // mengetik di bilah rumus memperluas lembar
            var fx = Get<TextBox>(form, "_formulaEt");
            fx.Text = "Catatan";
            Assert.Equal(rows + 4, m.Count);
            Assert.Equal(cols + 3, Get<int>(form, "_numCols"));
            Assert.Equal("Catatan", m[rows + 3][cols + 2].ValStr);
            form.Undo();
            Assert.Equal(rows, m.Count);
        });
    }

    [Fact]
    public void ShiftFormulaMovesRelativeReferencesOnly()
    {
        Assert.Equal("=SUM(B3:B6)", SheetEditorForm.ShiftFormula("=SUM(A2:A5)", 1, 1));
        Assert.Equal("=$A$1+B$2+$A3", SheetEditorForm.ShiftFormula("=$A$1+A$2+$A2", 1, 1));
        Assert.Equal("=IF(C2>1;\"A1\";LOG10(C2))", SheetEditorForm.ShiftFormula("=IF(B1>1;\"A1\";LOG10(B1))", 1, 1));
        Assert.Equal("=#REF!", SheetEditorForm.ShiftFormula("=A1", -1, 0));
        Assert.Equal("teks A1", SheetEditorForm.ShiftFormula("teks A1", 3, 3));
    }

    [Fact]
    public void CopyPasteRangeKeepsStyleAndShiftsFormulas()
    {
        Sta(() =>
        {
            string? before = null;
            try { if (Clipboard.ContainsText()) before = Clipboard.GetText(); } catch { }
            try
            {
                using var form = Hidden(new SheetEditorForm());
                form.Show();
                Application.DoEvents();
                var grid = Grid(form);
                var m = Matrix(form);
                // salin D1:D2 (judul tebal + rumus/angka), tempel ke F3
                m[1][3].ValStr = "=B2*C2";
                grid.CurrentCell = grid.Rows[0].Cells[3];
                grid.ClearSelection();
                grid.Rows[0].Cells[3].Selected = true;
                grid.Rows[1].Cells[3].Selected = true;
                form.CopySelection();
                grid.CurrentCell = grid.Rows[2].Cells[5];
                grid.ClearSelection();
                grid.Rows[2].Cells[5].Selected = true;
                form.PasteAtActive();
                Assert.Equal(m[0][3].ValStr, m[2][5].ValStr);
                Assert.Equal(m[0][3].IsBold, m[2][5].IsBold);
                Assert.Equal("=D4*E4", m[3][5].ValStr);   // digeser 2 baris, 2 kolom

                // Sisipkan fungsi pada rentang → hasil di bawahnya
                grid.ClearSelection();
                grid.CurrentCell = grid.Rows[1].Cells[1];
                for (int r = 1; r <= 4; r++) grid.Rows[r].Cells[1].Selected = true;
                form.InsertFunction("AVERAGE");
                Assert.Equal("=AVERAGE(B2:B5)", m[5][1].ValStr);
            }
            finally
            {
                try { if (before != null) Clipboard.SetText(before); } catch { }
            }
        });
    }
}
