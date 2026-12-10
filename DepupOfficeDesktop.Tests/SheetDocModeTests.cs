using System.Drawing;
using System.Reflection;
using System.Windows.Forms;
using DepupOfficeDesktop.Core;
using DepupOfficeDesktop.Forms;
using Xunit;

namespace DepupOfficeDesktop.Tests;

/// <summary>Mode Dokumen editor Sheet (Android SheetDocView): pratinjau halaman A4 = hasil cetak.</summary>
public sealed class SheetDocModeTests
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
    private static T Field<T>(SheetEditorForm f, string name) => (T)typeof(SheetEditorForm).GetField(name, Any)!.GetValue(f)!;

    [Fact]
    public void ToggleShowsPagesHidesEditingBarsAndComesBack()
    {
        Sta(() =>
        {
            using var form = new SheetEditorForm { ShowInTaskbar = false, StartPosition = FormStartPosition.Manual, Location = new Point(-4000, -4000) };
            form.Show();
            var formulaBar = Field<Control>(form, "_formulaBarV");
            var toolBar = Field<Control>(form, "_toolBarV");
            var gridPane = Field<Control>(form, "_gridPane");
            var seg = Field<DepupOfficeDesktop.Controls.Segmented>(form, "_modeSeg");
            Assert.False(form.DocMode);
            Assert.True(gridPane.Visible);

            seg.SelectedIndex = 1;          // klik "Dokumen"
            Assert.True(form.DocMode);
            Assert.True(form.DocView.Visible);
            Assert.False(gridPane.Visible);
            Assert.False(formulaBar.Visible);
            Assert.False(toolBar.Visible);
            Assert.NotNull(form.DocView.Doc);
            Assert.True(form.DocView.Doc!.Count >= 1);
            Assert.False(form.CanUndo && Field<Control>(form, "_undoBtn").Enabled);   // urungkan nonaktif saat pratinjau

            // render halaman tidak melempar galat dan menghasilkan piksel
            using (var bmp = new Bitmap(form.DocView.Width, form.DocView.Height))
                form.DocView.DrawToBitmap(bmp, new Rectangle(0, 0, bmp.Width, bmp.Height));

            form.SetDocMode(false);         // Esc / Kembali
            Assert.False(form.DocMode);
            Assert.True(gridPane.Visible && formulaBar.Visible && toolBar.Visible);
            Assert.False(form.DocView.Visible);
            Assert.Equal(0, seg.SelectedIndex);
            form.Close();
        });
    }

    [Fact]
    public void PagesMatchDisplayedValuesAndAreCachedUntilContentChanges()
    {
        Sta(() =>
        {
            using var form = new SheetEditorForm();
            var matrix = Field<List<List<SheetCell>>>(form, "_matrix");
            string Show(int r, int c) => (string)typeof(SheetEditorForm).GetMethod("DisplayValue", Any)!.Invoke(form, new object[] { r, c })!;
            matrix[1][1].ValStr = "1234.5";
            matrix[1][2].ValStr = "=B2*2";
            matrix[1][0].IsBold = true;

            var doc = form.CurrentDoc();
            var cells = doc.Grids[0].Rows;
            Assert.Equal(Show(1, 1), cells[1][1].Text);
            Assert.Equal("Rp2.469", cells[1][2].Text);     // hasil rumus dalam format rupiah kolom Harga, sama dengan grid
            Assert.Equal(Show(1, 2), cells[1][2].Text);
            Assert.True(cells[1][1].Num);                   // angka rata kanan
            Assert.False(cells[1][0].Num);
            Assert.True(cells[1][0].Bold);

            // tanpa perubahan: halaman yang sama dipakai lagi
            Assert.Same(doc, form.CurrentDoc());
            // isi berubah: halaman disusun ulang
            matrix[2][0].ValStr = "baru";
            var doc2 = form.CurrentDoc();
            Assert.NotSame(doc, doc2);
            Assert.Equal("baru", doc2.Grids[0].Rows[2][0].Text);
        });
    }

    [Fact]
    public void PrintFillAlwaysLight()
    {
        Assert.Equal(default, SheetLayout.PrintFill(Color.White));
        Assert.Equal(default, SheetLayout.PrintFill(Color.Transparent));
        Assert.Equal(Color.FromArgb(0xE6, 0xED, 0xFF), SheetLayout.PrintFill(Color.FromArgb(0x1E, 0x2A, 0x55)));   // biru gelap (tema gelap)
        Assert.Equal(Color.FromArgb(0xED, 0xED, 0xED), SheetLayout.PrintFill(Color.FromArgb(0x30, 0x30, 0x30)));
    }

    [Fact]
    public void PageRendersWithAndWithoutGridlines()
    {
        var grid = SheetLayout.FromRows("Uji", new List<IReadOnlyList<string>> { new[] { "Nama", "Nilai" }, new[] { "A", "10" } });
        using var doc = new SheetLayout.Doc("Uji", new[] { grid });
        using (var a = doc.Render(0, 400)) Assert.True(a.Width > 0);
        doc.Gridlines = false;
        using (var b = doc.Render(0, 400)) Assert.True(b.Height > b.Width);   // A4 tegak
    }
}
