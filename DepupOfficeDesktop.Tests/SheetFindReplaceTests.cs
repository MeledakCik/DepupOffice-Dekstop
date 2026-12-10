using System.Drawing;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using DepupOfficeDesktop.Core;
using DepupOfficeDesktop.Forms;
using Xunit;

namespace DepupOfficeDesktop.Tests;

/// <summary>Cari &amp; ganti di editor Spreadsheet (Ctrl+F / Ctrl+H): urutan seperti Excel, rumus aman, satu langkah urungkan.</summary>
[Collection(StorageCollection.Name)]
public sealed class SheetFindReplaceTests : IDisposable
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

    private static void Pump(int ms = 120)
    {
        var until = DateTime.UtcNow.AddMilliseconds(ms);
        do { Application.DoEvents(); Thread.Sleep(5); } while (DateTime.UtcNow < until);
    }

    private static T Field<T>(SheetEditorForm f, string name) => (T)typeof(SheetEditorForm).GetField(name, Any)!.GetValue(f)!;
    private static List<List<SheetCell>> Matrix(SheetEditorForm f) => Field<List<List<SheetCell>>>(f, "_matrix");
    private static (int, int) Active(SheetEditorForm f) => (Field<int>(f, "_activeRow"), Field<int>(f, "_activeCol"));

    private static SheetEditorForm OpenShown(string path)
    {
        Theme.Init();
        var form = new SheetEditorForm(path, null) { ShowInTaskbar = false, StartPosition = FormStartPosition.Manual, Location = new Point(-4000, -4000) };
        form.Show();
        return form;
    }

    private static void Select(SheetEditorForm f, int r, int c)
    {
        var g = Field<DataGridView>(f, "_grid");
        g.ClearSelection();
        g.CurrentCell = g.Rows[r].Cells[c];
    }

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

    [DllImport("user32.dll")] private static extern bool PostMessage(IntPtr hWnd, int msg, IntPtr wParam, IntPtr lParam);

    [Fact]
    public void FindGoesRowByRowWrapsAroundAndSkipsHiddenRows() => Sta(() =>
    {
        string path = Book("cari.xlsx",
            new[] { "Nama", "Kota", "Nilai" },
            new[] { "Budi", "Jakarta", "70" },
            new[] { "Ani", "Bandung", "90" },
            new[] { "Citra", "jakarta", "85" });
        using var form = OpenShown(path);
        Matrix(form)[3][2].ValStr = "=C2+C3";   // tampak 160
        var ic = StringComparison.OrdinalIgnoreCase;

        Select(form, 0, 0);
        Assert.True(form.FindCell("jakarta", ic));
        Assert.Equal((1, 1), Active(form));
        Assert.True(form.FindCell("jakarta", ic));
        Assert.Equal((3, 1), Active(form));
        Assert.True(form.FindCell("jakarta", ic));   // kembali ke awal lembar
        Assert.Equal((1, 1), Active(form));

        Assert.True(form.FindCell("jakarta", StringComparison.Ordinal));   // huruf kecil persis: hanya Citra
        Assert.Equal((3, 1), Active(form));
        Assert.True(form.FindCell("160", ic));                             // hasil rumus yang tampak
        Assert.Equal((3, 2), Active(form));
        Assert.True(form.FindCell("C2+C3", ic));                           // isi rumusnya juga
        Assert.False(form.FindCell("Surabaya", ic));

        Field<Dictionary<int, float>>(form, "_rowH")[1] = 0f;             // baris Budi disembunyikan
        Select(form, 0, 0);
        Assert.True(form.FindCell("jakarta", ic));
        Assert.Equal((3, 1), Active(form));
        CloseClean(form);
    });

    [Fact]
    public void ReplaceAllChangesPlainCellsLeavesFormulasAndIsOneUndoStep() => Sta(() =>
    {
        string path = Book("ganti.xlsx",
            new[] { "Kota", "Catatan" },
            new[] { "Jakarta", "Kantor Jakarta Pusat" },
            new[] { "Bandung", "Gudang" },
            new[] { "JAKARTA", "" });
        using var form = OpenShown(path);
        Matrix(form)[2][1].ValStr = "=A2&\" Jakarta\"";
        var ic = StringComparison.OrdinalIgnoreCase;

        Assert.Equal("3 sel diganti · 1 sel berumus dilewati", form.ReplaceAllCells("jakarta", "Depok", ic));
        var m = Matrix(form);
        Assert.Equal("Depok", m[1][0].ValStr);
        Assert.Equal("Kantor Depok Pusat", m[1][1].ValStr);
        Assert.Equal("Depok", m[3][0].ValStr);
        Assert.Equal("=A2&\" Jakarta\"", m[2][1].ValStr);   // rumus tidak disentuh
        Assert.True(Field<bool>(form, "_dirty"));

        form.Undo();   // satu langkah mengembalikan semuanya
        m = Matrix(form);
        Assert.Equal("Jakarta", m[1][0].ValStr);
        Assert.Equal("Kantor Jakarta Pusat", m[1][1].ValStr);
        Assert.Equal("JAKARTA", m[3][0].ValStr);
        Assert.Equal("Tidak ada yang diganti", form.ReplaceAllCells("Surabaya", "Depok", ic));
        CloseClean(form);
    });

    [Fact]
    public void CtrlHOpensTheSharedFindWindowWhichReplacesOneByOneAndClosesWithEsc() => Sta(() =>
    {
        string path = Book("jendela.xlsx",
            new[] { "Nama", "Status" },
            new[] { "Ani", "belum" },
            new[] { "Budi", "belum" });
        using var form = OpenShown(path);
        Select(form, 0, 0);
        form.ShowFindReplace(replace: true);
        Pump();
        var win = Application.OpenForms.OfType<FindReplaceWindow>().Single();
        Assert.Same(form, win.Owner);
        Assert.Equal("Cari & ganti", win.Text);

        win.Query.Text = "belum";
        win.Replacement.Text = "lunas";
        win.ReplaceOne.PerformClick();   // belum di temuan: pilih dulu
        Assert.Equal((1, 1), Active(form));
        Assert.Equal("belum", Matrix(form)[1][1].ValStr);
        win.ReplaceOne.PerformClick();   // ganti, lalu ke temuan berikutnya
        Assert.Equal("lunas", Matrix(form)[1][1].ValStr);
        Assert.Equal((2, 1), Active(form));
        win.ReplaceOne.PerformClick();
        Assert.Equal("lunas", Matrix(form)[2][1].ValStr);
        Assert.Equal("Tidak ada lagi", win.Info.Text);

        win.Query.Text = "";
        win.Next.PerformClick();
        Assert.Equal("Ketik kata yang dicari", win.Info.Text);

        form.ShowFindReplace(replace: false);   // jendela yang sama dipakai lagi, bukan jendela kedua
        Assert.Single(Application.OpenForms.OfType<FindReplaceWindow>());

        PostMessage(win.Query.Handle, 0x0100, (IntPtr)0x1B, (IntPtr)0x00010001);   // WM_KEYDOWN Esc
        Pump();
        Assert.True(win.IsDisposed, "Esc menutup jendela Cari & ganti");
        Assert.False(form.IsDisposed);
        CloseClean(form);
    });
}
