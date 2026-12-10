using System.Drawing;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using DepupOfficeDesktop.Controls;
using DepupOfficeDesktop.Core;
using DepupOfficeDesktop.Forms;
using Xunit;

namespace DepupOfficeDesktop.Tests;

/// <summary>Cari di Pembaca (Ctrl+F): PDF berpindah antarhalaman yang memuat kata, teks biasa memilih temuannya.</summary>
[Collection(StorageCollection.Name)]
public sealed class ViewerFindTests : IDisposable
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

    private static void WaitUntil(Func<bool> done, string what, int ms = 15000)
    {
        var until = DateTime.UtcNow.AddMilliseconds(ms);
        while (!done())
        {
            if (DateTime.UtcNow > until) throw new TimeoutException("Menunggu terlalu lama: " + what);
            Application.DoEvents();
            Thread.Sleep(10);
        }
    }

    private static T? Field<T>(ViewerForm v, string name) => (T?)typeof(ViewerForm).GetField(name, Any)!.GetValue(v);

    private static ViewerForm Open(string path)
    {
        Theme.Init();
        Theme.SetMode(Theme.MODE_LIGHT);
        var v = new ViewerForm(path) { ShowInTaskbar = false, StartPosition = FormStartPosition.Manual, Location = new Point(-4000, -4000), Size = new Size(1100, 800) };
        v.Show();
        return v;
    }

    /// <summary>Ketik di kotak cari seperti pengguna: pencarian berjalan sendiri sesaat setelah berhenti mengetik.</summary>
    private static void Type(ViewerForm v, string text, string expected)
    {
        Field<TextBox>(v, "_findBox")!.Text = text;
        WaitUntil(() => v.FindStatusText == expected, $"status \"{expected}\" (sekarang \"{v.FindStatusText}\")");
    }

    private static void Step(ViewerForm v, int step, string expected)
    {
        v.FindStep(step);
        WaitUntil(() => v.FindStatusText == expected, $"status \"{expected}\" (sekarang \"{v.FindStatusText}\")");
    }

    [DllImport("user32.dll")] private static extern bool PostMessage(IntPtr hWnd, int msg, IntPtr wParam, IntPtr lParam);

    [Fact]
    public void PdfFindJumpsToPagesWithTheWordAndEscClosesOnlyTheBar() => Sta(() =>
    {
        string pdf = _t.TextPdf("kontrak.pdf", 5);
        using var v = Open(pdf);
        WaitUntil(() => Field<PagedReaderCanvas>(v, "_pagedCanvas") != null, "PDF selesai dibuka");
        int Page() => Field<int>(v, "_curPage");

        v.ShowFindBar();
        Assert.True(v.FindBarVisible);
        Type(v, "halaman 4", "Halaman 4 · 1 dari 1 halaman");
        Assert.Equal(3, Page());

        // kata di setiap halaman: mulai dari halaman yang sedang dibaca, lalu berputar
        Type(v, "kontrak nomor", "Halaman 4 · 4 dari 5 halaman");
        Step(v, +1, "Halaman 5 · 5 dari 5 halaman");
        Step(v, +1, "Halaman 1 · 1 dari 5 halaman");
        Assert.Equal(0, Page());
        Step(v, -1, "Halaman 5 · 5 dari 5 halaman");
        Assert.Equal(4, Page());
        Type(v, "", "");
        Type(v, "RP 1.500.000", "Halaman 5 · 5 dari 5 halaman");   // huruf besar/kecil tidak dibedakan
        Type(v, "tidak ada di dokumen", "Tidak ditemukan");

        PostMessage(Field<TextBox>(v, "_findBox")!.Handle, 0x0100, (IntPtr)0x1B, (IntPtr)0x00010001);   // Esc
        WaitUntil(() => !v.FindBarVisible, "bilah cari tertutup");
        Assert.False(v.IsDisposed);
        Assert.True(v.Visible, "Esc pertama hanya menutup bilah cari, Pembaca tetap terbuka");
        v.Close();
    });

    [Fact]
    public void TextFindSelectsEachMatchForwardAndBackward() => Sta(() =>
    {
        string txt = _t.F("catatan.txt");
        File.WriteAllText(txt, "apel jeruk\nApel mangga\npisang apel");
        using var v = Open(txt);
        RichTextBox? rtb = null;
        WaitUntil(() => (rtb = Rtb(v)) != null, "teks tampil");

        v.ShowFindBar();
        Type(v, "apel", "1 dari 3");
        Assert.Equal((0, 4), (rtb!.SelectionStart, rtb.SelectionLength));
        Step(v, +1, "2 dari 3");
        Assert.Equal(11, rtb.SelectionStart);
        Step(v, -1, "1 dari 3");
        Step(v, -1, "3 dari 3");   // berputar ke temuan terakhir
        Assert.Equal(rtb.Text.LastIndexOf("apel", StringComparison.Ordinal), rtb.SelectionStart);
        v.HideFindBar();
        Assert.False(v.FindBarVisible);
        v.Close();
    });

    private static RichTextBox? Rtb(Control root)
    {
        foreach (Control c in root.Controls)
            if (c is RichTextBox r) return r;
            else if (Rtb(c) is { } deep) return deep;
        return null;
    }
}
