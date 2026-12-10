using System.Drawing;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using DepupOfficeDesktop.Core;
using DepupOfficeDesktop.Forms;
using Xunit;

namespace DepupOfficeDesktop.Tests;

/// <summary>
/// Setiap dialog bisa ditutup dengan Esc (seperti tombol Batal) tanpa mengubah apa pun. Esc dikirim ke kontrol yang
/// sedang fokus di dialog itu (pesan jendela aplikasi sendiri, bukan ketikan ke layar).
/// </summary>
[Collection(StorageCollection.Name)]
public sealed class DialogEscapeTests : IDisposable
{
    private readonly TestStorage _t = new();
    public void Dispose() => _t.Dispose();
    private const BindingFlags Any = BindingFlags.Instance | BindingFlags.NonPublic | BindingFlags.Public;

    [DllImport("user32.dll")] private static extern bool PostMessage(IntPtr hWnd, int msg, IntPtr wParam, IntPtr lParam);
    private const int WM_KEYDOWN = 0x0100, WM_KEYUP = 0x0101, VK_ESCAPE = 0x1B;

    private static void Sta(Action body)
    {
        Exception? err = null;
        var th = new Thread(() => { try { body(); } catch (Exception ex) { err = ex; } });
        th.SetApartmentState(ApartmentState.STA);
        th.Start(); th.Join();
        if (err is TargetInvocationException { InnerException: { } inner }) err = inner;
        if (err != null) throw err;
    }

    private static void Pump(int ms)
    {
        var until = DateTime.UtcNow.AddMilliseconds(ms);
        do { Application.DoEvents(); Thread.Sleep(5); } while (DateTime.UtcNow < until);
    }

    private static object? Call(object o, string name, params object?[] args) =>
        o.GetType().GetMethods(Any).First(m => m.Name == name && m.GetParameters().Length == args.Length).Invoke(o, args);

    /// <summary>
    /// Buka dialog modal lewat <paramref name="open"/>, tekan Esc di kontrol yang fokus, dan pastikan dialog itu
    /// tertutup oleh Esc (bukan oleh pengaman waktu yang mencegah uji menggantung).
    /// </summary>
    private static void EscCloses(Form owner, string name, Action open)
    {
        Form? dialog = null;
        bool forced = false;
        int ticks = 0;
        using var timer = new System.Windows.Forms.Timer { Interval = 100 };
        timer.Tick += (s, e) =>
        {
            ticks++;
            var top = Application.OpenForms.Cast<Form>().LastOrDefault(f => f != owner && f.Modal && f.Visible);
            if (top == null) return;
            if (dialog == null && ticks >= 4)
            {
                dialog = top;
                Control target = dialog;
                while (target is ContainerControl { ActiveControl: { } inner }) target = inner;
                PostMessage(target.Handle, WM_KEYDOWN, (IntPtr)VK_ESCAPE, (IntPtr)0x00010001);
                PostMessage(target.Handle, WM_KEYUP, (IntPtr)VK_ESCAPE, unchecked((IntPtr)0xC0010001));
            }
            else if (ticks > 50)
            {
                forced = true;
                foreach (var f in Application.OpenForms.Cast<Form>().Where(f => f != owner && f.Modal).Reverse().ToList()) f.Close();
            }
        };
        timer.Start();
        open();
        timer.Stop();
        Assert.True(dialog != null, $"{name}: dialog tidak muncul");
        Assert.False(forced, $"{name}: Esc tidak menutup dialog \"{dialog!.Text}\"");
    }

    private static T Shown<T>(T f) where T : Form
    {
        f.ShowInTaskbar = false;
        f.StartPosition = FormStartPosition.Manual;
        f.Location = new Point(-4000, -4000);
        f.Size = new Size(1180, 820);
        f.Show();
        Pump(200);
        return f;
    }

    [Fact]
    public void EscClosesTheDialogsOfTheMainWindowWithoutChangingAnything() => Sta(() =>
    {
        Theme.Init();
        string pdf = _t.TextPdf("laporan.pdf", 3);
        using var main = Shown(new MainForm());
        EscCloses(main, "Ubah nama", () => Assert.False((bool)Call(main, "ShowRenameDialog", pdf)!));
        EscCloses(main, "Pisah PDF", () => Call(main, "SplitPdfFlowForFile", pdf));
        EscCloses(main, "Kode QR", () => Call(main, "ShowQrManagerDialog"));
        EscCloses(main, "Teks jadi PDF", () => Call(main, "QuickTextToPdfDialog"));
        EscCloses(main, "Tanda tangan", () => Call(main, "SignPdfForFile", pdf));
        EscCloses(main, "Folder", () => Call(main, "ShowFolderExplorerDialog", "SEMUA"));
        Assert.True(File.Exists(pdf));
        Assert.Empty(_t.OutFiles("*.pdf"));   // tidak ada hasil olahan: Esc = batal
        main.Close();
    });

    [Fact]
    public void EscInTextToPdfAsksBeforeThrowingAwayTypedText() => Sta(() =>
    {
        Theme.Init();
        using var main = Shown(new MainForm());
        int phase = 0, ticks = 0, asked = 0;
        bool stillOpenAfterNo = false;
        using var timer = new System.Windows.Forms.Timer { Interval = 100 };
        void Esc(Control c)
        {
            PostMessage(c.Handle, WM_KEYDOWN, (IntPtr)VK_ESCAPE, (IntPtr)0x00010001);
            PostMessage(c.Handle, WM_KEYUP, (IntPtr)VK_ESCAPE, unchecked((IntPtr)0xC0010001));
        }
        timer.Tick += (s, e) =>
        {
            ticks++;
            var open = Application.OpenForms.Cast<Form>().Where(f => f != main && f.Modal && f.Visible).ToList();
            var ask = open.OfType<MessageDlg>().FirstOrDefault();
            var dlg = open.FirstOrDefault(f => f is not MessageDlg);
            var body = dlg == null ? null : UiRobot.All(dlg).OfType<TextBox>().FirstOrDefault(t => t.Multiline);
            if (ticks > 80) { foreach (var f in open.AsEnumerable().Reverse()) f.Close(); return; }
            switch (phase)
            {
                case 0 when body != null && ticks >= 4:
                    body.Text = "Catatan rapat: anggaran disetujui.";
                    body.Focus();
                    Esc(body);
                    phase = 1;
                    break;
                case 1 when ask != null:   // jawab "Tidak": dialog tetap terbuka, teks tetap ada
                    asked++;
                    UiRobot.All(ask).OfType<Button>().First(b => b.Text == "Tidak").PerformClick();
                    phase = 2;
                    break;
                case 2 when ask == null && body != null:
                    stillOpenAfterNo = body.Text.StartsWith("Catatan rapat", StringComparison.Ordinal);
                    Esc(body);
                    phase = 3;
                    break;
                case 3 when ask != null:   // jawab "Ya": dialog tertutup tanpa membuat PDF
                    asked++;
                    UiRobot.All(ask).OfType<Button>().First(b => b.Text == "Ya").PerformClick();
                    phase = 4;
                    break;
            }
        };
        timer.Start();
        Call(main, "QuickTextToPdfDialog");
        timer.Stop();
        Assert.Equal(4, phase);
        Assert.Equal(2, asked);
        Assert.True(stillOpenAfterNo, "\"Tidak\" membiarkan dialog dan teksnya");
        Assert.Empty(_t.OutFiles("*.pdf"));
        main.Close();
    });

    [Fact]
    public void EscClosesEditorAndReaderDialogs() => Sta(() =>
    {
        Theme.Init();
        string pdf = _t.TextPdf("surat.pdf", 2);
        string docx = _t.Docx("surat.docx", "Isi surat.");
        string xlsx = _t.Xlsx("rekap.xlsx", new IReadOnlyList<string>[] { new[] { "Nama", "Nilai" }, new[] { "Ani", "90" } });

        using (var w = Shown(new DocEditorForm(docx)))
        {
            var page = w.Doc.Page;
            EscCloses(w, "Kunci dokumen", () => Call(w, "LockDocument"));
            EscCloses(w, "Sisipkan tabel", () => Call(w, "InsertTable"));
            EscCloses(w, "Pengaturan halaman", () => Call(w, "PageSetupDialog"));
            Assert.Equal(page, w.Doc.Page);
            Assert.False((bool)typeof(DocEditorForm).GetField("_dirty", Any)!.GetValue(w)!, "Esc tidak mengubah dokumen");
            w.Close();
        }
        using (var s = Shown(new SheetEditorForm(xlsx)))
        {
            EscCloses(s, "Pengaturan Excel", () => Call(s, "ShowExcelSettingsDialog"));
            typeof(SheetEditorForm).GetField("_dirty", Any)!.SetValue(s, false);
            s.Close();
        }
        using (var p = Shown(new PdfEditorForm(pdf)))
        {
            var args = new object?[] { "Simpan perubahan ke PDF baru.", null, null };
            EscCloses(p, "Opsi simpan PDF", () => Assert.False((bool)p.GetType().GetMethod("AskExportOptions", Any)!.Invoke(p, args)!));
            EscCloses(p, "Tanda tangan (editor PDF)", () => Call(p, "InsertSignature"));
            p.Close();
        }
        using (var v = Shown(new ViewerForm(pdf)))
        {
            EscCloses(v, "Tanda tangan (Pembaca)", () => Call(v, "ShowSignDialog"));
            EscCloses(v, "Ubah nama (Pembaca)", () => Assert.Null(Call(v, "PromptInput", "Ubah nama berkas", "surat.pdf", "Nama baru", "surat")));
            v.Close();
        }
    });
}
