using System;
using System.IO;
using System.Windows.Forms;
using DepupOfficeDesktop.Core;
using DepupOfficeDesktop.Forms;

namespace DepupOfficeDesktop
{
    internal static class Program
    {
        [STAThread]
        static void Main(string[] args)
        {
            // satu jendela per sesi Windows: berkas yang dibuka dari Explorer dikirim ke jendela yang sudah berjalan
            using var single = SingleInstance.Acquire();
            if (!single.IsFirst)
            {
                string forward = "";
                try { if (args.Length > 0) forward = Path.GetFullPath(args[0]); }
                catch (Exception ex) when (ex is ArgumentException or NotSupportedException or PathTooLongException) { }
                if (single.Forward(forward)) return;
                // jendela pertama tidak menjawab: lanjut sebagai jendela baru
            }

            ApplicationConfiguration.Initialize();
            Theme.InstallAutoTheme();          // semua jendela & dialog ikut tema Depup

            // Galat tak terduga di satu fitur tidak boleh menutup seluruh aplikasi: tampilkan pesan, lanjutkan.
            Application.SetUnhandledExceptionMode(UnhandledExceptionMode.CatchException);
            Application.ThreadException += (s, e) =>
            {
                AppLog.Write("Galat tak tertangani", e.Exception);
                string text = $"Terjadi kesalahan dan proses dibatalkan:\n\n{e.Exception.Message}";
                try { Msg.Show(text, "Depup Office", MessageBoxButtons.OK, MessageBoxIcon.Warning); }
                catch
                {
                    // kotak pesan bergaya gagal (mis. galat saat menggambar UI): pakai kotak pesan Windows
                    try { MessageBox.Show(text, "Depup Office", MessageBoxButtons.OK, MessageBoxIcon.Warning); } catch { }
                }
            };
            // galat di utas latar menutup aplikasi (tidak bisa dicegah): setidaknya tercatat untuk dilacak
            AppDomain.CurrentDomain.UnhandledException += (_, e) => AppLog.Write("Galat fatal", e.ExceptionObject as Exception);
            System.Threading.Tasks.TaskScheduler.UnobservedTaskException += (_, e) =>
            {
                AppLog.Write("Tugas latar gagal tanpa ditangani", e.Exception);
                e.SetObserved();
            };
            AppStorage.Initialize();
            Theme.Init();                     // tema terang / gelap (Ikuti Windows bawaan, seperti Android)
            ProtectedDoc.CleanupLeftovers();   // salinan terdekripsi yang tertinggal (aplikasi ditutup paksa)
            if (single.IsFirst)
            {
                Recovery.CleanupLeftovers();            // salinan pemulihan polos yang tertinggal; yang terenkripsi tetap ditawarkan
                FileAssociations.RefreshIfRegistered(); // folder aplikasi dipindah: perbarui jalur di menu "Buka dengan"
            }
            VaultForm.CleanupTempFolder();     // salinan sementara Brankas yang tertinggal
            // semua jendela (termasuk dialog) memakai ikon logo DepUp, bukan ikon bawaan WinForms
            Application.Idle += (_, _) =>
            {
                if (Theme.AppIcon is not { } icon) return;
                foreach (Form f in Application.OpenForms)
                    if (f.ShowIcon && !ReferenceEquals(f.Icon, icon)) f.Icon = icon;
            };

            string? initialFile = null;
            if (args.Length > 0)
            {
                if (!File.Exists(args[0]))
                    Msg.Show($"Berkas tidak ditemukan:\n{args[0]}", "Depup Office", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                else if (!AppStorage.IsSupportedDocument(args[0]))
                    Msg.Show(AppStorage.UnsupportedDocumentMessage(args[0]), "Depup Office", MessageBoxButtons.OK, MessageBoxIcon.Information);
                else
                    initialFile = args[0];
            }
            var main = new MainForm(initialFile);
            main.Shown += (_, _) => single.Listen(path =>
            {
                try { if (!main.IsDisposed) main.BeginInvoke(new Action(() => main.OpenFromOtherInstance(path))); }
                catch (InvalidOperationException) { }   // jendela sedang ditutup
            });
            Application.Run(main);
        }
    }
}
