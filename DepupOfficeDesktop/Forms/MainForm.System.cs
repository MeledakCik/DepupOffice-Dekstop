using DepupOfficeDesktop.Core;

namespace DepupOfficeDesktop.Forms;

/// <summary>Pengaturan › Sistem: menu "Buka dengan" Windows (lihat <see cref="FileAssociations"/>).</summary>
public partial class MainForm
{
    private static bool SafeIsRegistered()
    {
        try { return FileAssociations.IsRegistered(); }
        catch (Exception ex) when (ex is UnauthorizedAccessException or System.Security.SecurityException or IOException) { return false; }
    }

    private void ShowFileAssociationDialog()
    {
        bool registered = SafeIsRegistered();
        using var d = new Dlg("Buka berkas dari Explorer", "PDF, Word, Excel, PowerPoint, dan CSV", 520);
        d.Label(registered
            ? "Depup Office sudah ada di menu “Buka dengan” (klik kanan berkas di Explorer) untuk akun Windows ini."
            : "Tambahkan Depup Office ke menu “Buka dengan” (klik kanan berkas di Explorer). Hanya untuk akun Windows ini, tanpa hak administrator; aplikasi bawaan Anda tidak berubah.",
            false, Theme.TEXT, 0);
        d.Label("Berkas yang dibuka dari Explorer saat Depup Office sedang berjalan masuk ke jendela yang sama. " +
                "Untuk menjadikan Depup Office aplikasi utama, pilih di Pengaturan Windows › Aplikasi bawaan.", false, Theme.MUTED, 8);
        void Run(Action change, string done)
        {
            try { change(); Theme.Toast(this, done); }
            catch (Exception ex) when (ex is UnauthorizedAccessException or System.Security.SecurityException or IOException)
            {
                Msg.Show(d, "Pengaturan Windows tidak bisa diubah: " + ex.Message, "Buka berkas dari Explorer", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            d.Close();
        }
        if (registered) d.Action("Hapus dari menu", false, () => Run(() => FileAssociations.Unregister(), "Depup Office dihapus dari menu Buka dengan"), Theme.RED);
        else d.Action("Tambahkan", true, () => Run(() => FileAssociations.Register(), "Depup Office ditambahkan ke menu Buka dengan"));
        d.Action("Aplikasi bawaan Windows…", false, FileAssociations.OpenDefaultAppsSettings, Theme.TEXT);
        d.Action("Tutup", false, d.Close, Theme.TEXT);
        d.ShowDialog(this);
        RenderCurrentTab(preserveScroll: true);
    }

    /// <summary>Pengaturan › Sistem › Laporan kesalahan: lihat, lampirkan ke email, atau hapus <see cref="AppLog"/>.</summary>
    private void ShowErrorLogDialog()
    {
        if (!AppLog.HasEntries)
        {
            Theme.Toast(this, "Belum ada kesalahan tercatat.");
            return;
        }
        string path = AppLog.FilePath;
        var info = new FileInfo(path);
        using var d = new Dlg("Laporan kesalahan", $"{AppStorage.FmtSize(info.Length)} · terakhir {info.LastWriteTime:d MMM yyyy, HH:mm}", 520);
        d.Label("Kesalahan yang terjadi saat memakai Depup Office dicatat di PC ini supaya bisa dilacak. Laporan ini tidak pernah dikirim otomatis.",
            false, Theme.TEXT, 0);
        d.Label("Isinya bisa memuat nama berkas yang gagal diproses. Bila ingin melapor, lampirkan berkas ini ke email “Kirim masukan”.",
            false, Theme.MUTED, 8);
        d.Action("Tampilkan di Explorer", true, () => { ShellOpen.Reveal(path); d.Close(); });
        d.Action("Hapus laporan", false, () =>
        {
            if (AppLog.Clear()) { Theme.Toast(this, "Laporan kesalahan dihapus"); d.Close(); }
            else Msg.Show(d, "Laporan sedang dipakai aplikasi lain. Tutup berkasnya, lalu coba lagi.", "Laporan kesalahan", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }, Theme.RED);
        d.Action("Tutup", false, d.Close, Theme.TEXT);
        d.ShowDialog(this);
        RenderCurrentTab(preserveScroll: true);
    }
}
