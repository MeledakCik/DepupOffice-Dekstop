using DepupOfficeDesktop.Core;

namespace DepupOfficeDesktop.Forms;

/// <summary>Berkas yang dibuka dari Explorer saat aplikasi sudah berjalan (lihat <see cref="SingleInstance"/>).</summary>
public partial class MainForm
{
    private string? _pendingOpen;

    /// <summary>Dipanggil di utas UI dengan jalur dari proses kedua; kosong = cukup tampilkan jendela.</summary>
    internal void OpenFromOtherInstance(string path)
    {
        if (IsDisposed) return;
        // editor atau dialog sedang terbuka di atas jendela utama: majukan itu, buka berkasnya setelah ditutup
        var modal = Application.OpenForms.Cast<Form>().LastOrDefault(f => f.Modal && f.Visible && !f.IsDisposed);
        var front = modal ?? this;
        if (front.WindowState == FormWindowState.Minimized) front.WindowState = FormWindowState.Normal;
        front.Activate();
        if (string.IsNullOrWhiteSpace(path)) return;
        if (modal != null)
        {
            _pendingOpen = path;
            Theme.Toast(modal, $"{Path.GetFileName(path)} dibuka setelah jendela ini ditutup");
            return;
        }
        OpenDocument(path);
    }

    private void OpenPendingFromOtherInstance()
    {
        if (_pendingOpen is not { } path || IsDisposed) return;
        if (Application.OpenForms.Cast<Form>().Any(f => f.Modal && f.Visible)) return;
        _pendingOpen = null;
        OpenDocument(path);
    }
}
