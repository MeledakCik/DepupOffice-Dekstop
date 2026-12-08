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
        // dialog sedang terbuka (semua jendela aplikasi menunggunya): majukan dialog itu, buka berkasnya setelah ditutup
        var modal = TopModal();
        // berkas ini sedang disunting di jendela editor: majukan editornya
        var editor = modal == null ? EditorWindows.Find(path) : null;
        var front = modal ?? editor ?? this;
        if (front.WindowState == FormWindowState.Minimized) front.WindowState = FormWindowState.Normal;
        front.Activate();
        if (string.IsNullOrWhiteSpace(path) || editor != null) return;
        if (modal != null)
        {
            _pendingOpen = path;
            OpenAfter(modal);
            Theme.Toast(modal, $"{Path.GetFileName(path)} dibuka setelah jendela ini ditutup");
            return;
        }
        OpenDocument(path);
    }

    private static Form? TopModal() => Application.OpenForms.Cast<Form>().LastOrDefault(f => f.Modal && f.Visible && !f.IsDisposed);

    /// <summary>Dialog itu bisa milik jendela editor; setelah ditutup, jendela utama belum tentu aktif lagi.</summary>
    private void OpenAfter(Form modal) =>
        modal.FormClosed += (_, _) => { if (!IsDisposed && IsHandleCreated) BeginInvoke(new Action(OpenPendingFromOtherInstance)); };

    private void OpenPendingFromOtherInstance()
    {
        if (_pendingOpen is not { } path || IsDisposed) return;
        if (TopModal() is { } modal)
        {
            OpenAfter(modal);
            return;
        }
        _pendingOpen = null;
        OpenFromOtherInstance(path);
    }
}
