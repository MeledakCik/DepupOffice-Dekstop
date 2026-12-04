using System.Diagnostics;

namespace DepupOfficeDesktop.Core
{
    /// <summary>
    /// Satu-satunya pintu untuk membuka program lain (Explorer, browser, aplikasi bawaan berkas).
    /// Kegagalan tidak pernah memunculkan galat. Saat diuji, <see cref="Override"/> mencatat permintaan tanpa membuka apa pun.
    /// </summary>
    public static class ShellOpen
    {
        internal static Action<string>? Override;

        /// <summary>Buka berkas / folder / tautan dengan aplikasi bawaan Windows.</summary>
        public static bool Open(string target)
        {
            if (string.IsNullOrWhiteSpace(target)) return false;
            if (Override != null) { Override("open:" + target); return true; }
            try { Process.Start(new ProcessStartInfo(target) { UseShellExecute = true }); return true; }
            catch { return false; }
        }

        /// <summary>Tampilkan berkas terpilih di Windows Explorer (folder: dibuka).</summary>
        public static bool Reveal(string path)
        {
            if (string.IsNullOrWhiteSpace(path)) return false;
            if (Override != null) { Override("reveal:" + path); return true; }
            try
            {
                if (Directory.Exists(path)) Process.Start("explorer.exe", $"\"{path}\"");
                else Process.Start("explorer.exe", $"/select,\"{path}\"");
                return true;
            }
            catch { return false; }
        }
    }
}
