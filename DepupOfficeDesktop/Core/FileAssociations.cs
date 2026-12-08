using System;
using System.Runtime.InteropServices;
using Microsoft.Win32;

namespace DepupOfficeDesktop.Core
{
    /// <summary>
    /// Mendaftarkan Depup Office di menu "Buka dengan" Windows untuk akun ini saja (HKCU, tanpa hak administrator).
    /// Aplikasi bawaan tidak diubah: Windows tidak mengizinkannya, dan pengguna tetap memilih sendiri lewat Pengaturan
    /// Windows. Bila folder aplikasi dipindah, jalurnya diperbarui saat aplikasi dibuka (<see cref="RefreshIfRegistered"/>).
    /// </summary>
    public static class FileAssociations
    {
        public const string ProgId = "DepupOffice.Dokumen";
        public static readonly string[] Extensions = { ".pdf", ".docx", ".xlsx", ".pptx", ".csv" };

        /// <summary>Akar kunci Classes. Diganti oleh uji agar tidak menyentuh pendaftaran asli.</summary>
        internal static string ClassesRoot = @"Software\Classes";

        /// <summary>DepupOffice.exe yang sedang berjalan; bila dijalankan lewat "dotnet DepupOffice.dll", exe di sebelahnya.</summary>
        private static string ExePath
        {
            get
            {
                string? p = Environment.ProcessPath;
                if (p != null && !System.IO.Path.GetFileName(p).Equals("dotnet.exe", StringComparison.OrdinalIgnoreCase)) return p;
                return System.IO.Path.Combine(AppContext.BaseDirectory, "DepupOffice.exe");
            }
        }
        private static string Command(string exe) => $"\"{exe}\" \"%1\"";

        public static bool IsRegistered()
        {
            using var k = Registry.CurrentUser.OpenSubKey($@"{ClassesRoot}\{ProgId}\shell\open\command");
            return k?.GetValue(null) is string;
        }

        public static void Register(string? exePath = null)
        {
            string exe = exePath ?? ExePath;
            using (var prog = Registry.CurrentUser.CreateSubKey($@"{ClassesRoot}\{ProgId}"))
            {
                prog.SetValue(null, "Dokumen Depup Office");
                prog.SetValue("FriendlyTypeName", "Dokumen Depup Office");
                using (var icon = prog.CreateSubKey("DefaultIcon")) icon.SetValue(null, $"\"{exe}\",0");
                using (var cmd = prog.CreateSubKey(@"shell\open\command")) cmd.SetValue(null, Command(exe));
            }
            using (var app = Registry.CurrentUser.CreateSubKey(AppKeyFor(exe)))
            {
                app.SetValue("FriendlyAppName", Theme.AppName);
                using (var cmd = app.CreateSubKey(@"shell\open\command")) cmd.SetValue(null, Command(exe));
                using var types = app.CreateSubKey("SupportedTypes");
                foreach (var ext in Extensions) types.SetValue(ext, "");
            }
            foreach (var ext in Extensions)
            {
                using var open = Registry.CurrentUser.CreateSubKey($@"{ClassesRoot}\{ext}\OpenWithProgids");
                open.SetValue(ProgId, Array.Empty<byte>(), RegistryValueKind.None);
            }
            NotifyShell();
        }

        public static void Unregister(string? exePath = null)
        {
            string exe = exePath ?? ExePath;
            foreach (var ext in Extensions)
            {
                using var open = Registry.CurrentUser.OpenSubKey($@"{ClassesRoot}\{ext}\OpenWithProgids", writable: true);
                open?.DeleteValue(ProgId, throwOnMissingValue: false);
            }
            Registry.CurrentUser.DeleteSubKeyTree($@"{ClassesRoot}\{ProgId}", throwOnMissingSubKey: false);
            Registry.CurrentUser.DeleteSubKeyTree(AppKeyFor(exe), throwOnMissingSubKey: false);
            NotifyShell();
        }

        /// <summary>Sudah terdaftar tetapi aplikasi dipindah ke folder lain: perbarui jalurnya tanpa bertanya.</summary>
        public static void RefreshIfRegistered()
        {
            try
            {
                using var k = Registry.CurrentUser.OpenSubKey($@"{ClassesRoot}\{ProgId}\shell\open\command");
                if (k?.GetValue(null) is not string cmd) return;
                if (!string.Equals(cmd, Command(ExePath), StringComparison.OrdinalIgnoreCase)) Register();
            }
            catch (Exception ex) when (ex is UnauthorizedAccessException or System.Security.SecurityException or System.IO.IOException) { }
        }

        /// <summary>Pengaturan Windows › Aplikasi bawaan, tempat pengguna menjadikan Depup Office aplikasi utama.</summary>
        public static void OpenDefaultAppsSettings() => ShellOpen.Open("ms-settings:defaultapps");

        private static string AppKeyFor(string exe) => $@"{ClassesRoot}\Applications\{System.IO.Path.GetFileName(exe)}";

        private static void NotifyShell()
        {
            if (ClassesRoot != @"Software\Classes") return;   // uji: Explorer tidak perlu diberi tahu
            try { SHChangeNotify(0x08000000 /* SHCNE_ASSOCCHANGED */, 0, IntPtr.Zero, IntPtr.Zero); } catch (Exception ex) when (ex is DllNotFoundException or EntryPointNotFoundException) { }
        }

        [DllImport("shell32.dll")]
        private static extern void SHChangeNotify(int eventId, uint flags, IntPtr item1, IntPtr item2);
    }
}
