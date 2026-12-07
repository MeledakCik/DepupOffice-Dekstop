using System;
using System.IO;
using System.Runtime.InteropServices;

namespace DepupOfficeDesktop.Core
{
    /// <summary>
    /// Hapus berkas milik pengguna lewat Recycle Bin Windows, sehingga masih bisa dipulihkan.
    /// Memakai SHFileOperation dengan FOF_WANTNUKEWARNING: bila berkas tidak bisa masuk Recycle Bin (flashdisk, drive
    /// jaringan, berkas terlalu besar), Windows memperingatkan dulu dan pengguna bisa membatalkan. Pembungkus
    /// Microsoft.VisualBasic.FileIO tidak bisa dipakai karena memasang FOF_NOCONFIRMATION tanpa peringatan itu, sehingga
    /// berkas seperti itu langsung terhapus permanen.
    /// </summary>
    internal static class RecycleBin
    {
        private const uint FO_DELETE = 0x0003;
        private const ushort FOF_SILENT = 0x0004, FOF_NOCONFIRMATION = 0x0010, FOF_ALLOWUNDO = 0x0040,
            FOF_NOERRORUI = 0x0400, FOF_WANTNUKEWARNING = 0x4000;

        /// <summary>
        /// Pindahkan berkas ke Recycle Bin. true = berhasil; false = dibatalkan pengguna (mis. menolak peringatan bahwa
        /// berkas akan dihapus permanen). Galat lain dilempar sebagai <see cref="IOException"/>.
        /// </summary>
        public static bool MoveFile(string path, IntPtr ownerHandle = default)
        {
            string full = Path.GetFullPath(path);
            if (!File.Exists(full)) throw new FileNotFoundException("Berkas tidak ditemukan.", full);
            int rc = Delete(full, FOF_ALLOWUNDO | FOF_NOCONFIRMATION | FOF_WANTNUKEWARNING | FOF_SILENT | FOF_NOERRORUI, ownerHandle, out bool aborted);
            if (!File.Exists(full)) return true;
            if (aborted) return false;
            throw new IOException(rc == 0
                ? "Windows tidak memindahkan berkas ke Recycle Bin."
                : $"Windows tidak bisa memindahkan berkas ke Recycle Bin (kode 0x{rc:X}). Mungkin berkas sedang dibuka aplikasi lain.");
        }

        /// <summary>Panggilan SHFileOperation FO_DELETE (internal agar bisa diuji tanpa menyentuh Recycle Bin).</summary>
        internal static int Delete(string fullPath, ushort flags, IntPtr ownerHandle, out bool aborted)
        {
            string from = fullPath + "\0";   // daftar diakhiri dua karakter null; marshaler menambah yang kedua
            if (IntPtr.Size == 8)
            {
                var op = new SHFILEOPSTRUCT64 { hwnd = ownerHandle, wFunc = FO_DELETE, pFrom = from, fFlags = flags };
                int rc = SHFileOperation64(ref op);
                aborted = op.fAnyOperationsAborted;
                return rc;
            }
            else
            {
                var op = new SHFILEOPSTRUCT32 { hwnd = ownerHandle, wFunc = FO_DELETE, pFrom = from, fFlags = flags };
                int rc = SHFileOperation32(ref op);
                aborted = op.fAnyOperationsAborted;
                return rc;
            }
        }

        // shellapi.h: SHFILEOPSTRUCTW dipadatkan 1 byte pada Windows 32-bit, perataan alami pada 64-bit.
        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
        private struct SHFILEOPSTRUCT64
        {
            public IntPtr hwnd;
            public uint wFunc;
            [MarshalAs(UnmanagedType.LPWStr)] public string pFrom;
            [MarshalAs(UnmanagedType.LPWStr)] public string? pTo;
            public ushort fFlags;
            [MarshalAs(UnmanagedType.Bool)] public bool fAnyOperationsAborted;
            public IntPtr hNameMappings;
            [MarshalAs(UnmanagedType.LPWStr)] public string? lpszProgressTitle;
        }

        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode, Pack = 1)]
        private struct SHFILEOPSTRUCT32
        {
            public IntPtr hwnd;
            public uint wFunc;
            [MarshalAs(UnmanagedType.LPWStr)] public string pFrom;
            [MarshalAs(UnmanagedType.LPWStr)] public string? pTo;
            public ushort fFlags;
            [MarshalAs(UnmanagedType.Bool)] public bool fAnyOperationsAborted;
            public IntPtr hNameMappings;
            [MarshalAs(UnmanagedType.LPWStr)] public string? lpszProgressTitle;
        }

        [DllImport("shell32.dll", CharSet = CharSet.Unicode, EntryPoint = "SHFileOperationW")]
        private static extern int SHFileOperation64(ref SHFILEOPSTRUCT64 op);

        [DllImport("shell32.dll", CharSet = CharSet.Unicode, EntryPoint = "SHFileOperationW")]
        private static extern int SHFileOperation32(ref SHFILEOPSTRUCT32 op);
    }
}
