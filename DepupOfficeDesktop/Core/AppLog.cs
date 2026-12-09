using System;
using System.Collections.Generic;
using System.IO;
using System.Text;

namespace DepupOfficeDesktop.Core
{
    /// <summary>
    /// Laporan kesalahan lokal (<c>%LOCALAPPDATA%\DepupOfficeDesktop\log.txt</c>). Galat yang ditangani tanpa pesan
    /// (mis. satu catatan rusak dilewati, pengaturan gagal disimpan) tetap tercatat supaya bisa dilacak.
    /// Hanya disimpan di PC ini dan tidak pernah dikirim; pengguna bisa melampirkannya sendiri saat melapor
    /// (Pengaturan → Sistem → Laporan kesalahan).
    /// Berkas dibatasi ±512 KB (yang lama menjadi log.1.txt) dan galat yang sama persis dicatat paling banyak
    /// 3 kali per sesi, jadi berkas tidak membengkak walau galat berulang di dalam perulangan.
    /// </summary>
    public static class AppLog
    {
        private const long MaxBytes = 512 * 1024;
        private const int MaxRepeats = 3;
        private static readonly object Gate = new();
        private static readonly Dictionary<string, int> Seen = new();
        private static bool _sessionHeaderWritten;

        /// <summary>Lokasi laporan; kosong sebelum <see cref="AppStorage"/> siap.</summary>
        public static string FilePath =>
            string.IsNullOrEmpty(AppStorage.AppDataDir) ? "" : Path.Combine(AppStorage.AppDataDir, "log.txt");

        /// <summary>Ada kesalahan yang tercatat?</summary>
        public static bool HasEntries
        {
            get
            {
                try { string p = FilePath; return p.Length > 0 && File.Exists(p) && new FileInfo(p).Length > 0; }
                catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { return false; }
            }
        }

        /// <summary>Catat galat beserta konteksnya (apa yang sedang dikerjakan). Tidak pernah melempar.</summary>
        public static void Write(string context, Exception? ex = null)
        {
            try
            {
                string path = FilePath;
                if (path.Length == 0) return;
                string key = context + "|" + ex?.GetType().FullName + "|" + ex?.Message;
                lock (Gate)
                {
                    Seen.TryGetValue(key, out int count);
                    if (count >= MaxRepeats) return;
                    Seen[key] = count + 1;

                    var sb = new StringBuilder();
                    if (!_sessionHeaderWritten)
                    {
                        _sessionHeaderWritten = true;
                        sb.Append("--- Depup Office ").Append(Theme.AppVersion).Append(" · ").Append(Environment.OSVersion.VersionString).AppendLine(" ---");
                    }
                    sb.Append(DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")).Append("  ").Append(context);
                    if (count + 1 == MaxRepeats) sb.Append("  (berulang; berikutnya tidak dicatat lagi di sesi ini)");
                    sb.AppendLine();
                    if (ex != null)
                        sb.Append("    ").AppendLine(ex.ToString().Replace("\r\n", "\n").Replace("\n", Environment.NewLine + "    "));

                    if (File.Exists(path) && new FileInfo(path).Length > MaxBytes)
                        File.Move(path, Path.Combine(Path.GetDirectoryName(path)!, "log.1.txt"), overwrite: true);
                    File.AppendAllText(path, sb.ToString(), new UTF8Encoding(false));
                }
            }
            catch
            {
                // mencatat tidak boleh menimbulkan galat baru (disk penuh, folder hanya-baca, dsb.)
            }
        }

        /// <summary>Hapus laporan (dan cadangannya). Mengembalikan false bila berkas sedang dipakai.</summary>
        public static bool Clear()
        {
            try
            {
                lock (Gate)
                {
                    string path = FilePath;
                    if (path.Length == 0) return true;
                    if (File.Exists(path)) File.Delete(path);
                    string old = Path.Combine(Path.GetDirectoryName(path)!, "log.1.txt");
                    if (File.Exists(old)) File.Delete(old);
                    Seen.Clear();
                    _sessionHeaderWritten = false;
                    return true;
                }
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { return false; }
        }
    }
}
