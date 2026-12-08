using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Security.Cryptography;
using System.Text.Json;
using System.Text.Json.Serialization;

namespace DepupOfficeDesktop.Core
{
    /// <summary>
    /// Pemulihan dokumen setelah aplikasi tertutup tidak normal (mati listrik, Windows dimatikan paksa, galat).
    /// Editor menulis salinan dokumen yang belum disimpan ke %LOCALAPPDATA%\DepupOfficeDesktop\Recovery, terenkripsi
    /// DPAPI sehingga hanya akun Windows ini yang bisa membukanya. Berkas asli tidak pernah disentuh. Salinan dihapus
    /// saat dokumen disimpan atau ditutup dengan benar; salinan yang masih ada saat aplikasi dibuka ditawarkan untuk
    /// dipulihkan.
    /// </summary>
    public static class Recovery
    {
        /// <summary>Data satu salinan. Disimpan terenkripsi di awal berkas .rec, terpisah dari isi dokumen.</summary>
        public sealed class Entry
        {
            public string Id { get; set; } = "";
            /// <summary>docx, xlsx, atau pptx.</summary>
            public string Kind { get; set; } = "";
            /// <summary>Berkas yang sedang disunting; null = dokumen baru yang belum pernah disimpan.</summary>
            public string? OriginalPath { get; set; }
            public string DisplayName { get; set; } = "";
            public DateTime SavedAtUtc { get; set; }
            public int Pid { get; set; }
            public long ProcessStartUtcTicks { get; set; }
            /// <summary>Spreadsheet: isi berkas asli yang tidak ikut tersimpan (peringatan sebelum menimpa tetap muncul).</summary>
            public List<string> Lossy { get; set; } = new();
            /// <summary>Presentasi dari aplikasi lain dan jumlah elemen yang tidak bisa disunting.</summary>
            public bool Foreign { get; set; }
            public int Unsupported { get; set; }
            /// <summary>Spreadsheet CSV: pemisah kolom berkas asli ("," ";" atau tab).</summary>
            public string? CsvSeparator { get; set; }

            [JsonIgnore] public string FilePath { get; set; } = "";
            [JsonIgnore] public DateTime SavedAtLocal => SavedAtUtc.ToLocalTime();
        }

        private static readonly byte[] Magic = "DPRC1"u8.ToArray();
        private static readonly byte[] Entropy = "DepupOfficeDesktop/Pemulihan/v1"u8.ToArray();

        /// <summary>Identitas proses ini (pid + waktu mulai): salinan milik proses yang masih berjalan bukan yatim.</summary>
        internal static (int Pid, long Start) Self = CurrentProcess();

        public static string Dir => Path.Combine(AppStorage.AppDataDir, "Recovery");
        private static string OpenRoot => Path.Combine(Dir, "open");
        private static string PathOf(string id) => Path.Combine(Dir, id + ".rec");

        public static string NewId() => Guid.NewGuid().ToString("N");

        private static (int, long) CurrentProcess()
        {
            try
            {
                using var p = Process.GetCurrentProcess();
                return (p.Id, p.StartTime.ToUniversalTime().Ticks);
            }
            catch (Exception ex) when (ex is InvalidOperationException or System.ComponentModel.Win32Exception or NotSupportedException)
            {
                return (Environment.ProcessId, 0);
            }
        }

        /// <summary>
        /// Tulis atau perbarui salinan <paramref name="e"/>. <paramref name="writer"/> menulis dokumen ke jalur yang diberikan;
        /// berkas polos itu langsung dihapus setelah isinya dienkripsi. Penggantian berkas .rec atomik (tulis lalu pindah).
        /// </summary>
        public static void Write(Entry e, Action<string> writer)
        {
            Directory.CreateDirectory(Dir);
            string plain = Path.Combine(Dir, $"{e.Id}.writing.{e.Kind}");
            string tmp = Path.Combine(Dir, $"{e.Id}.rec.tmp");
            try
            {
                writer(plain);
                byte[] payload = File.ReadAllBytes(plain);
                TryDelete(plain);
                e.SavedAtUtc = DateTime.UtcNow;
                (e.Pid, e.ProcessStartUtcTicks) = Self;
                byte[] head = ProtectedData.Protect(JsonSerializer.SerializeToUtf8Bytes(e), Entropy, DataProtectionScope.CurrentUser);
                byte[] body = ProtectedData.Protect(payload, Entropy, DataProtectionScope.CurrentUser);
                using (var fs = new FileStream(tmp, FileMode.Create, FileAccess.Write, FileShare.None))
                {
                    fs.Write(Magic);
                    fs.Write(BitConverter.GetBytes(head.Length));
                    fs.Write(head);
                    fs.Write(body);
                }
                File.Move(tmp, PathOf(e.Id), true);
                e.FilePath = PathOf(e.Id);
            }
            finally
            {
                TryDelete(plain);
                TryDelete(tmp);
            }
        }

        /// <summary>Hapus salinan (dokumen sudah disimpan, atau pengguna memilih tidak menyimpan).</summary>
        public static void Discard(string id) => TryDelete(PathOf(id));

        public static bool Exists(string id) => File.Exists(PathOf(id));

        /// <summary>
        /// Salinan milik proses Depup yang sudah tidak berjalan, terbaru dulu. Berkas rusak atau milik akun Windows lain
        /// (tidak bisa didekripsi) dihapus karena tidak akan pernah bisa dibuka.
        /// </summary>
        public static List<Entry> Orphans()
        {
            var list = new List<Entry>();
            if (!Directory.Exists(Dir)) return list;
            foreach (var f in SafeFiles("*.rec"))
            {
                var e = ReadHeader(f);
                if (e == null) { TryDelete(f); continue; }
                if (e.Pid == Self.Pid && e.ProcessStartUtcTicks == Self.Start) continue;
                if (IsAlive(e.Pid, e.ProcessStartUtcTicks)) continue;
                list.Add(e);
            }
            return list.OrderByDescending(x => x.SavedAtUtc).ToList();
        }

        private static Entry? ReadHeader(string file)
        {
            try
            {
                using var fs = new FileStream(file, FileMode.Open, FileAccess.Read, FileShare.Read);
                var magic = new byte[Magic.Length];
                if (fs.Read(magic, 0, magic.Length) != magic.Length || !magic.AsSpan().SequenceEqual(Magic)) return null;
                var len = new byte[4];
                if (fs.Read(len, 0, 4) != 4) return null;
                int n = BitConverter.ToInt32(len, 0);
                if (n <= 0 || n > 1 << 20 || n > fs.Length - fs.Position) return null;
                var head = new byte[n];
                fs.ReadExactly(head);
                var e = JsonSerializer.Deserialize<Entry>(ProtectedData.Unprotect(head, Entropy, DataProtectionScope.CurrentUser));
                if (e == null || e.Kind is not ("docx" or "xlsx" or "pptx") || e.Id.Length == 0) return null;
                e.FilePath = file;
                return e;
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or CryptographicException or JsonException
                                           or EndOfStreamException or NotSupportedException)
            {
                return null;
            }
        }

        private static bool IsAlive(int pid, long startTicks)
        {
            try
            {
                using var p = Process.GetProcessById(pid);
                return startTicks != 0 && p.StartTime.ToUniversalTime().Ticks == startTicks;
            }
            catch (Exception ex) when (ex is ArgumentException or InvalidOperationException or System.ComponentModel.Win32Exception or NotSupportedException)
            {
                return false;
            }
        }

        /// <summary>
        /// Dekripsi isi salinan ke folder kerja sementara (dipakai editor sebagai sumber) dengan nama dokumen aslinya.
        /// null = salinan rusak.
        /// </summary>
        public static string? Extract(Entry e)
        {
            try
            {
                byte[] data = File.ReadAllBytes(e.FilePath);
                int n = BitConverter.ToInt32(data, Magic.Length);
                int start = Magic.Length + 4 + n;
                if (n <= 0 || start >= data.Length) return null;
                byte[] payload = ProtectedData.Unprotect(data[start..], Entropy, DataProtectionScope.CurrentUser);
                string dir = Path.Combine(OpenRoot, e.Id);
                Directory.CreateDirectory(dir);
                string path = Path.Combine(dir, SafeName(e.DisplayName, e.Kind));
                File.WriteAllBytes(path, payload);
                return path;
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or CryptographicException or ArgumentException)
            {
                return null;
            }
        }

        /// <summary>Hapus folder kerja hasil <see cref="Extract"/>.</summary>
        public static void CleanupExtract(string id)
        {
            try { string d = Path.Combine(OpenRoot, id); if (Directory.Exists(d)) Directory.Delete(d, true); }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { }
        }

        /// <summary>
        /// Saat aplikasi mulai: hapus salinan polos yang tertinggal (folder kerja pemulihan dan berkas setengah tulis).
        /// Salinan terenkripsi .rec tetap ada untuk ditawarkan.
        /// </summary>
        public static void CleanupLeftovers()
        {
            if (!Directory.Exists(Dir)) return;
            try { if (Directory.Exists(OpenRoot)) Directory.Delete(OpenRoot, true); }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { }
            foreach (var f in SafeFiles("*.writing.*").Concat(SafeFiles("*.rec.tmp")))
            {
                try { if (DateTime.UtcNow - File.GetLastWriteTimeUtc(f) > TimeSpan.FromMinutes(5)) File.Delete(f); }
                catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { }
            }
        }

        /// <summary>Hapus semua salinan milik proses yang sudah tidak berjalan.</summary>
        public static int DiscardOrphans()
        {
            var all = Orphans();
            foreach (var e in all) TryDelete(e.FilePath);
            return all.Count;
        }

        private static IEnumerable<string> SafeFiles(string pattern)
        {
            try { return Directory.GetFiles(Dir, pattern); }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { return Array.Empty<string>(); }
        }

        private static string SafeName(string name, string kind)
        {
            string ext = "." + kind;
            string baseName = string.IsNullOrWhiteSpace(name) ? "Dokumen" : Path.GetFileName(name.Trim());
            foreach (char c in Path.GetInvalidFileNameChars()) baseName = baseName.Replace(c, '_');
            if (!baseName.EndsWith(ext, StringComparison.OrdinalIgnoreCase)) baseName = Path.GetFileNameWithoutExtension(baseName) + ext;
            return baseName.Length > 120 ? baseName[..(120 - ext.Length)] + ext : baseName;
        }

        private static void TryDelete(string path)
        {
            try { if (File.Exists(path)) File.Delete(path); }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { }
        }
    }
}
