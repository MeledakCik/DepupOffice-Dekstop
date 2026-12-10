using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text.Json;
using System.Text.RegularExpressions;

namespace DepupOfficeDesktop.Core
{
    public record RecentEntry(string FilePath, string Name, string Mime, long TimestampMs);
    public record ShareEntry(string Name, string Target, long SizeBytes, long TimestampMs);
    public record LastJobEntry(string Title, string FileName, string FilePath);

    public class AppConfigData
    {
        public List<RecentEntry> RecentFiles { get; set; } = new();
        public HashSet<string> Bookmarks { get; set; } = new();
        /// <summary>Berkas yang disematkan di Beranda (Android Meta.pin), terbaru di depan.</summary>
        public List<string> PinnedFiles { get; set; } = new();
        public List<ShareEntry> Shares { get; set; } = new();
        public LastJobEntry? LastJob { get; set; }

        // DocSettings (Util.kt)
        public int DocFontFamily { get; set; } = 0; // 0 = Sans (Calibri/Segoe), 1 = Times New Roman
        public float DocFontSize { get; set; } = 12f;
        public int DocMarginMode { get; set; } = 0; // 0 = Normal (2.5cm), 1 = Sempit (1.2cm), 2 = Lebar (3.8cm)
        public float DocLineSpacing { get; set; } = 1.15f;
        public string DocPageSize { get; set; } = "A4"; // A4, Letter, F4

        // SheetSettings (Util.kt)
        public bool SheetShowGridlines { get; set; } = true;
        public string SheetCurrencySymbol { get; set; } = "Rp";
        public string SheetCsvSeparator { get; set; } = ",";
        public bool SheetAutoSum { get; set; } = true;

        /// <summary>Editor menulis salinan pemulihan terenkripsi selama ada perubahan yang belum disimpan (Core.Recovery).</summary>
        public bool AutoRecover { get; set; } = true;
        /// <summary>Pengguna sudah menyatakan berhak memakai EXE ke PDF (cukup sekali, tidak ditanya tiap sesi).</summary>
        public bool ExeRightsConfirmed { get; set; }
        /// <summary>Batas ukuran Kompres PDF terakhir dalam KB seperti tertulis di pengumuman (0 = tanpa target, pakai tingkat).</summary>
        public int CompressTargetKb { get; set; } = 500;
        /// <summary>Tingkat Kompres PDF tanpa target: 0 = ringan, 1 = sedang, 2 = tinggi.</summary>
        public int CompressLevel { get; set; } = 1;

        // PdfSettings (Util.kt)
        public float PdfDefaultZoom { get; set; } = 1.0f;
        public float UiZoom { get; set; } = 0.9f;    // zoom antarmuka (Ctrl + / Ctrl − / Ctrl 0)
        public bool GlassEffect { get; set; } = true; // warna kaca pada rangka dan Mica jika didukung
        public int ThemeMode { get; set; } = 0;      // 0 = Ikuti Windows, 1 = Terang, 2 = Gelap (Saya › Tampilan)
        public int PdfReaderTheme { get; set; } = 0; // 0 = Siang, 1 = Malam, 2 = Sepia, 3 = Eye-Care
        public bool PdfSmoothScroll { get; set; } = true;

        // VaultSettings (VaultActivity.kt)
        /// <summary>PIN Brankas versi lama (hash SHA-256). Dihapus setelah Brankas ditingkatkan ke vault.key v2 (kunci terikat PIN).</summary>
        public string? VaultSalt { get; set; }
        public string? VaultPinHash { get; set; }
        /// <summary>
        /// Kunci Brankas versi lama (dibungkus kunci turunan nama pengguna@komputer). Saat PIN dimasukkan, kunci ini ikut
        /// dibungkus PIN di vault.key lalu dihapus dari sini (<see cref="VaultManager.Unlock"/>).
        /// </summary>
        public string? VaultMasterKeyProtectedBase64 { get; set; }
        /// <summary>PIN Brankas salah berturut-turut (direset saat PIN benar).</summary>
        public int VaultFailedAttempts { get; set; }
        /// <summary>Brankas baru boleh dicoba lagi setelah waktu ini (Unix ms, UTC); 0 = tidak ada jeda.</summary>
        public long VaultLockedUntilUtcMs { get; set; }
    }

    /// <summary>
    /// Porting dari Util.kt (Files, Recent, Meta, DocSettings, SheetSettings, PdfSettings).
    /// Mengelola folder utama Documents\DepupOffice (termasuk subfolder Gambar & Salinan) dan konfigurasi lokal JSON.
    /// </summary>
    public static class AppStorage
    {
        public const string MIME_PDF = "application/pdf";
        public const string MIME_DOCX = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
        public const string MIME_XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
        public const string MIME_PPTX = "application/vnd.openxmlformats-officedocument.presentationml.presentation";
        private static readonly string[] SupportedDocumentExtensions =
        {
            ".pdf", ".docx", ".xlsx", ".pptx", ".csv", ".txt", ".md", ".jpg", ".jpeg", ".png", ".bmp"
        };

        public static string DocumentPickerFilter { get; } =
            $"Dokumen yang didukung|{string.Join(";", SupportedDocumentExtensions.Select(extension => "*" + extension))}|Semua berkas (*.*)|*.*";

        public static string OutDir { get; private set; } = "";
        public static string PicturesDir { get; private set; } = "";
        public static string DownloadsDir { get; private set; } = "";
        public static string AppDataDir { get; private set; } = "";
        public static string VaultDir { get; private set; } = "";
        public static string HistoryDatabasePath => Path.Combine(AppDataDir, "depup_history.db");
        private static string ConfigFilePath => Path.Combine(AppDataDir, "depup_config.json");

        public static AppConfigData Config { get; private set; } = new();

        /// <summary>
        /// Hanya untuk uji: semua folder (hasil, brankas, riwayat, konfigurasi, catatan) di bawah <paramref name="root"/>,
        /// sehingga uji tidak menyentuh Documents\DepupOffice, PIN brankas, atau riwayat milik pengguna.
        /// </summary>
        internal static void InitializeForTests(string root)
        {
            AppDataDir = EnsureDirectory(Path.Combine(root, "app"), Path.Combine(root, "app"));
            VaultDir = EnsureDirectory(Path.Combine(AppDataDir, "vault"), Path.Combine(AppDataDir, "vault"));
            OutDir = EnsureDirectory(Path.Combine(root, "DepupOffice"), Path.Combine(root, "DepupOffice"));
            PicturesDir = EnsureDirectory(Path.Combine(OutDir, "Gambar"), Path.Combine(OutDir, "Gambar"));
            DownloadsDir = EnsureDirectory(Path.Combine(OutDir, "Salinan"), Path.Combine(OutDir, "Salinan"));
            Config = new AppConfigData();
            LoadConfig();
            LocalHistoryDatabase.Initialize(HistoryDatabasePath, Config);
            Notes.UseFileForTests(Path.Combine(AppDataDir, "notes.json"));
        }

        public static void Initialize()
        {
            // Known folders can point to an unavailable OneDrive/network location.
            // Never let that prevent the application from starting; use LocalAppData
            // (or the user temp directory as a last resort) when a folder is missing.
            string fallbackRoot = GetWritableRoot();
            string localApp = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);

            AppDataDir = EnsureDirectory(
                Path.Combine(string.IsNullOrWhiteSpace(localApp) ? fallbackRoot : localApp, "DepupOfficeDesktop"),
                Path.Combine(fallbackRoot, "DepupOfficeDesktop"));
            VaultDir = EnsureDirectory(Path.Combine(AppDataDir, "vault"), Path.Combine(fallbackRoot, "DepupOfficeDesktop", "vault"));

            string docs = Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments);
            OutDir = EnsureDirectory(
                Path.Combine(string.IsNullOrWhiteSpace(docs) ? fallbackRoot : docs, "DepupOffice"),
                Path.Combine(fallbackRoot, "Documents", "DepupOffice"));

            // Semua hasil olahan disimpan di dalam Documents\DepupOffice (bukan Downloads/Pictures).
            PicturesDir = EnsureDirectory(
                Path.Combine(OutDir, "Gambar"),
                Path.Combine(fallbackRoot, "Documents", "DepupOffice", "Gambar"));

            DownloadsDir = EnsureDirectory(
                Path.Combine(OutDir, "Salinan"),
                Path.Combine(fallbackRoot, "Documents", "DepupOffice", "Salinan"));

            LoadConfig();
            LocalHistoryDatabase.Initialize(HistoryDatabasePath, Config);
            PrivacyManager.EnsurePrivacyFileExists();
        }

        public static bool IsSupportedDocument(string filePath)
            => SupportedDocumentExtensions.Contains(Path.GetExtension(filePath), StringComparer.OrdinalIgnoreCase);

        public static string UnsupportedDocumentMessage(string filePath)
        {
            string extension = Path.GetExtension(filePath).ToLowerInvariant();
            return extension switch
            {
                ".doc" => "Format Word .doc belum didukung. Simpan atau ekspor dokumen sebagai .docx, lalu buka kembali.",
                ".ppt" => "Format PowerPoint .ppt lama belum didukung. Simpan presentasi sebagai .pptx, lalu buka kembali.",
                ".xls" => "Format Excel .xls belum didukung. Simpan dokumen sebagai .xlsx atau .csv, lalu buka kembali.",
                _ => $"Format { (string.IsNullOrEmpty(extension) ? "berkas ini" : extension) } belum didukung. Pilih PDF, DOCX, XLSX, PPTX, CSV, JPG, atau PNG."
            };
        }

        private static string GetWritableRoot()
        {
            string localApp = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
            if (!string.IsNullOrWhiteSpace(localApp))
            {
                try
                {
                    Directory.CreateDirectory(localApp);
                    return localApp;
                }
                catch { }
            }

            return Path.GetTempPath();
        }

        private static string EnsureDirectory(string preferred, string fallback)
        {
            try
            {
                Directory.CreateDirectory(preferred);
                return preferred;
            }
            catch (IOException) { }
            catch (UnauthorizedAccessException) { }
            catch (ArgumentException) { }

            Directory.CreateDirectory(fallback);
            return fallback;
        }

        public static void LoadConfig()
        {
            try
            {
                if (File.Exists(ConfigFilePath))
                {
                    string json = File.ReadAllText(ConfigFilePath);
                    var loaded = JsonSerializer.Deserialize<AppConfigData>(json);
                    if (loaded != null) Config = loaded;
                }
            }
            catch
            {
                // Konfigurasi rusak: simpan salinannya (berisi PIN & pengaturan) sebelum memakai bawaan, agar penyimpanan
                // berikutnya tidak menghapus isinya untuk selamanya.
                try { File.Copy(ConfigFilePath, $"{ConfigFilePath}.rusak-{DateTime.Now:yyyyMMdd-HHmmss}", overwrite: false); } catch { }
                Config = new AppConfigData();
            }
        }

        /// <summary>Tulis konfigurasi secara atomik (berkas sementara → ganti), sehingga tidak pernah tertinggal setengah jadi.</summary>
        public static void SaveConfig()
        {
            string temp = ConfigFilePath + "." + Guid.NewGuid().ToString("N") + ".tmp";
            try
            {
                var opts = new JsonSerializerOptions { WriteIndented = true };
                using (var fs = new FileStream(temp, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                {
                    JsonSerializer.Serialize(fs, Config, opts);
                    fs.Flush(flushToDisk: true);
                }
                File.Move(temp, ConfigFilePath, overwrite: true);
            }
            catch (Exception ex) { AppLog.Write("Pengaturan gagal disimpan", ex); }
            finally
            {
                try { if (File.Exists(temp)) File.Delete(temp); } catch { }
            }
        }

        public static string MimeByName(string name)
        {
            string ext = Path.GetExtension(name).ToLowerInvariant().TrimStart('.');
            return ext switch
            {
                "pdf" => MIME_PDF,
                "docx" or "doc" => MIME_DOCX,
                "xlsx" or "xls" => MIME_XLSX,
                "pptx" => MIME_PPTX,
                "csv" => "text/csv",
                "txt" or "md" => "text/plain",
                "jpg" or "jpeg" => "image/jpeg",
                "png" => "image/png",
                "bmp" => "image/bmp",
                _ => "application/octet-stream"
            };
        }

        public static (string Label, System.Drawing.Color Fg, System.Drawing.Color Bg) TypeBadgeOf(string mime, string name)
        {
            string n = name.ToLowerInvariant();
            if (mime == MIME_PDF || n.EndsWith(".pdf"))
                return ("PDF", Theme.RED, Theme.RED_BG);
            if (mime.Contains("word") || n.EndsWith(".doc") || n.EndsWith(".docx"))
                return ("DOCX", Theme.SKY, Theme.SKY_BG);
            if (mime.Contains("sheet") || mime.Contains("excel") || n.EndsWith(".xls") || n.EndsWith(".xlsx") || n.EndsWith(".csv"))
                return ("XLSX", Theme.TEAL, Theme.TEAL_BG);
            if (n.EndsWith(".pptx"))
                return ("PPTX", Theme.AMBER, Theme.AMBER_BG);
            if (mime.StartsWith("image/") || n.EndsWith(".jpg") || n.EndsWith(".jpeg") || n.EndsWith(".png"))
                return ("IMG", Theme.INDIGO, Theme.INDIGO_BG);
            string ext = Path.GetExtension(name).TrimStart('.').ToUpperInvariant();
            if (string.IsNullOrEmpty(ext)) ext = "FILE";
            if (ext.Length > 4) ext = ext.Substring(0, 4);
            return (ext, Theme.ACCENT_LIGHT, Theme.SURFACE2);   // Android: C.NAVY / C.TINT20 (ACCENT_LIGHT: terbaca di mode gelap)
        }

        public static string BaseName(string name)
        {
            string b = Path.GetFileNameWithoutExtension(name);
            b = Regex.Replace(b, @"[^A-Za-z0-9_\-]+", "_").Trim('_');
            return string.IsNullOrWhiteSpace(b) ? "file" : b;
        }

        /// <summary>
        /// Nama berkas usulan di dialog Simpan: spasi, huruf beraksen, dan tanda baca biasa tetap (tidak seperti
        /// <see cref="BaseName"/> untuk nama hasil olahan); hanya karakter yang dilarang Windows yang dibuang.
        /// </summary>
        public static string SuggestedName(string name)
        {
            string s = string.Concat(name.Split(Path.GetInvalidFileNameChars())).Trim().TrimEnd('.').Trim();
            return s.Length == 0 ? "dokumen" : s;
        }

        public static string NewOut(string baseName, string ext)
        {
            string stamp = DateTime.Now.ToString("yyyyMMdd_HHmmss_fff", CultureInfo.InvariantCulture);
            return Path.Combine(OutDir, $"{baseName}_{stamp}.{ext.TrimStart('.')}");
        }

        public static string NamedOut(string name, string ext)
        {
            string safe = Regex.Replace(name, @"[^\p{L}\p{N} _.\-]+", "_").Trim();
            if (string.IsNullOrWhiteSpace(safe.Trim('_', '.', '-', ' '))) safe = "dokumen";
            string cleanExt = ext.TrimStart('.');
            string candidate = Path.Combine(OutDir, $"{safe}.{cleanExt}");
            return File.Exists(candidate) ? NewOut(safe, cleanExt) : candidate;
        }

        public static string? RenameFile(string oldPath, string newName)
        {
            if (!File.Exists(oldPath)) return null;
            oldPath = Path.GetFullPath(oldPath);
            string clean = string.Join("_", newName.Split(Path.GetInvalidFileNameChars(), StringSplitOptions.RemoveEmptyEntries)).Trim(' ', '.');
            if (string.IsNullOrWhiteSpace(clean)) return null;
            string ext = Path.GetExtension(oldPath).TrimStart('.');
            string targetName = (string.IsNullOrEmpty(ext) || clean.EndsWith("." + ext, StringComparison.OrdinalIgnoreCase))
                ? clean
                : $"{clean}.{ext}";
            string newPath = Path.Combine(Path.GetDirectoryName(oldPath) ?? OutDir, targetName);
            try
            {
                if (string.Equals(oldPath, newPath, StringComparison.Ordinal)) return oldPath;
                File.Move(oldPath, newPath, false);
                Config.RecentFiles.RemoveAll(entry => string.Equals(entry.FilePath, oldPath, StringComparison.OrdinalIgnoreCase));
                if (Config.Bookmarks.RemoveWhere(path => string.Equals(path, oldPath, StringComparison.OrdinalIgnoreCase)) > 0)
                    Config.Bookmarks.Add(newPath);
                if (Config.LastJob is { } last && string.Equals(last.FilePath, oldPath, StringComparison.OrdinalIgnoreCase))
                    Config.LastJob = new LastJobEntry(last.Title, Path.GetFileName(newPath), newPath);
                AddRecent(newPath);
                return newPath;
            }
            catch
            {
                return null;
            }
        }

        public static List<FileInfo> GetOutFiles(bool includeImages = false)
        {
            try
            {
                var dir = new DirectoryInfo(OutDir);
                if (!dir.Exists) return new List<FileInfo>();
                IEnumerable<FileInfo> files = dir.EnumerateFiles().Where(file =>
                    !file.Name.Equals("privacy.html", StringComparison.OrdinalIgnoreCase) &&
                    !file.Extension.Equals(".tmp", StringComparison.OrdinalIgnoreCase));
                if (includeImages && !string.IsNullOrWhiteSpace(PicturesDir) && Directory.Exists(PicturesDir))
                    files = files.Concat(new DirectoryInfo(PicturesDir).EnumerateFiles().Where(file => MimeByName(file.Name).StartsWith("image/")));
                return files.OrderByDescending(file => file.LastWriteTimeUtc).ToList();
            }
            catch
            {
                return new List<FileInfo>();
            }
        }

        public static long GetDirectorySize(string dirPath)
        {
            try
            {
                var d = new DirectoryInfo(dirPath);
                if (!d.Exists) return 0L;
                return d.EnumerateFiles("*", SearchOption.AllDirectories).Sum(f => f.Length);
            }
            catch
            {
                return 0L;
            }
        }

        public static (long AvailableBytes, long TotalBytes) GetDeviceStorage()
        {
            try
            {
                string root = Path.GetPathRoot(OutDir) ?? "C:\\";
                var drive = new DriveInfo(root);
                return (drive.AvailableFreeSpace, drive.TotalSize);
            }
            catch (Exception ex)
            {
                // jangan menebak angka: 0 = tidak diketahui, Pengaturan menampilkan "–"
                AppLog.Write("Ukuran disk tidak bisa dibaca", ex);
                return (0, 0);
            }
        }

        public static string FmtSize(long bytes)
        {
            if (bytes < 1024) return $"{bytes} B";
            if (bytes < 1024 * 1024) return string.Format(IdCulture, "{0:F0} KB", bytes / 1024.0);
            if (bytes < 1024L * 1024 * 1024) return string.Format(IdCulture, "{0:F1} MB", bytes / 1048576.0);
            return FmtGb(bytes);
        }

        /// <summary>Angka ukuran memakai koma desimal Indonesia ("96,7 GB"), apa pun bahasa Windows-nya.</summary>
        private static readonly CultureInfo IdCulture = CultureInfo.GetCultureInfo("id-ID");

        public static string FmtGb(long bytes) => string.Format(IdCulture, "{0:F1} GB", bytes / 1073741824.0);

        public static string RelTime(long timestampMs)
        {
            if (timestampMs <= 0) return "";
            long nowMs = DateTimeOffset.UtcNow.ToUnixTimeMilliseconds();
            long diffMin = Math.Max(0, (nowMs - timestampMs) / 60000);
            long diffHour = diffMin / 60;
            var dt = DateTimeOffset.FromUnixTimeMilliseconds(timestampMs).LocalDateTime;
            var now = DateTime.Now;
            int dayDiff = (now.Date - dt.Date).Days;
            if (diffMin < 1) return "Baru saja";
            if (diffMin < 60) return $"{diffMin} menit lalu";
            if (diffHour < 24 && dayDiff == 0) return $"{diffHour} jam lalu";
            if (dayDiff == 1) return "Kemarin, " + dt.ToString("HH:mm");
            if (dayDiff >= 2 && dayDiff <= 6) return $"{dayDiff} hari lalu";
            return dt.ToString("d MMM yyyy", new CultureInfo("id-ID"));
        }

        public static void AddRecent(string filePath)
        {
            if (string.IsNullOrWhiteSpace(filePath) || !File.Exists(filePath)) return;
            string name = Path.GetFileName(filePath);
            string mime = MimeByName(name);
            long now = DateTimeOffset.UtcNow.ToUnixTimeMilliseconds();
            Config.RecentFiles.RemoveAll(r => string.Equals(r.FilePath, filePath, StringComparison.OrdinalIgnoreCase));
            Config.RecentFiles.Insert(0, new RecentEntry(filePath, name, mime, now));
            if (Config.RecentFiles.Count > 20)
                Config.RecentFiles = Config.RecentFiles.Take(20).ToList();
            SaveConfig();
        }

        public static void RemoveRecent(string filePath)
        {
            Config.RecentFiles.RemoveAll(r => string.Equals(r.FilePath, filePath, StringComparison.OrdinalIgnoreCase));
            SaveConfig();
        }

        public static bool IsPinned(string filePath) => Config.PinnedFiles.Contains(filePath, StringComparer.OrdinalIgnoreCase);

        /// <summary>Sematkan / lepas berkas dari deret "Disematkan" di Beranda. Mengembalikan status baru.</summary>
        public static bool TogglePin(string filePath)
        {
            bool on = IsPinned(filePath);
            Config.PinnedFiles.RemoveAll(p => string.Equals(p, filePath, StringComparison.OrdinalIgnoreCase));
            if (!on) Config.PinnedFiles.Insert(0, filePath);
            if (Config.PinnedFiles.Count > 24) Config.PinnedFiles.RemoveRange(24, Config.PinnedFiles.Count - 24);
            SaveConfig();
            return !on;
        }

        public static bool IsBookmarked(string filePath)
            => Config.Bookmarks.Contains(filePath, StringComparer.OrdinalIgnoreCase);

        public static void SetBookmark(string filePath, bool marked)
        {
            Config.Bookmarks.RemoveWhere(path => string.Equals(path, filePath, StringComparison.OrdinalIgnoreCase));
            if (marked) Config.Bookmarks.Add(filePath);
            SaveConfig();
        }

        public static bool ToggleBookmark(string filePath)
        {
            bool added = !IsBookmarked(filePath);
            SetBookmark(filePath, added);
            return added;
        }

        public static void LogShare(string name, string target, long sizeBytes)
        {
            long now = DateTimeOffset.UtcNow.ToUnixTimeMilliseconds();
            Config.Shares.Insert(0, new ShareEntry(name, target, sizeBytes, now));
            if (Config.Shares.Count > 10)
                Config.Shares = Config.Shares.Take(10).ToList();
            SaveConfig();
        }

        public static void SetLastJob(string title, string filePath)
        {
            Config.LastJob = new LastJobEntry(title, Path.GetFileName(filePath), filePath);
            SaveConfig();
        }

        public static string SaveToDownloads(string srcPath) => SaveCopy(srcPath);

        /// <summary>Simpan salinan berkas ke Documents\DepupOffice\Salinan.</summary>
        public static string SaveCopy(string srcPath)
        {
            string dst = UniqueCopyPath(Path.GetFileName(srcPath));
            File.Copy(srcPath, dst, overwrite: false);
            return dst;
        }

        /// <summary>Jalur bebas di Documents\DepupOffice\Salinan untuk nama berkas ini (diberi cap waktu bila sudah ada).</summary>
        public static string UniqueCopyPath(string fileName)
        {
            Directory.CreateDirectory(DownloadsDir);
            string dst = Path.Combine(DownloadsDir, fileName);
            if (File.Exists(dst))
            {
                string stamp = DateTime.Now.ToString("yyyyMMdd_HHmmss_fff", CultureInfo.InvariantCulture);
                dst = Path.Combine(DownloadsDir, $"{Path.GetFileNameWithoutExtension(fileName)}_{stamp}{Path.GetExtension(fileName)}");
            }
            return dst;
        }
    }
}
