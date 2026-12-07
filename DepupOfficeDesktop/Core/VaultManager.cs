using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Security.Cryptography;
using System.Text;

namespace DepupOfficeDesktop.Core
{
    /// <summary>Kunci Brankas tidak tersedia di akun / PC ini. Berkas Brankas dan kuncinya dibiarkan apa adanya.</summary>
    public sealed class VaultKeyException : Exception
    {
        public VaultKeyException(string message) : base(message) { }
    }

    /// <summary>
    /// Porting dari Vault (VaultActivity.kt):
    /// berkas dienkripsi AES-256-GCM dengan kunci master acak 256-bit. Kunci master dilindungi Windows DPAPI
    /// (ProtectedData, cakupan pengguna saat ini) dan disimpan di <c>vault.key</c> di folder brankas, sehingga hanya
    /// akun Windows ini yang bisa membukanya. UI dikunci dengan PIN 4-6 digit yang di-hash SHA-256 + salt.
    /// Kunci yang sudah ada TIDAK PERNAH ditimpa atau dibuat ulang diam-diam: bila tidak bisa dibuka, operasi berhenti
    /// dengan <see cref="VaultKeyException"/> dan semua berkas dibiarkan utuh.
    /// </summary>
    public static class VaultManager
    {
        private const string KeyFileName = "vault.key";
        private static readonly byte[] KeyFileMagic = "DVK1"u8.ToArray();
        private static readonly byte[] DpapiEntropy = "DepupOfficeDesktop/Brankas/kunci-master"u8.ToArray();
        private const int NonceSize = 12;   // 96-bit GCM IV
        private const int TagSize = 16;     // 128-bit GCM auth tag

        private static string KeyFilePath => Path.Combine(AppStorage.VaultDir, KeyFileName);

        // ================= kunci versi lama (v2.2 – v4.4) =================
        // Dulu kunci master dibungkus kunci turunan "pengguna@komputer" dan disimpan di konfigurasi
        // (AppConfigData.VaultMasterKeyProtectedBase64). Siapa pun yang tahu kedua nama itu bisa membukanya, jadi kunci
        // ini dipindahkan ke DPAPI saat Brankas dipakai, lalu dihapus dari konfigurasi setelah salinannya terbukti aman.

        private static byte[] LegacyBindingKey()
        {
            string id = $"{Environment.UserName}@{Environment.MachineName}::DepupOfficeVault_v2.2.0";
            byte[] salt = SHA256.HashData(Encoding.UTF8.GetBytes("DepupOffice_LocalKeyStore_Salt"));
            return Rfc2898DeriveBytes.Pbkdf2(Encoding.UTF8.GetBytes(id), salt, 10000, HashAlgorithmName.SHA256, 32);
        }

        private static bool HasLegacyKey => !string.IsNullOrEmpty(AppStorage.Config.VaultMasterKeyProtectedBase64);

        /// <summary>Kunci lama dari konfigurasi; null bila tidak ada atau tidak bisa dibuka (mis. nama pengguna / komputer berubah).</summary>
        private static byte[]? TryUnwrapLegacy()
        {
            string? stored = AppStorage.Config.VaultMasterKeyProtectedBase64;
            if (string.IsNullOrEmpty(stored)) return null;
            try
            {
                byte[] blob = Convert.FromBase64String(stored);
                if (blob.Length != NonceSize + TagSize + 32) return null;
                byte[] key = new byte[32];
                using var gcm = new AesGcm(LegacyBindingKey(), TagSize);
                gcm.Decrypt(blob.AsSpan(0, NonceSize), blob.AsSpan(NonceSize + TagSize, 32), blob.AsSpan(NonceSize, TagSize), key);
                return key;
            }
            catch (Exception ex) when (ex is FormatException or CryptographicException)
            {
                return null;
            }
        }

        /// <summary>Hapus kunci lama dari konfigurasi HANYA bila isinya sama persis dengan kunci yang sudah aman di vault.key.</summary>
        private static void ForgetLegacyIfMigrated(byte[] key)
        {
            if (TryUnwrapLegacy() is not { } legacy || !CryptographicOperations.FixedTimeEquals(legacy, key)) return;
            AppStorage.Config.VaultMasterKeyProtectedBase64 = null;
            AppStorage.SaveConfig();
        }

        /// <summary>
        /// Pindahkan kunci lama ke vault.key (DPAPI) bila bisa. Aman dipanggil kapan saja: bila gagal, kunci lama tetap
        /// di konfigurasi dan dicoba lagi lain kali; kunci yang belum terbukti tersalin tidak pernah dihapus.
        /// </summary>
        public static void MigrateLegacyKey()
        {
            if (!HasLegacyKey) return;
            if (File.Exists(KeyFilePath))
            {
                if (TryReadKeyFile(KeyFilePath) is { } current) ForgetLegacyIfMigrated(current);
                return;
            }
            if (TryUnwrapLegacy() is not { } legacy) return;
            try
            {
                WriteKeyFile(KeyFilePath, legacy);
                ForgetLegacyIfMigrated(legacy);
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or CryptographicException or VaultKeyException)
            {
                // tetap memakai kunci lama; migrasi dicoba lagi saat Brankas dipakai berikutnya
            }
        }

        // ================= vault.key (DPAPI) =================

        private static byte[]? TryReadKeyFile(string path)
        {
            try
            {
                byte[] data = File.ReadAllBytes(path);
                if (data.Length <= KeyFileMagic.Length || !data.AsSpan(0, KeyFileMagic.Length).SequenceEqual(KeyFileMagic)) return null;
                byte[] key = ProtectedData.Unprotect(data[KeyFileMagic.Length..], DpapiEntropy, DataProtectionScope.CurrentUser);
                return key.Length == 32 ? key : null;
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or CryptographicException)
            {
                return null;
            }
        }

        /// <summary>Tulis vault.key baru (tidak pernah menimpa yang sudah ada), lalu baca balik untuk memastikan bisa dibuka.</summary>
        private static void WriteKeyFile(string path, byte[] key)
        {
            Directory.CreateDirectory(Path.GetDirectoryName(path)!);
            byte[] blob = ProtectedData.Protect(key, DpapiEntropy, DataProtectionScope.CurrentUser);
            string temp = path + "." + Guid.NewGuid().ToString("N") + ".tmp";
            bool created = false;
            try
            {
                using (var fs = new FileStream(temp, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                {
                    fs.Write(KeyFileMagic);
                    fs.Write(blob);
                    fs.Flush(flushToDisk: true);
                }
                File.Move(temp, path, overwrite: false);
                created = true;
            }
            finally
            {
                try { if (File.Exists(temp)) File.Delete(temp); } catch { }
            }

            if (TryReadKeyFile(path) is { } back && CryptographicOperations.FixedTimeEquals(back, key)) return;
            // berkas yang baru saja kita tulis sendiri ternyata tidak bisa dibuka: buang, agar tidak mengunci Brankas selamanya
            if (created) try { File.Delete(path); } catch { }
            throw new VaultKeyException("Kunci Brankas tidak bisa disimpan dengan aman di komputer ini. Tidak ada berkas yang diubah.");
        }

        private static VaultKeyException KeyFileUnreadable() => new(
            "Kunci Brankas tidak bisa dibuka dengan akun Windows ini (misalnya folder Brankas disalin dari PC atau akun lain). " +
            "Berkas Brankas dan kuncinya tidak diubah. Buka Brankas dari akun Windows asalnya untuk mengekspor berkas.");

        private static VaultKeyException LegacyUnreadable() => new(
            "Kunci Brankas versi lama terikat ke nama pengguna dan nama komputer saat Brankas dibuat. Salah satunya tampaknya " +
            "sudah berubah, jadi kunci tidak bisa dibuka. Berkas Brankas dan kuncinya tidak diubah; mengembalikan nama itu " +
            "seperti semula akan membukanya lagi.");

        /// <summary>
        /// Kunci untuk MENGENKRIPSI berkas baru: vault.key → kunci lama (lalu dipindahkan ke DPAPI) → kunci baru, yang hanya
        /// dibuat bila belum ada kunci yang bisa dipakai dan baru dipakai setelah tersimpan &amp; terverifikasi.
        /// Kunci yang ada tapi tidak bisa dibuka tidak pernah ditimpa: bila Brankas sudah berisi berkas, operasi berhenti.
        /// </summary>
        private static byte[] GetEncryptionKey()
        {
            MigrateLegacyKey();
            string path = KeyFilePath;
            bool hasKeyFile = File.Exists(path);
            if (hasKeyFile && TryReadKeyFile(path) is { } current) return current;
            if (!hasKeyFile && TryUnwrapLegacy() is { } legacy) return legacy;   // migrasi gagal: tetap pakai kunci lama

            if (hasKeyFile || HasLegacyKey)
            {
                // ada kunci yang tidak bisa dibuka di akun ini
                if (ListEncryptedFiles().Count > 0) throw hasKeyFile ? KeyFileUnreadable() : LegacyUnreadable();
                SetAsideUnusableKeys();
                MigrateLegacyKey();   // kunci lama yang masih bisa dibuka dipakai lagi sebagai vault.key
                if (File.Exists(path)) return TryReadKeyFile(path) ?? throw KeyFileUnreadable();
            }

            byte[] fresh = RandomNumberGenerator.GetBytes(32);   // 256-bit AES key
            WriteKeyFile(path, fresh);
            return fresh;
        }

        /// <summary>
        /// Brankas kosong, tapi kuncinya tidak bisa dibuka di akun ini: simpan kunci itu di samping dengan nama lain (tidak
        /// dihapus, bisa dipakai lagi di akun asalnya) agar Brankas bisa dipakai dengan kunci baru.
        /// </summary>
        private static void SetAsideUnusableKeys()
        {
            string stamp = DateTime.Now.ToString("yyyyMMdd-HHmmss");
            if (File.Exists(KeyFilePath) && TryReadKeyFile(KeyFilePath) == null)
                File.Move(KeyFilePath, $"{KeyFilePath}.tidak-terbaca-{stamp}", overwrite: false);
            if (HasLegacyKey && TryUnwrapLegacy() == null)
            {
                Directory.CreateDirectory(AppStorage.VaultDir);
                File.WriteAllText(Path.Combine(AppStorage.VaultDir, $"kunci-lama.tidak-terbaca-{stamp}.txt"), AppStorage.Config.VaultMasterKeyProtectedBase64);
                AppStorage.Config.VaultMasterKeyProtectedBase64 = null;
                AppStorage.SaveConfig();
            }
        }

        /// <summary>Semua kunci yang bisa dibuka di akun ini untuk MEMBACA berkas (kunci utama lebih dulu).</summary>
        private static List<byte[]> DecryptionKeys()
        {
            MigrateLegacyKey();
            var keys = new List<byte[]>();
            string path = KeyFilePath;
            if (File.Exists(path) && TryReadKeyFile(path) is { } current) keys.Add(current);
            if (TryUnwrapLegacy() is { } legacy && !keys.Any(k => CryptographicOperations.FixedTimeEquals(k, legacy))) keys.Add(legacy);
            if (keys.Count > 0) return keys;
            if (File.Exists(path)) throw KeyFileUnreadable();
            if (HasLegacyKey) throw LegacyUnreadable();
            throw new VaultKeyException("Kunci Brankas tidak ditemukan di komputer ini, jadi berkas ini tidak bisa dibuka. Berkas tidak diubah.");
        }

        // ================= PIN (kunci layar Brankas) =================

        private static string Hex(byte[] bytes)
            => string.Concat(bytes.Select(b => b.ToString("x2")));

        private static string HashPin(string salt, string pin)
        {
            byte[] input = Encoding.UTF8.GetBytes(salt + pin);
            byte[] digest = SHA256.HashData(input);
            return Hex(digest);
        }

        public static bool HasPin()
            => !string.IsNullOrEmpty(AppStorage.Config.VaultPinHash);

        public static void SetPin(string pin)
        {
            byte[] saltBytes = new byte[16];
            RandomNumberGenerator.Fill(saltBytes);
            string salt = Hex(saltBytes);
            AppStorage.Config.VaultSalt = salt;
            AppStorage.Config.VaultPinHash = HashPin(salt, pin);
            AppStorage.SaveConfig();
        }

        public static bool CheckPin(string pin)
        {
            string? salt = AppStorage.Config.VaultSalt;
            string? hash = AppStorage.Config.VaultPinHash;
            if (string.IsNullOrEmpty(salt) || string.IsNullOrEmpty(hash)) return false;
            return string.Equals(HashPin(salt, pin), hash, StringComparison.OrdinalIgnoreCase);
        }

        // ================= berkas =================

        public static List<FileInfo> ListEncryptedFiles()
        {
            var d = new DirectoryInfo(AppStorage.VaultDir);
            if (!d.Exists) return new List<FileInfo>();
            return d.GetFiles("*.enc").OrderByDescending(f => f.LastWriteTimeUtc).ToList();
        }

        public static string DisplayName(FileInfo f)
            => f.Name.EndsWith(".enc", StringComparison.OrdinalIgnoreCase)
                ? f.Name.Substring(0, f.Name.Length - 4)
                : f.Name;

        /// <summary>
        /// Enkripsi salinan berkas ke Brankas. Salinan ditulis ke berkas sementara, didekripsi ulang dan dibandingkan dengan
        /// aslinya, baru diberi nama .enc — jadi jalur yang dikembalikan selalu berkas yang sudah terbukti bisa dibuka.
        /// Berkas asli tidak disentuh.
        /// </summary>
        public static string EncryptFile(string sourceFilePath)
        {
            string origName = Path.GetFileName(sourceFilePath).Replace("/", "_").Replace("\\", "_");
            string dstPath = Path.Combine(AppStorage.VaultDir, $"{origName}.enc");
            if (File.Exists(dstPath))
                dstPath = Path.Combine(AppStorage.VaultDir, $"{DateTimeOffset.UtcNow.ToUnixTimeMilliseconds()}_{origName}.enc");

            byte[] plain = File.ReadAllBytes(sourceFilePath);
            byte[] key = GetEncryptionKey();
            byte[] nonce = RandomNumberGenerator.GetBytes(NonceSize);
            byte[] cipher = new byte[plain.Length];
            byte[] tag = new byte[TagSize];
            using (var aesGcm = new AesGcm(key, TagSize))
                aesGcm.Encrypt(nonce, plain, cipher, tag);

            Directory.CreateDirectory(AppStorage.VaultDir);
            string temp = dstPath + "." + Guid.NewGuid().ToString("N") + ".tmp";
            try
            {
                using (var fs = new FileStream(temp, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                {
                    fs.WriteByte(NonceSize);
                    fs.Write(nonce);
                    fs.Write(tag);
                    fs.Write(cipher);
                    fs.Flush(flushToDisk: true);
                }
                if (!DecryptBytes(File.ReadAllBytes(temp), new[] { key }).AsSpan().SequenceEqual(plain))
                    throw new CryptographicException("Salinan terenkripsi tidak sama dengan berkas asli.");
                File.Move(temp, dstPath, overwrite: false);
            }
            finally
            {
                try { if (File.Exists(temp)) File.Delete(temp); } catch { }
            }
            return dstPath;
        }

        public static void DecryptFile(string encFilePath, string outFilePath)
        {
            byte[] plain = DecryptBytes(File.ReadAllBytes(encFilePath), DecryptionKeys());
            Directory.CreateDirectory(Path.GetDirectoryName(outFilePath) ?? AppStorage.AppDataDir);
            File.WriteAllBytes(outFilePath, plain);
        }

        /// <summary>Format .enc: [panjang IV (12)] [IV] [tag 16 byte] [isi terenkripsi].</summary>
        private static byte[] DecryptBytes(byte[] data, IReadOnlyList<byte[]> keys)
        {
            if (data.Length < 1 + NonceSize + TagSize || data[0] != NonceSize)
                throw new InvalidDataException("Format berkas Brankas tidak valid.");
            var nonce = data.AsSpan(1, NonceSize);
            var tag = data.AsSpan(1 + NonceSize, TagSize);
            var cipher = data.AsSpan(1 + NonceSize + TagSize);
            byte[] plain = new byte[cipher.Length];
            foreach (var key in keys)
            {
                try
                {
                    using var aesGcm = new AesGcm(key, TagSize);
                    aesGcm.Decrypt(nonce, cipher, tag, plain);
                    return plain;
                }
                catch (CryptographicException)
                {
                    // kunci lain / berkas rusak: coba kunci berikutnya
                }
            }
            throw new InvalidDataException(
                "Berkas Brankas ini tidak bisa dibuka: berkasnya rusak atau dienkripsi dengan kunci lain (misalnya dari PC atau akun Windows lain).");
        }
    }
}
