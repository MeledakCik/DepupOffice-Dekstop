using System;
using System.Buffers.Binary;
using System.Collections.Generic;
using System.Globalization;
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

    /// <summary>PIN Brankas salah. <see cref="Wait"/> &gt; 0: percobaan berikutnya baru boleh setelah jeda itu.</summary>
    public sealed class VaultPinException : Exception
    {
        public VaultPinException(int failures, TimeSpan wait)
            : base(wait > TimeSpan.Zero
                ? $"PIN salah {failures}×. Coba lagi dalam {VaultManager.FormatWait(wait)}."
                : "PIN salah.")
        {
            Failures = failures;
            Wait = wait;
        }

        public int Failures { get; }
        public TimeSpan Wait { get; }
    }

    /// <summary>Terlalu banyak PIN salah berturut-turut: tunggu <see cref="Remaining"/> sebelum mencoba lagi.</summary>
    public sealed class VaultLockedOutException : Exception
    {
        public VaultLockedOutException(TimeSpan remaining)
            : base($"Terlalu banyak PIN salah. Coba lagi dalam {VaultManager.FormatWait(remaining)}.") { Remaining = remaining; }

        public TimeSpan Remaining { get; }
    }

    /// <summary>Keadaan Brankas di akun Windows ini (menentukan layar yang ditampilkan).</summary>
    public enum VaultState
    {
        /// <summary>Belum ada kunci dan belum ada berkas: buat PIN.</summary>
        New,
        /// <summary>vault.key versi 2: kunci hanya bisa dibuka dengan PIN (dan akun Windows ini).</summary>
        Locked,
        /// <summary>Brankas versi lama dengan PIN lama: masukkan PIN, lalu kunci ditingkatkan agar terikat PIN.</summary>
        LegacyPin,
        /// <summary>Kunci versi lama tanpa PIN di pengaturan (mis. pengaturan direset): buat PIN baru untuk kunci itu.</summary>
        LegacyNoPin,
        /// <summary>Kunci ada tetapi tidak bisa dibuka di akun ini (disalin dari PC / akun lain, atau rusak).</summary>
        Unreadable,
        /// <summary>Ada berkas .enc tetapi kuncinya tidak ada lagi.</summary>
        KeyMissing,
    }

    /// <summary>
    /// Brankas yang sedang terbuka: kunci master ada di memori selama sesi ini dan dihapus (diisi nol) saat
    /// <see cref="Dispose"/> — yaitu saat Brankas dikunci atau jendelanya ditutup.
    /// </summary>
    public sealed class VaultSession : IDisposable
    {
        private List<byte[]>? _keys;

        internal VaultSession(List<byte[]> keys, bool weakPin, bool upgraded = false)
        {
            _keys = keys;
            WeakPin = weakPin;
            Upgraded = upgraded;
        }

        /// <summary>PIN hanya angka atau kurang dari 8 karakter: mudah ditebak bila berkas kunci jatuh ke tangan orang lain.</summary>
        public bool WeakPin { get; internal set; }

        /// <summary>Brankas versi lama baru saja ditingkatkan: kuncinya kini terikat PIN.</summary>
        public bool Upgraded { get; }

        public bool IsOpen => _keys != null;

        internal IReadOnlyList<byte[]> Keys => _keys ?? throw new ObjectDisposedException(nameof(VaultSession), "Brankas sudah dikunci.");

        internal byte[] PrimaryKey => Keys[0];

        internal void ReplaceKeys(List<byte[]> keys)
        {
            var old = _keys;
            _keys = keys;
            if (old != null) foreach (var k in old) if (!keys.Contains(k)) CryptographicOperations.ZeroMemory(k);
        }

        public void Dispose()
        {
            if (_keys == null) return;
            foreach (var k in _keys) CryptographicOperations.ZeroMemory(k);
            _keys = null;
        }
    }

    /// <summary>
    /// Brankas Pribadi (port VaultActivity.kt). Berkas dienkripsi AES-256-GCM dengan kunci master acak 256-bit.
    /// <para>
    /// Kunci master disimpan di <c>vault.key</c> versi 2: dibungkus AES-256-GCM dengan kunci turunan PIN
    /// (PBKDF2-HMAC-SHA256, 600.000 iterasi, salt acak), lalu seluruhnya dilindungi lagi dengan Windows DPAPI akun ini.
    /// Jadi kunci hanya terbuka dengan PIN yang benar <i>dan</i> dari akun Windows ini. Menghapus atau mengubah
    /// pengaturan aplikasi tidak membuka Brankas, dan PIN yang terlupa tidak bisa dipulihkan oleh siapa pun.
    /// </para>
    /// <para>
    /// Brankas versi lama (kunci hanya dilindungi DPAPI, PIN sekadar hash di pengaturan) ditingkatkan otomatis saat PIN
    /// lama dimasukkan. Kunci yang ada TIDAK PERNAH ditimpa atau dibuat ulang diam-diam: bila tidak bisa dibuka, operasi
    /// berhenti dengan <see cref="VaultKeyException"/> dan semua berkas dibiarkan utuh.
    /// </para>
    /// </summary>
    public static class VaultManager
    {
        private const string KeyFileName = "vault.key";
        private static readonly byte[] KeyFileMagicV1 = "DVK1"u8.ToArray();
        private static readonly byte[] KeyFileMagicV2 = "DVK2"u8.ToArray();
        private static readonly byte[] DpapiEntropyV1 = "DepupOfficeDesktop/Brankas/kunci-master"u8.ToArray();
        private static readonly byte[] DpapiEntropyV2 = "DepupOfficeDesktop/Brankas/kunci-master/v2-pin"u8.ToArray();
        private const int NonceSize = 12;   // 96-bit GCM IV
        private const int TagSize = 16;     // 128-bit GCM auth tag
        private const int KeySize = 32;     // AES-256
        private const int SaltSize = 16;
        private const int HeaderSize = 2 + 4 + SaltSize;   // versi, kdf, iterasi, salt (juga AAD)
        private const int MaxKeys = 16;

        /// <summary>Iterasi PBKDF2-HMAC-SHA256 untuk PIN baru (rekomendasi OWASP 2023).</summary>
        public const int PinIterations = 600_000;
        public const int MinPinLength = 6;
        public const int MaxPinLength = 64;
        /// <summary>PIN salah berturut-turut yang dibiarkan tanpa jeda; setelahnya jeda 30 dtk, berlipat dua, maks. 15 menit.</summary>
        public const int FreeAttempts = 5;
        private static readonly TimeSpan MaxLockout = TimeSpan.FromMinutes(15);

        /// <summary>Hanya untuk uji: iterasi PBKDF2 untuk kunci yang ditulis (0 = <see cref="PinIterations"/>).</summary>
        internal static int IterationsOverride;
        private static int Iterations => IterationsOverride > 0 ? IterationsOverride : PinIterations;

        private static string KeyFilePath => Path.Combine(AppStorage.VaultDir, KeyFileName);

        // ================= keadaan =================

        private enum KeyFileKind { None, V1, V2, Unknown }

        private static KeyFileKind KindOf(byte[]? data)
        {
            if (data == null) return KeyFileKind.None;
            if (data.Length > 4 && data.AsSpan(0, 4).SequenceEqual(KeyFileMagicV2)) return KeyFileKind.V2;
            if (data.Length > 4 && data.AsSpan(0, 4).SequenceEqual(KeyFileMagicV1)) return KeyFileKind.V1;
            return KeyFileKind.Unknown;
        }

        private static byte[]? ReadKeyFileBytes()
        {
            try { return File.Exists(KeyFilePath) ? File.ReadAllBytes(KeyFilePath) : null; }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { return Array.Empty<byte>(); }
        }

        private static bool HasLegacyPin =>
            !string.IsNullOrEmpty(AppStorage.Config.VaultPinHash) && !string.IsNullOrEmpty(AppStorage.Config.VaultSalt);

        public static VaultState GetState()
        {
            var data = ReadKeyFileBytes();
            switch (KindOf(data))
            {
                case KeyFileKind.V2:
                    var inner = UnprotectV2(data!);
                    if (inner == null) return VaultState.Unreadable;
                    CryptographicOperations.ZeroMemory(inner);
                    return VaultState.Locked;
                case KeyFileKind.V1:
                    if (TryOpenV1(data!) is not { } v1) return VaultState.Unreadable;
                    CryptographicOperations.ZeroMemory(v1);
                    return HasLegacyPin ? VaultState.LegacyPin : VaultState.LegacyNoPin;
                case KeyFileKind.Unknown:
                    return VaultState.Unreadable;
            }
            if (HasLegacyKey)
            {
                if (TryUnwrapLegacy() is not { } legacy) return VaultState.Unreadable;
                CryptographicOperations.ZeroMemory(legacy);
                return HasLegacyPin ? VaultState.LegacyPin : VaultState.LegacyNoPin;
            }
            if (ListEncryptedFiles().Count > 0) return VaultState.KeyMissing;
            // PIN versi lama dibuat, tetapi belum pernah ada berkas (dulu kunci baru dibuat saat berkas pertama dikunci)
            return HasLegacyPin ? VaultState.LegacyPin : VaultState.New;
        }

        /// <summary>Sudah ada PIN (PIN versi baru maupun lama) — Brankas perlu dibuka, bukan dibuat.</summary>
        public static bool HasPin()
            => GetState() is VaultState.Locked or VaultState.LegacyPin;

        // ================= PIN =================

        private static string NormalizePin(string pin) => pin.Normalize(NormalizationForm.FormC);

        /// <summary>Masalah PIN baru (untuk ditampilkan), atau null bila bisa dipakai.</summary>
        public static string? NewPinProblem(string pin)
        {
            if (string.IsNullOrEmpty(pin) || pin.Length < MinPinLength) return $"PIN minimal {MinPinLength} karakter.";
            if (pin.Length > MaxPinLength) return $"PIN maksimal {MaxPinLength} karakter.";
            if (pin.Trim().Length != pin.Length) return "PIN tidak boleh diawali atau diakhiri spasi.";
            if (IsGuessable(pin)) return "PIN ini terlalu mudah ditebak (karakter sama atau berurutan). Pilih yang lain.";
            return null;
        }

        private static readonly string[] CommonPins =
        {
            "password", "katasandi", "passw0rd", "qwerty", "qwertyuiop", "asdfgh", "abc123", "abcdef", "123123", "112233",
            "121212", "123321", "654321", "696969", "159753", "147258", "indonesia", "bismillah", "iloveyou",
        };

        private static bool IsGuessable(string pin)
        {
            string p = pin.ToLowerInvariant();
            if (p.Distinct().Count() == 1) return true;
            if (CommonPins.Contains(p)) return true;
            bool asc = true, desc = true;
            for (int i = 1; i < p.Length; i++)
            {
                asc &= p[i] == p[i - 1] + 1;
                desc &= p[i] == p[i - 1] - 1;
            }
            return asc || desc;
        }

        /// <summary>PIN hanya angka atau kurang dari 8 karakter.</summary>
        public static bool IsWeakPin(string pin) => pin.Length < 8 || pin.All(char.IsDigit);

        // ================= batas percobaan =================

        public static TimeSpan LockoutRemaining()
        {
            long until = AppStorage.Config.VaultLockedUntilUtcMs;
            if (until <= 0) return TimeSpan.Zero;
            long now = DateTimeOffset.UtcNow.ToUnixTimeMilliseconds();
            if (until - now > (long)MaxLockout.TotalMilliseconds)
            {
                // jam komputer dimundurkan: jangan sampai terkunci berhari-hari
                until = now + (long)MaxLockout.TotalMilliseconds;
                AppStorage.Config.VaultLockedUntilUtcMs = until;
                AppStorage.SaveConfig();
            }
            return until > now ? TimeSpan.FromMilliseconds(until - now) : TimeSpan.Zero;
        }

        private static TimeSpan RegisterFailure()
        {
            int n = ++AppStorage.Config.VaultFailedAttempts;
            var wait = n < FreeAttempts
                ? TimeSpan.Zero
                : TimeSpan.FromSeconds(Math.Min(MaxLockout.TotalSeconds, 30 * Math.Pow(2, n - FreeAttempts)));
            AppStorage.Config.VaultLockedUntilUtcMs = wait > TimeSpan.Zero
                ? DateTimeOffset.UtcNow.ToUnixTimeMilliseconds() + (long)wait.TotalMilliseconds
                : 0;
            AppStorage.SaveConfig();
            return wait;
        }

        private static void ResetFailures()
        {
            if (AppStorage.Config.VaultFailedAttempts == 0 && AppStorage.Config.VaultLockedUntilUtcMs == 0) return;
            AppStorage.Config.VaultFailedAttempts = 0;
            AppStorage.Config.VaultLockedUntilUtcMs = 0;
            AppStorage.SaveConfig();
        }

        public static string FormatWait(TimeSpan t)
        {
            int s = Math.Max(1, (int)Math.Ceiling(t.TotalSeconds));
            return s < 60 ? $"{s} detik" : s % 60 == 0 ? $"{s / 60} menit" : $"{s / 60} menit {s % 60} detik";
        }

        // ================= membuka / membuat =================

        /// <summary>
        /// Buka Brankas dengan PIN. Brankas versi lama ditingkatkan sekaligus (kunci dibungkus PIN). PIN salah →
        /// <see cref="VaultPinException"/>; terlalu sering salah → <see cref="VaultLockedOutException"/>.
        /// </summary>
        public static VaultSession Unlock(string pin)
        {
            var wait = LockoutRemaining();
            if (wait > TimeSpan.Zero) throw new VaultLockedOutException(wait);
            pin ??= "";
            return GetState() switch
            {
                VaultState.Locked => UnlockV2(pin),
                VaultState.LegacyPin => UpgradeLegacy(pin),
                VaultState.Unreadable => throw UnreadableError(),
                VaultState.KeyMissing => throw KeyMissingError(),
                _ => throw new InvalidOperationException("Brankas belum punya PIN. Buat PIN terlebih dahulu."),
            };
        }

        private static VaultSession UnlockV2(string pin)
        {
            var data = ReadKeyFileBytes() ?? throw KeyMissingError();
            var inner = UnprotectV2(data) ?? throw KeyFileUnreadable();
            List<byte[]> keys;
            try { keys = OpenInner(inner, pin); }
            catch (CryptographicException)
            {
                var wait = RegisterFailure();
                throw new VaultPinException(AppStorage.Config.VaultFailedAttempts, wait);
            }
            finally { CryptographicOperations.ZeroMemory(inner); }
            ResetFailures();
            var session = new VaultSession(keys, IsWeakPin(pin));
            AbsorbLegacyLeftovers(session, pin);
            return session;
        }

        /// <summary>PIN versi lama (hash di pengaturan) benar → kunci lama dibungkus PIN (vault.key v2), lalu sisa lama dihapus.</summary>
        private static VaultSession UpgradeLegacy(string pin)
        {
            if (!CheckLegacyPin(pin))
            {
                var wait = RegisterFailure();
                throw new VaultPinException(AppStorage.Config.VaultFailedAttempts, wait);
            }
            ResetFailures();
            var keys = CollectOldKeys();
            if (keys.Count == 0)
            {
                if (ListEncryptedFiles().Count > 0) throw KeyMissingError();
                keys.Add(RandomNumberGenerator.GetBytes(KeySize));
            }
            WriteKeyFileV2(keys, pin);
            ForgetLegacy(keys);
            return new VaultSession(keys, IsWeakPin(pin), upgraded: true);
        }

        /// <summary>
        /// Buat PIN Brankas: Brankas baru, atau kunci lama tanpa PIN (berkasnya tetap terbuka dengan PIN baru).
        /// <paramref name="startOver"/> = pengguna sudah setuju memulai Brankas baru padahal kuncinya hilang (berkas lama
        /// dipindah ke subfolder) atau tidak terbaca di Brankas kosong (kunci itu disimpan dengan nama lain). Tidak ada yang dihapus.
        /// </summary>
        public static VaultSession CreateVault(string pin, bool startOver = false)
        {
            if (NewPinProblem(pin) is { } problem) throw new ArgumentException(problem, nameof(pin));
            var state = GetState();
            List<byte[]> keys;
            switch (state)
            {
                case VaultState.New:
                    keys = new List<byte[]> { RandomNumberGenerator.GetBytes(KeySize) };
                    break;
                case VaultState.LegacyNoPin:
                    keys = CollectOldKeys();
                    if (keys.Count == 0) throw UnreadableError();
                    break;
                case VaultState.KeyMissing when startOver:
                    SetAsideOrphanedFiles();
                    keys = new List<byte[]> { RandomNumberGenerator.GetBytes(KeySize) };
                    break;
                case VaultState.KeyMissing:
                    throw KeyMissingError();
                case VaultState.Unreadable when startOver && ListEncryptedFiles().Count == 0:
                    SetAsideUnusableKeys();
                    keys = CollectOldKeys();
                    if (keys.Count == 0) keys.Add(RandomNumberGenerator.GetBytes(KeySize));
                    break;
                case VaultState.Unreadable:
                    throw UnreadableError();
                default:
                    throw new InvalidOperationException("Brankas sudah punya PIN.");
            }
            WriteKeyFileV2(keys, pin);
            ForgetLegacy(keys);
            ResetFailures();
            return new VaultSession(keys, IsWeakPin(pin));
        }

        /// <summary>
        /// Ganti PIN. PIN sekarang harus benar (salah dihitung ke batas percobaan). Isi Brankas tidak dienkripsi ulang:
        /// kunci master yang sama dibungkus PIN baru.
        /// </summary>
        public static void ChangePin(VaultSession session, string currentPin, string newPin)
        {
            if (NewPinProblem(newPin) is { } problem) throw new ArgumentException(problem, nameof(newPin));
            if (!session.IsOpen) throw new ObjectDisposedException(nameof(VaultSession), "Brankas sudah dikunci.");
            using var check = Unlock(currentPin);
            // kunci dari berkas (sumber kebenaran), bukan dari sesi: bisa saja ada kunci lama yang baru saja ikut diserap
            var keys = check.Keys.Select(k => (byte[])k.Clone()).ToList();
            WriteKeyFileV2(keys, newPin);
            session.ReplaceKeys(keys);
            session.WeakPin = IsWeakPin(newPin);
        }

        // ================= vault.key versi 2 (PIN + DPAPI) =================

        private static byte[] DeriveKek(string pin, byte[] salt, int iterations)
            => Rfc2898DeriveBytes.Pbkdf2(Encoding.UTF8.GetBytes(NormalizePin(pin)), salt, iterations, HashAlgorithmName.SHA256, KeySize);

        /// <summary>
        /// "DVK2" + DPAPI( [versi 2][kdf 1 = PBKDF2-SHA256][iterasi u32][salt 16][nonce 12][tag 16][kunci 32×N] ),
        /// kunci master dienkripsi AES-256-GCM dengan kunci turunan PIN; 22 byte pertama jadi AAD.
        /// </summary>
        private static byte[] BuildKeyFileV2(IReadOnlyList<byte[]> keys, string pin, int iterations)
        {
            if (keys.Count is < 1 or > MaxKeys || keys.Any(k => k.Length != KeySize)) throw new ArgumentException("Kunci Brankas tidak valid.");
            byte[] header = new byte[HeaderSize];
            header[0] = 2;
            header[1] = 1;
            BinaryPrimitives.WriteUInt32LittleEndian(header.AsSpan(2), (uint)iterations);
            RandomNumberGenerator.Fill(header.AsSpan(6, SaltSize));
            byte[] nonce = RandomNumberGenerator.GetBytes(NonceSize);
            byte[] plain = keys.SelectMany(k => k).ToArray();
            byte[] cipher = new byte[plain.Length], tag = new byte[TagSize];
            byte[] kek = DeriveKek(pin, header[6..], iterations);
            try
            {
                using var gcm = new AesGcm(kek, TagSize);
                gcm.Encrypt(nonce, plain, cipher, tag, header);
            }
            finally
            {
                CryptographicOperations.ZeroMemory(kek);
                CryptographicOperations.ZeroMemory(plain);
            }
            byte[] inner = Pdf.Concat(header, nonce, tag, cipher);
            return Pdf.Concat(KeyFileMagicV2, ProtectedData.Protect(inner, DpapiEntropyV2, DataProtectionScope.CurrentUser));
        }

        /// <summary>Lapisan DPAPI vault.key v2; null bila tidak bisa dibuka di akun ini.</summary>
        private static byte[]? UnprotectV2(byte[] data)
        {
            if (KindOf(data) != KeyFileKind.V2) return null;
            try { return ProtectedData.Unprotect(data[KeyFileMagicV2.Length..], DpapiEntropyV2, DataProtectionScope.CurrentUser); }
            catch (CryptographicException) { return null; }
        }

        /// <summary>Kunci-kunci dari isi vault.key v2. PIN salah → <see cref="CryptographicException"/>.</summary>
        private static List<byte[]> OpenInner(byte[] inner, string pin)
        {
            int body = inner.Length - HeaderSize - NonceSize - TagSize;
            if (body < KeySize || body % KeySize != 0 || body / KeySize > MaxKeys || inner[0] != 2 || inner[1] != 1)
                throw new VaultKeyException("Berkas kunci Brankas (vault.key) rusak. Berkas Brankas tidak diubah.");
            uint iterations = BinaryPrimitives.ReadUInt32LittleEndian(inner.AsSpan(2));
            if (iterations is < 1_000 or > 50_000_000)
                throw new VaultKeyException("Berkas kunci Brankas (vault.key) rusak. Berkas Brankas tidak diubah.");
            byte[] kek = DeriveKek(pin, inner[6..HeaderSize], (int)iterations);
            byte[] plain = new byte[body];
            try
            {
                using var gcm = new AesGcm(kek, TagSize);
                gcm.Decrypt(inner.AsSpan(HeaderSize, NonceSize), inner.AsSpan(HeaderSize + NonceSize + TagSize),
                    inner.AsSpan(HeaderSize + NonceSize, TagSize), plain, inner.AsSpan(0, HeaderSize));
                var keys = new List<byte[]>();
                for (int i = 0; i < body; i += KeySize) keys.Add(plain[i..(i + KeySize)]);
                return keys;
            }
            finally
            {
                CryptographicOperations.ZeroMemory(kek);
                CryptographicOperations.ZeroMemory(plain);
            }
        }

        private static bool SameKeys(IReadOnlyList<byte[]> a, IReadOnlyList<byte[]> b)
            => a.Count == b.Count && a.Zip(b).All(p => CryptographicOperations.FixedTimeEquals(p.First, p.Second));

        private static bool KeyFileOpensWith(string path, string pin, IReadOnlyList<byte[]> keys)
        {
            byte[]? inner = null;
            try
            {
                inner = UnprotectV2(File.ReadAllBytes(path));
                if (inner == null) return false;
                var back = OpenInner(inner, pin);
                bool same = SameKeys(back, keys);
                foreach (var k in back) CryptographicOperations.ZeroMemory(k);
                return same;
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or CryptographicException or VaultKeyException)
            {
                return false;
            }
            finally { if (inner != null) CryptographicOperations.ZeroMemory(inner); }
        }

        /// <summary>
        /// Tulis vault.key v2 lewat berkas sementara yang dibuka ulang dulu dengan PIN yang sama. Kunci lama hanya diganti
        /// setelah salinan barunya terbukti bisa dibuka; bila penggantian gagal, kunci lama dikembalikan.
        /// </summary>
        private static void WriteKeyFileV2(IReadOnlyList<byte[]> keys, string pin)
        {
            string path = KeyFilePath;
            Directory.CreateDirectory(Path.GetDirectoryName(path)!);
            string temp = path + "." + Guid.NewGuid().ToString("N") + ".tmp";
            string backup = path + "." + Guid.NewGuid().ToString("N") + ".lama";
            bool keepBackup = false;
            try
            {
                byte[] blob = BuildKeyFileV2(keys, pin, Iterations);
                using (var fs = new FileStream(temp, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                {
                    fs.Write(blob);
                    fs.Flush(flushToDisk: true);
                }
                if (!KeyFileOpensWith(temp, pin, keys))
                    throw new VaultKeyException("Kunci Brankas tidak bisa disimpan dengan aman di komputer ini. Tidak ada berkas yang diubah.");

                bool hadOld = File.Exists(path);
                if (hadOld) File.Replace(temp, path, backup, ignoreMetadataErrors: true);
                else File.Move(temp, path, overwrite: false);

                // isi yang sama dengan salinan yang sudah terbukti terbuka (tanpa menurunkan kunci PIN sekali lagi)
                if (SameBytes(path, blob)) return;
                // berkas pengganti ternyata tidak terbaca: kembalikan kunci lama, jangan sampai Brankas terkunci selamanya
                if (hadOld)
                {
                    try { File.Copy(backup, path, overwrite: true); }
                    catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { keepBackup = true; }
                }
                else try { File.Delete(path); } catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { }
                throw new VaultKeyException("Kunci Brankas tidak bisa disimpan dengan aman di komputer ini. Tidak ada berkas yang diubah.");
            }
            finally
            {
                try { if (File.Exists(temp)) File.Delete(temp); } catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { }
                if (!keepBackup) Shred(backup);
            }
        }

        private static bool SameBytes(string path, byte[] expected)
        {
            try { return File.ReadAllBytes(path).AsSpan().SequenceEqual(expected); }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { return false; }
        }

        /// <summary>Timpa isi berkas dengan nol lalu hapus (salinan kunci lama tidak dibiarkan utuh di disk).</summary>
        private static void Shred(string path)
        {
            try
            {
                if (!File.Exists(path)) return;
                long len = new FileInfo(path).Length;
                using (var fs = new FileStream(path, FileMode.Open, FileAccess.Write, FileShare.None))
                {
                    fs.Write(new byte[len]);
                    fs.Flush(flushToDisk: true);
                }
                File.Delete(path);
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { }
        }

        // ================= kunci versi lama =================
        // v2.2 – v4.4: kunci master dibungkus kunci turunan "pengguna@komputer" di konfigurasi
        //              (AppConfigData.VaultMasterKeyProtectedBase64), PIN = SHA-256(salt + PIN) di konfigurasi.
        // v4.4.3:      kunci master di vault.key "DVK1" (DPAPI saja), PIN tetap hash di konfigurasi.
        // Keduanya bisa dibuka tanpa PIN oleh program apa pun di akun ini, jadi ditingkatkan ke v2 saat PIN dimasukkan.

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
                if (blob.Length != NonceSize + TagSize + KeySize) return null;
                byte[] key = new byte[KeySize];
                using var gcm = new AesGcm(LegacyBindingKey(), TagSize);
                gcm.Decrypt(blob.AsSpan(0, NonceSize), blob.AsSpan(NonceSize + TagSize, KeySize), blob.AsSpan(NonceSize, TagSize), key);
                return key;
            }
            catch (Exception ex) when (ex is FormatException or CryptographicException)
            {
                return null;
            }
        }

        /// <summary>vault.key "DVK1" (DPAPI saja); null bila tidak bisa dibuka di akun ini.</summary>
        private static byte[]? TryOpenV1(byte[] data)
        {
            if (KindOf(data) != KeyFileKind.V1) return null;
            try
            {
                byte[] key = ProtectedData.Unprotect(data[KeyFileMagicV1.Length..], DpapiEntropyV1, DataProtectionScope.CurrentUser);
                return key.Length == KeySize ? key : null;
            }
            catch (CryptographicException) { return null; }
        }

        /// <summary>Kunci lama yang bisa dibuka di akun ini: vault.key DVK1 lebih dulu, lalu kunci di konfigurasi (bila berbeda).</summary>
        private static List<byte[]> CollectOldKeys()
        {
            var keys = new List<byte[]>();
            if (ReadKeyFileBytes() is { } data && TryOpenV1(data) is { } v1) keys.Add(v1);
            if (TryUnwrapLegacy() is { } legacy)
            {
                if (keys.Any(k => CryptographicOperations.FixedTimeEquals(k, legacy))) CryptographicOperations.ZeroMemory(legacy);
                else keys.Add(legacy);
            }
            return keys;
        }

        private static bool CheckLegacyPin(string pin)
        {
            string? salt = AppStorage.Config.VaultSalt, hash = AppStorage.Config.VaultPinHash;
            if (string.IsNullOrEmpty(salt) || string.IsNullOrEmpty(hash)) return false;
            byte[] expected;
            try { expected = Convert.FromHexString(hash); }
            catch (FormatException) { return false; }
            foreach (string candidate in new[] { pin, pin.Trim() }.Distinct())
            {
                byte[] actual = SHA256.HashData(Encoding.UTF8.GetBytes(salt + candidate));
                if (CryptographicOperations.FixedTimeEquals(actual, expected)) return true;
            }
            return false;
        }

        /// <summary>Hapus PIN lama dan kunci lama dari konfigurasi — kunci lama hanya bila sudah ikut tersimpan di vault.key v2.</summary>
        private static void ForgetLegacy(IReadOnlyList<byte[]> savedKeys)
        {
            bool changed = false;
            if (AppStorage.Config.VaultPinHash != null || AppStorage.Config.VaultSalt != null)
            {
                AppStorage.Config.VaultPinHash = null;
                AppStorage.Config.VaultSalt = null;
                changed = true;
            }
            if (TryUnwrapLegacy() is { } legacy)
            {
                if (savedKeys.Any(k => CryptographicOperations.FixedTimeEquals(k, legacy)))
                {
                    AppStorage.Config.VaultMasterKeyProtectedBase64 = null;
                    changed = true;
                }
                CryptographicOperations.ZeroMemory(legacy);
            }
            if (changed) AppStorage.SaveConfig();
        }

        /// <summary>
        /// Sisa versi lama di konfigurasi setelah vault.key v2 ada (mis. penyimpanan pengaturan sempat gagal): kunci lama
        /// yang berbeda ikut dibungkus PIN, lalu semuanya dihapus dari konfigurasi.
        /// </summary>
        private static void AbsorbLegacyLeftovers(VaultSession session, string pin)
        {
            if (TryUnwrapLegacy() is { } legacy)
            {
                if (!session.Keys.Any(k => CryptographicOperations.FixedTimeEquals(k, legacy)) && session.Keys.Count < MaxKeys)
                {
                    var keys = session.Keys.Select(k => (byte[])k.Clone()).Append(legacy).ToList();
                    try
                    {
                        WriteKeyFileV2(keys, pin);
                        session.ReplaceKeys(keys);
                    }
                    catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or CryptographicException or VaultKeyException)
                    {
                        foreach (var k in keys) CryptographicOperations.ZeroMemory(k);
                        return;   // dicoba lagi saat dibuka berikutnya; kunci lama tetap di konfigurasi
                    }
                }
                else CryptographicOperations.ZeroMemory(legacy);
            }
            ForgetLegacy(session.Keys);
        }

        // ================= kunci yang tidak bisa dipakai =================

        private static VaultKeyException KeyFileUnreadable() => new(
            "Kunci Brankas tidak bisa dibuka dengan akun Windows ini (misalnya folder Brankas disalin dari PC atau akun lain). " +
            "Berkas Brankas dan kuncinya tidak diubah. Buka Brankas dari akun Windows asalnya untuk mengekspor berkas.");

        private static VaultKeyException LegacyUnreadable() => new(
            "Kunci Brankas versi lama terikat ke nama pengguna dan nama komputer saat Brankas dibuat. Salah satunya tampaknya " +
            "sudah berubah, jadi kunci tidak bisa dibuka. Berkas Brankas dan kuncinya tidak diubah; mengembalikan nama itu " +
            "seperti semula akan membukanya lagi.");

        private static VaultKeyException UnreadableError() => File.Exists(KeyFilePath) ? KeyFileUnreadable() : LegacyUnreadable();

        private static VaultKeyException KeyMissingError() => new(
            $"Kunci Brankas (vault.key) tidak ditemukan, jadi {ListEncryptedFiles().Count} berkas di Brankas tidak bisa dibuka. " +
            $"Bila Anda punya cadangan vault.key, kembalikan ke folder {AppStorage.VaultDir} lalu buka Brankas lagi.");

        /// <summary>
        /// Brankas kosong, tapi kuncinya tidak bisa dibuka di akun ini: simpan kunci itu di samping dengan nama lain (tidak
        /// dihapus, bisa dipakai lagi di akun asalnya) agar Brankas bisa dipakai dengan kunci baru.
        /// </summary>
        private static void SetAsideUnusableKeys()
        {
            string stamp = DateTime.Now.ToString("yyyyMMdd-HHmmss", CultureInfo.InvariantCulture);
            var data = ReadKeyFileBytes();
            bool usable = KindOf(data) switch
            {
                KeyFileKind.V2 => UnprotectV2(data!) is { } inner && Zeroed(inner),
                KeyFileKind.V1 => TryOpenV1(data!) is { } v1 && Zeroed(v1),
                _ => false,
            };
            if (data != null && !usable)
                File.Move(KeyFilePath, $"{KeyFilePath}.tidak-terbaca-{stamp}", overwrite: false);
            if (HasLegacyKey && TryUnwrapLegacy() == null)
            {
                Directory.CreateDirectory(AppStorage.VaultDir);
                File.WriteAllText(Path.Combine(AppStorage.VaultDir, $"kunci-lama.tidak-terbaca-{stamp}.txt"), AppStorage.Config.VaultMasterKeyProtectedBase64);
                AppStorage.Config.VaultMasterKeyProtectedBase64 = null;
                AppStorage.SaveConfig();
            }
        }

        private static bool Zeroed(byte[] secret)
        {
            CryptographicOperations.ZeroMemory(secret);
            return true;
        }

        /// <summary>Kunci hilang: berkas .enc lama dipindah ke subfolder (tidak dihapus) sebelum Brankas baru dibuat.</summary>
        private static void SetAsideOrphanedFiles()
        {
            var files = ListEncryptedFiles();
            if (files.Count == 0) return;
            string dir = Path.Combine(AppStorage.VaultDir, "tanpa-kunci-" + DateTime.Now.ToString("yyyyMMdd-HHmmss", CultureInfo.InvariantCulture));
            Directory.CreateDirectory(dir);
            foreach (var f in files) File.Move(f.FullName, Path.Combine(dir, f.Name), overwrite: false);
        }

        /// <summary>Subfolder berisi berkas lama yang kuncinya hilang (dibuat oleh <see cref="CreateVault"/>), terbaru dulu.</summary>
        public static string? OrphanedFilesFolder()
        {
            var d = new DirectoryInfo(AppStorage.VaultDir);
            return d.Exists ? d.GetDirectories("tanpa-kunci-*").OrderByDescending(x => x.Name).FirstOrDefault()?.FullName : null;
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
        /// Enkripsi salinan berkas ke Brankas yang sedang terbuka. Salinan ditulis ke berkas sementara, didekripsi ulang dan
        /// dibandingkan dengan aslinya, baru diberi nama .enc — jadi jalur yang dikembalikan selalu berkas yang sudah
        /// terbukti bisa dibuka. Berkas asli tidak disentuh.
        /// </summary>
        public static string EncryptFile(VaultSession session, string sourceFilePath)
        {
            byte[] key = session.PrimaryKey;
            string origName = Path.GetFileName(sourceFilePath).Replace("/", "_").Replace("\\", "_");
            string dstPath = Path.Combine(AppStorage.VaultDir, $"{origName}.enc");
            if (File.Exists(dstPath))
                dstPath = Path.Combine(AppStorage.VaultDir, $"{DateTimeOffset.UtcNow.ToUnixTimeMilliseconds()}_{origName}.enc");

            byte[] plain = File.ReadAllBytes(sourceFilePath);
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
                byte[] back = DecryptBytes(File.ReadAllBytes(temp), new[] { key });
                bool same = back.AsSpan().SequenceEqual(plain);
                CryptographicOperations.ZeroMemory(back);
                if (!same) throw new CryptographicException("Salinan terenkripsi tidak sama dengan berkas asli.");
                File.Move(temp, dstPath, overwrite: false);
            }
            finally
            {
                CryptographicOperations.ZeroMemory(plain);
                try { if (File.Exists(temp)) File.Delete(temp); } catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { }
            }
            return dstPath;
        }

        public static void DecryptFile(VaultSession session, string encFilePath, string outFilePath)
        {
            byte[] plain = DecryptBytes(File.ReadAllBytes(encFilePath), session.Keys);
            try
            {
                Directory.CreateDirectory(Path.GetDirectoryName(outFilePath) ?? AppStorage.AppDataDir);
                File.WriteAllBytes(outFilePath, plain);
            }
            finally { CryptographicOperations.ZeroMemory(plain); }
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
