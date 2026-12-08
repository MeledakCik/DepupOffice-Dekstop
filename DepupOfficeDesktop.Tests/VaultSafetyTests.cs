using System.Buffers.Binary;
using System.Security.Cryptography;
using System.Text;
using DepupOfficeDesktop.Core;
using Xunit;

namespace DepupOfficeDesktop.Tests;

/// <summary>
/// Kunci Brankas: dibungkus PIN (PBKDF2) dan DPAPI di vault.key v2, jadi menghapus pengaturan tidak membuka Brankas;
/// Brankas versi lama ditingkatkan tanpa kehilangan berkas; kunci yang tidak bisa dibuka TIDAK PERNAH ditimpa; PIN salah
/// berturut-turut memberi jeda yang makin panjang.
/// </summary>
[Collection(StorageCollection.Name)]
public sealed class VaultSafetyTests : IDisposable
{
    private readonly TestStorage _t = new();

    public VaultSafetyTests() => VaultManager.IterationsOverride = 2_000;   // cepat; uji 600 ribu iterasi ada di bawah

    public void Dispose()
    {
        VaultManager.IterationsOverride = 0;
        _t.Dispose();
    }

    private const string Pin = "Kucing7Belang";
    private static string KeyFile => Path.Combine(AppStorage.VaultDir, "vault.key");
    private static string ConfigFile => Path.Combine(AppStorage.AppDataDir, "depup_config.json");
    private static readonly byte[] DpapiEntropyV1 = "DepupOfficeDesktop/Brankas/kunci-master"u8.ToArray();
    private static readonly byte[] DpapiEntropyV2 = "DepupOfficeDesktop/Brankas/kunci-master/v2-pin"u8.ToArray();

    /// <summary>Bungkus kunci persis seperti VaultManager versi lama (sebelum DPAPI).</summary>
    private static string LegacyWrap(byte[] key, string user, string machine)
    {
        string id = $"{user}@{machine}::DepupOfficeVault_v2.2.0";
        byte[] salt = SHA256.HashData(Encoding.UTF8.GetBytes("DepupOffice_LocalKeyStore_Salt"));
        byte[] wrapKey = Rfc2898DeriveBytes.Pbkdf2(Encoding.UTF8.GetBytes(id), salt, 10000, HashAlgorithmName.SHA256, 32);
        byte[] nonce = RandomNumberGenerator.GetBytes(12), cipher = new byte[32], tag = new byte[16];
        using (var gcm = new AesGcm(wrapKey, 16)) gcm.Encrypt(nonce, key, cipher, tag);
        return Convert.ToBase64String(nonce.Concat(tag).Concat(cipher).ToArray());
    }

    /// <summary>vault.key "DVK1" versi 4.4.3 (DPAPI saja, PIN hanya hash di pengaturan).</summary>
    private static void WriteV1KeyFile(byte[] key)
    {
        Directory.CreateDirectory(AppStorage.VaultDir);
        File.WriteAllBytes(KeyFile, "DVK1"u8.ToArray().Concat(ProtectedData.Protect(key, DpapiEntropyV1, DataProtectionScope.CurrentUser)).ToArray());
    }

    /// <summary>PIN versi lama: SHA-256(salt + PIN) di pengaturan.</summary>
    private static void SetLegacyPin(string pin)
    {
        string salt = Convert.ToHexString(RandomNumberGenerator.GetBytes(16));
        AppStorage.Config.VaultSalt = salt;
        AppStorage.Config.VaultPinHash = Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(salt + pin)));
        AppStorage.SaveConfig();
    }

    /// <summary>Berkas .enc dengan format yang sama seperti versi lama: [12][nonce][tag 16][isi].</summary>
    private static string LegacyEncFile(byte[] key, string name, string text)
    {
        byte[] plain = Encoding.UTF8.GetBytes(text), nonce = RandomNumberGenerator.GetBytes(12), cipher = new byte[plain.Length], tag = new byte[16];
        using (var gcm = new AesGcm(key, 16)) gcm.Encrypt(nonce, plain, cipher, tag);
        Directory.CreateDirectory(AppStorage.VaultDir);
        string path = Path.Combine(AppStorage.VaultDir, name + ".enc");
        File.WriteAllBytes(path, new byte[] { 12 }.Concat(nonce).Concat(tag).Concat(cipher).ToArray());
        return path;
    }

    private string Secret(string name, string text)
    {
        string p = _t.F(name);
        File.WriteAllText(p, text);
        return p;
    }

    private string Decrypt(VaultSession s, string enc)
    {
        string back = _t.F(Guid.NewGuid().ToString("N") + ".txt");
        VaultManager.DecryptFile(s, enc, back);
        return File.ReadAllText(back);
    }

    /// <summary>Isi vault.key v2 setelah lapisan DPAPI dibuka (bisa di akun yang sama).</summary>
    private static byte[] InnerKeyBlob()
    {
        byte[] stored = File.ReadAllBytes(KeyFile);
        Assert.Equal("DVK2"u8.ToArray(), stored[..4]);
        return ProtectedData.Unprotect(stored[4..], DpapiEntropyV2, DataProtectionScope.CurrentUser);
    }

    private static bool Contains(byte[] haystack, byte[] needle)
    {
        for (int i = 0; i + needle.Length <= haystack.Length; i++)
            if (haystack.AsSpan(i, needle.Length).SequenceEqual(needle)) return true;
        return false;
    }

    [Fact]
    public void NewVaultKeyOnlyOpensWithThePin()
    {
        Assert.Equal(VaultState.New, VaultManager.GetState());
        Assert.False(VaultManager.HasPin());
        string enc;
        byte[] key;
        using (var s = VaultManager.CreateVault(Pin))
        {
            enc = VaultManager.EncryptFile(s, Secret("a.txt", "rahasia A"));
            key = s.Keys[0].ToArray();
            Assert.Equal("rahasia A", Decrypt(s, enc));
            Assert.False(s.WeakPin);
        }
        Assert.Equal(VaultState.Locked, VaultManager.GetState());
        Assert.True(VaultManager.HasPin());
        Assert.Null(AppStorage.Config.VaultPinHash);                      // tidak ada hash PIN di pengaturan
        Assert.Null(AppStorage.Config.VaultMasterKeyProtectedBase64);
        Assert.Empty(Directory.GetFiles(AppStorage.VaultDir, "*.tmp"));
        Assert.Empty(Directory.GetFiles(AppStorage.VaultDir, "*.lama"));
        Assert.DoesNotContain("rahasia A", File.ReadAllText(enc));

        // lapisan DPAPI saja tidak cukup: kunci master di dalamnya masih terenkripsi dengan PIN
        Assert.False(Contains(InnerKeyBlob(), key));

        var wrong = Assert.Throws<VaultPinException>(() => VaultManager.Unlock("Kucing7Belang!"));
        Assert.Equal(1, wrong.Failures);
        Assert.Equal(TimeSpan.Zero, wrong.Wait);
        using (var s = VaultManager.Unlock(Pin))
            Assert.Equal("rahasia A", Decrypt(s, enc));
        Assert.Equal(0, AppStorage.Config.VaultFailedAttempts);            // PIN benar mereset hitungan
    }

    [Fact]
    public void NewKeysUse600kPbkdf2Iterations()
    {
        VaultManager.IterationsOverride = 0;
        using (VaultManager.CreateVault(Pin)) { }
        byte[] inner = InnerKeyBlob();
        Assert.Equal(2, inner[0]);                                         // versi
        Assert.Equal(1, inner[1]);                                         // PBKDF2-HMAC-SHA256
        Assert.Equal(600_000u, BinaryPrimitives.ReadUInt32LittleEndian(inner.AsSpan(2)));
        Assert.Equal(2 + 4 + 16 + 12 + 16 + 32, inner.Length);            // header, nonce, tag, satu kunci
    }

    [Fact]
    public void DeletingTheSettingsDoesNotOpenTheVault()
    {
        string enc;
        using (var s = VaultManager.CreateVault(Pin)) enc = VaultManager.EncryptFile(s, Secret("a.txt", "rahasia"));

        // dulu: hapus depup_config.json → aplikasi meminta "buat PIN baru" dan Brankas terbuka
        File.Delete(ConfigFile);
        AppStorage.LoadConfig();

        Assert.Equal(VaultState.Locked, VaultManager.GetState());
        Assert.True(VaultManager.HasPin());
        Assert.Throws<InvalidOperationException>(() => VaultManager.CreateVault("PinPenyusup99"));
        Assert.Throws<VaultPinException>(() => VaultManager.Unlock("PinPenyusup99"));
        using var again = VaultManager.Unlock(Pin);
        Assert.Equal("rahasia", Decrypt(again, enc));
    }

    [Fact]
    public void LegacyPinVaultIsUpgradedOnFirstUnlock()
    {
        // keadaan v4.4.3: vault.key DVK1 (DPAPI saja) + hash PIN 4 digit di pengaturan
        byte[] oldKey = RandomNumberGenerator.GetBytes(32);
        WriteV1KeyFile(oldKey);
        SetLegacyPin("2468");
        string oldEnc = LegacyEncFile(oldKey, "lama.txt", "isi berkas lama");

        Assert.Equal(VaultState.LegacyPin, VaultManager.GetState());
        Assert.Throws<VaultPinException>(() => VaultManager.Unlock("1357"));
        Assert.Equal(VaultState.LegacyPin, VaultManager.GetState());       // PIN salah tidak mengubah apa pun

        using (var s = VaultManager.Unlock("2468"))
        {
            Assert.True(s.Upgraded);
            Assert.True(s.WeakPin);                                        // 4 digit: disarankan diganti
            Assert.Equal("isi berkas lama", Decrypt(s, oldEnc));
        }
        Assert.Equal(VaultState.Locked, VaultManager.GetState());
        Assert.False(Contains(InnerKeyBlob(), oldKey));
        AppStorage.LoadConfig();
        Assert.Null(AppStorage.Config.VaultPinHash);
        Assert.Null(AppStorage.Config.VaultSalt);
        Assert.DoesNotContain(Directory.GetFiles(AppStorage.VaultDir), f => Path.GetFileName(f).StartsWith("vault.key.", StringComparison.OrdinalIgnoreCase));   // salinan kunci lama dihapus

        using (var s = VaultManager.Unlock("2468"))
        {
            Assert.False(s.Upgraded);
            Assert.Equal("isi berkas lama", Decrypt(s, oldEnc));
            // berkas baru memakai kunci yang sama, jadi lama & baru tetap bisa dibuka
            string newEnc = VaultManager.EncryptFile(s, Secret("baru.txt", "isi berkas baru"));
            var data = File.ReadAllBytes(newEnc);
            byte[] plain = new byte[data.Length - 29];
            using (var gcm = new AesGcm(oldKey, 16)) gcm.Decrypt(data.AsSpan(1, 12), data.AsSpan(29), data.AsSpan(13, 16), plain);
            Assert.Equal("isi berkas baru", Encoding.UTF8.GetString(plain));
        }
    }

    [Fact]
    public void OldestKeyInTheSettingsIsMovedUnderThePin()
    {
        // v2.2 – v4.4: kunci di pengaturan, dibungkus nama pengguna@komputer
        byte[] oldKey = RandomNumberGenerator.GetBytes(32);
        AppStorage.Config.VaultMasterKeyProtectedBase64 = LegacyWrap(oldKey, Environment.UserName, Environment.MachineName);
        SetLegacyPin("135790");
        string oldEnc = LegacyEncFile(oldKey, "lama.txt", "isi berkas lama");

        Assert.Equal(VaultState.LegacyPin, VaultManager.GetState());
        using (var s = VaultManager.Unlock("135790"))
            Assert.Equal("isi berkas lama", Decrypt(s, oldEnc));

        AppStorage.LoadConfig();
        Assert.Null(AppStorage.Config.VaultMasterKeyProtectedBase64);    // kunci lemah sudah tidak ada di pengaturan
        Assert.Null(AppStorage.Config.VaultPinHash);
        using (var s = VaultManager.Unlock("135790"))
            Assert.Equal("isi berkas lama", Decrypt(s, oldEnc));
    }

    [Fact]
    public void BothOldKeysSurviveTheUpgrade()
    {
        // berkas dari dua masa: kunci di pengaturan (lama) dan vault.key DVK1 (lebih baru) berbeda
        byte[] configKey = RandomNumberGenerator.GetBytes(32), fileKey = RandomNumberGenerator.GetBytes(32);
        AppStorage.Config.VaultMasterKeyProtectedBase64 = LegacyWrap(configKey, Environment.UserName, Environment.MachineName);
        WriteV1KeyFile(fileKey);
        SetLegacyPin("975310");
        string a = LegacyEncFile(configKey, "dulu.txt", "dari kunci pengaturan");
        string b = LegacyEncFile(fileKey, "kemarin.txt", "dari vault.key");

        using (var s = VaultManager.Unlock("975310"))
        {
            Assert.Equal("dari kunci pengaturan", Decrypt(s, a));
            Assert.Equal("dari vault.key", Decrypt(s, b));
        }
        Assert.Null(AppStorage.Config.VaultMasterKeyProtectedBase64);
        using (var s = VaultManager.Unlock("975310"))
        {
            Assert.Equal("dari kunci pengaturan", Decrypt(s, a));
            Assert.Equal("dari vault.key", Decrypt(s, b));
        }
    }

    [Fact]
    public void OldKeyWithoutAPinGetsANewPinAndKeepsItsFiles()
    {
        byte[] oldKey = RandomNumberGenerator.GetBytes(32);
        WriteV1KeyFile(oldKey);                                            // pengaturan direset: hash PIN lama hilang
        string oldEnc = LegacyEncFile(oldKey, "lama.txt", "isi berkas lama");

        Assert.Equal(VaultState.LegacyNoPin, VaultManager.GetState());
        Assert.False(VaultManager.HasPin());
        Assert.Throws<ArgumentException>(() => VaultManager.CreateVault("12345"));   // terlalu pendek
        using (var s = VaultManager.CreateVault(Pin))
            Assert.Equal("isi berkas lama", Decrypt(s, oldEnc));
        Assert.Equal(VaultState.Locked, VaultManager.GetState());
        using (var s = VaultManager.Unlock(Pin))
            Assert.Equal("isi berkas lama", Decrypt(s, oldEnc));
    }

    [Fact]
    public void UnreadableLegacyKeyIsNeverReplaced()
    {
        // kunci lama dibuat saat nama pengguna / komputer masih berbeda: tidak bisa dibuka di sini
        byte[] oldKey = RandomNumberGenerator.GetBytes(32);
        string wrapped = LegacyWrap(oldKey, "pengguna-lama", "PC-LAMA");
        AppStorage.Config.VaultMasterKeyProtectedBase64 = wrapped;
        SetLegacyPin("2468");
        string oldEnc = LegacyEncFile(oldKey, "penting.pdf", "data penting");
        byte[] encBefore = File.ReadAllBytes(oldEnc);

        Assert.Equal(VaultState.Unreadable, VaultManager.GetState());
        var ex = Assert.Throws<VaultKeyException>(() => VaultManager.Unlock("2468"));
        Assert.Contains("tidak diubah", ex.Message);
        Assert.Throws<VaultKeyException>(() => VaultManager.CreateVault(Pin));
        Assert.Throws<VaultKeyException>(() => VaultManager.CreateVault(Pin, startOver: true));   // ada berkas: jangan mulai baru

        Assert.Equal(wrapped, AppStorage.Config.VaultMasterKeyProtectedBase64);   // dulu: diganti kunci baru → data hilang
        AppStorage.LoadConfig();
        Assert.Equal(wrapped, AppStorage.Config.VaultMasterKeyProtectedBase64);
        Assert.False(File.Exists(KeyFile));
        Assert.Equal(encBefore, File.ReadAllBytes(oldEnc));
        Assert.Single(VaultManager.ListEncryptedFiles());
    }

    [Fact]
    public void UnreadableKeyFileIsNeverOverwritten()
    {
        string enc;
        using (var s = VaultManager.CreateVault(Pin)) enc = VaultManager.EncryptFile(s, Secret("a.txt", "rahasia"));
        File.WriteAllBytes(KeyFile, "DVK2"u8.ToArray().Concat(RandomNumberGenerator.GetBytes(200)).ToArray());   // mis. disalin dari akun lain
        byte[] keyBefore = File.ReadAllBytes(KeyFile);

        Assert.Equal(VaultState.Unreadable, VaultManager.GetState());
        Assert.Throws<VaultKeyException>(() => VaultManager.Unlock(Pin));
        Assert.Throws<VaultKeyException>(() => VaultManager.CreateVault(Pin, startOver: true));

        Assert.Equal(keyBefore, File.ReadAllBytes(KeyFile));
        Assert.Single(VaultManager.ListEncryptedFiles());
        Assert.Equal(0, AppStorage.Config.VaultFailedAttempts);            // bukan salah PIN
    }

    [Fact]
    public void EmptyVaultSetsAnUnreadableKeyAsideInsteadOfDeletingIt()
    {
        Directory.CreateDirectory(AppStorage.VaultDir);
        File.WriteAllBytes(KeyFile, "DVK1"u8.ToArray().Concat(RandomNumberGenerator.GetBytes(200)).ToArray());
        byte[] unreadable = File.ReadAllBytes(KeyFile);

        Assert.Equal(VaultState.Unreadable, VaultManager.GetState());
        Assert.Throws<VaultKeyException>(() => VaultManager.CreateVault(Pin));   // hanya setelah pengguna setuju
        using (var s = VaultManager.CreateVault(Pin, startOver: true))
        {
            string enc = VaultManager.EncryptFile(s, Secret("a.txt", "rahasia"));
            Assert.Equal("rahasia", Decrypt(s, enc));
        }

        var aside = Directory.GetFiles(AppStorage.VaultDir, "vault.key.tidak-terbaca-*");
        Assert.Single(aside);
        Assert.Equal(unreadable, File.ReadAllBytes(aside[0]));
        Assert.Equal(VaultState.Locked, VaultManager.GetState());
    }

    [Fact]
    public void MissingKeyNeverStartsOverWithoutConsent()
    {
        string enc;
        using (var s = VaultManager.CreateVault(Pin)) enc = VaultManager.EncryptFile(s, Secret("a.txt", "rahasia"));
        byte[] encBefore = File.ReadAllBytes(enc);
        File.Delete(KeyFile);

        Assert.Equal(VaultState.KeyMissing, VaultManager.GetState());
        Assert.Throws<VaultKeyException>(() => VaultManager.Unlock(Pin));
        Assert.Throws<VaultKeyException>(() => VaultManager.CreateVault(Pin));
        Assert.Equal(encBefore, File.ReadAllBytes(enc));

        using (VaultManager.CreateVault("PinBaru2026", startOver: true)) { }
        Assert.Empty(VaultManager.ListEncryptedFiles());
        string? orphans = VaultManager.OrphanedFilesFolder();
        Assert.NotNull(orphans);
        Assert.Equal(encBefore, File.ReadAllBytes(Path.Combine(orphans!, Path.GetFileName(enc))));   // dipindah, tidak dihapus
    }

    [Fact]
    public void WrongPinsTriggerAGrowingPause()
    {
        using (VaultManager.CreateVault(Pin)) { }
        for (int i = 1; i < VaultManager.FreeAttempts; i++)
        {
            var e = Assert.Throws<VaultPinException>(() => VaultManager.Unlock("salah-" + i));
            Assert.Equal(TimeSpan.Zero, e.Wait);
        }
        var fifth = Assert.Throws<VaultPinException>(() => VaultManager.Unlock("salah-5"));
        Assert.Equal(TimeSpan.FromSeconds(30), fifth.Wait);

        // selama jeda, PIN yang benar pun ditolak tanpa diperiksa
        var locked = Assert.Throws<VaultLockedOutException>(() => VaultManager.Unlock(Pin));
        Assert.InRange(locked.Remaining, TimeSpan.FromSeconds(1), TimeSpan.FromSeconds(30));
        AppStorage.LoadConfig();
        Assert.True(VaultManager.LockoutRemaining() > TimeSpan.Zero);     // tersimpan, tidak hilang saat aplikasi dibuka ulang

        AppStorage.Config.VaultLockedUntilUtcMs = 0;                       // jeda berlalu
        var sixth = Assert.Throws<VaultPinException>(() => VaultManager.Unlock("salah-6"));
        Assert.Equal(TimeSpan.FromSeconds(60), sixth.Wait);                // makin panjang

        AppStorage.Config.VaultFailedAttempts = 40;
        AppStorage.Config.VaultLockedUntilUtcMs = 0;
        var many = Assert.Throws<VaultPinException>(() => VaultManager.Unlock("salah-lagi"));
        Assert.Equal(TimeSpan.FromMinutes(15), many.Wait);                 // paling lama 15 menit

        // jam komputer dimundurkan / nilai rusak: jeda tetap dibatasi 15 menit
        AppStorage.Config.VaultLockedUntilUtcMs = DateTimeOffset.UtcNow.AddDays(3).ToUnixTimeMilliseconds();
        Assert.True(VaultManager.LockoutRemaining() <= TimeSpan.FromMinutes(15));

        AppStorage.Config.VaultLockedUntilUtcMs = 0;
        using (VaultManager.Unlock(Pin)) { }
        Assert.Equal(0, AppStorage.Config.VaultFailedAttempts);
        Assert.Equal(TimeSpan.Zero, VaultManager.LockoutRemaining());
    }

    [Fact]
    public void ChangingThePinKeepsFilesAndNeedsTheCurrentPin()
    {
        string enc;
        using var s = VaultManager.CreateVault(Pin);
        enc = VaultManager.EncryptFile(s, Secret("a.txt", "rahasia"));

        Assert.Throws<VaultPinException>(() => VaultManager.ChangePin(s, "bukan-pin-ini", "Harimau88Sumatra"));
        Assert.Throws<ArgumentException>(() => VaultManager.ChangePin(s, Pin, "123456"));   // mudah ditebak
        VaultManager.ChangePin(s, Pin, "Harimau88Sumatra");
        Assert.Equal("rahasia", Decrypt(s, enc));                         // sesi tetap terbuka

        Assert.Throws<VaultPinException>(() => VaultManager.Unlock(Pin));
        using var again = VaultManager.Unlock("Harimau88Sumatra");
        Assert.Equal("rahasia", Decrypt(again, enc));
    }

    [Fact]
    public void LockedSessionCannotBeUsed()
    {
        var s = VaultManager.CreateVault(Pin);
        string enc = VaultManager.EncryptFile(s, Secret("a.txt", "rahasia"));
        s.Dispose();
        Assert.False(s.IsOpen);
        Assert.Throws<ObjectDisposedException>(() => VaultManager.EncryptFile(s, Secret("b.txt", "lain")));
        Assert.Throws<ObjectDisposedException>(() => VaultManager.DecryptFile(s, enc, _t.F("keluar.txt")));
    }

    [Fact]
    public void PinRulesRejectGuessablePins()
    {
        Assert.NotNull(VaultManager.NewPinProblem("12345"));               // terlalu pendek
        Assert.NotNull(VaultManager.NewPinProblem("111111"));
        Assert.NotNull(VaultManager.NewPinProblem("123456"));
        Assert.NotNull(VaultManager.NewPinProblem("654321"));
        Assert.NotNull(VaultManager.NewPinProblem("abcdef"));
        Assert.NotNull(VaultManager.NewPinProblem("Password"));
        Assert.NotNull(VaultManager.NewPinProblem(" spasi99 "));
        Assert.NotNull(VaultManager.NewPinProblem(new string('a', 40) + new string('b', 30)));   // > 64
        Assert.Null(VaultManager.NewPinProblem("482915"));
        Assert.Null(VaultManager.NewPinProblem(Pin));
        Assert.True(VaultManager.IsWeakPin("482915"));                     // angka saja
        Assert.True(VaultManager.IsWeakPin("kuc1ng"));                     // < 8 karakter
        Assert.False(VaultManager.IsWeakPin(Pin));
    }

    [Fact]
    public void CorruptConfigIsBackedUpBeforeDefaultsAreUsed()
    {
        File.WriteAllText(ConfigFile, "{ \"VaultPinHash\": \"abc\", rusak");
        AppStorage.LoadConfig();

        var backups = Directory.GetFiles(AppStorage.AppDataDir, "depup_config.json.rusak-*");
        Assert.Single(backups);
        Assert.Contains("VaultPinHash", File.ReadAllText(backups[0]));

        AppStorage.Config.VaultSalt = "uji";
        AppStorage.SaveConfig();
        Assert.Empty(Directory.GetFiles(AppStorage.AppDataDir, "*.tmp"));
        AppStorage.LoadConfig();
        Assert.Equal("uji", AppStorage.Config.VaultSalt);
    }

    [Fact]
    public void RecycleBinCallMarshalsCorrectly()
    {
        // tanpa FOF_ALLOWUNDO agar uji tidak mengisi Recycle Bin pengguna; yang diuji adalah struktur SHFILEOPSTRUCT
        string p = Secret("hapus-saya.txt", "x");
        int rc = -1; bool aborted = true; Exception? err = null;
        var th = new Thread(() =>
        {
            try { rc = RecycleBin.Delete(Path.GetFullPath(p), 0x0010 | 0x0004 | 0x0400, IntPtr.Zero, out aborted); }
            catch (Exception ex) { err = ex; }
        });
        th.SetApartmentState(ApartmentState.STA);
        th.Start();
        th.Join();
        Assert.Null(err);
        Assert.Equal(0, rc);
        Assert.False(aborted);
        Assert.False(File.Exists(p));
        Assert.Throws<FileNotFoundException>(() => RecycleBin.MoveFile(p));
    }
}
