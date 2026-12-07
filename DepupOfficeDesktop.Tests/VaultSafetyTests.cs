using System.Security.Cryptography;
using System.Text;
using DepupOfficeDesktop.Core;
using Xunit;

namespace DepupOfficeDesktop.Tests;

/// <summary>
/// Kunci Brankas: disimpan dengan DPAPI di vault.key, kunci versi lama dipindahkan tanpa kehilangan berkas, dan kunci yang
/// tidak bisa dibuka TIDAK PERNAH ditimpa (dulu kunci baru dibuat diam-diam sehingga semua berkas lama hilang).
/// </summary>
[Collection(StorageCollection.Name)]
public sealed class VaultSafetyTests : IDisposable
{
    private readonly TestStorage _t = new();
    public void Dispose() => _t.Dispose();

    private static string KeyFile => Path.Combine(AppStorage.VaultDir, "vault.key");
    private static string ConfigFile => Path.Combine(AppStorage.AppDataDir, "depup_config.json");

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

    /// <summary>Berkas .enc dengan format yang sama seperti versi lama: [12][nonce][tag 16][isi].</summary>
    private static string LegacyEncFile(byte[] key, string name, string text)
    {
        byte[] plain = Encoding.UTF8.GetBytes(text), nonce = RandomNumberGenerator.GetBytes(12), cipher = new byte[plain.Length], tag = new byte[16];
        using (var gcm = new AesGcm(key, 16)) gcm.Encrypt(nonce, plain, cipher, tag);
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

    [Fact]
    public void NewKeyIsProtectedWithDpapiOutsideTheConfig()
    {
        string enc = VaultManager.EncryptFile(Secret("a.txt", "rahasia A"));

        Assert.True(File.Exists(KeyFile));
        byte[] stored = File.ReadAllBytes(KeyFile);
        Assert.Equal("DVK1"u8.ToArray(), stored[..4]);
        Assert.True(stored.Length > 4 + 32);   // blob DPAPI, bukan kunci mentah 32 byte
        Assert.Null(AppStorage.Config.VaultMasterKeyProtectedBase64);
        Assert.Empty(Directory.GetFiles(AppStorage.VaultDir, "*.tmp"));

        string back = _t.F("a-kembali.txt");
        VaultManager.DecryptFile(enc, back);
        Assert.Equal("rahasia A", File.ReadAllText(back));
    }

    [Fact]
    public void LegacyKeyIsMigratedAndOldFilesStillOpen()
    {
        byte[] oldKey = RandomNumberGenerator.GetBytes(32);
        AppStorage.Config.VaultMasterKeyProtectedBase64 = LegacyWrap(oldKey, Environment.UserName, Environment.MachineName);
        AppStorage.SaveConfig();
        string oldEnc = LegacyEncFile(oldKey, "lama.txt", "isi berkas lama");

        VaultManager.MigrateLegacyKey();

        Assert.True(File.Exists(KeyFile));
        Assert.Null(AppStorage.Config.VaultMasterKeyProtectedBase64);          // kunci lemah sudah tidak ada di konfigurasi
        AppStorage.LoadConfig();
        Assert.Null(AppStorage.Config.VaultMasterKeyProtectedBase64);          // ...juga setelah dibaca ulang dari disk

        string back = _t.F("lama-kembali.txt");
        VaultManager.DecryptFile(oldEnc, back);
        Assert.Equal("isi berkas lama", File.ReadAllText(back));

        // berkas baru memakai kunci yang sama, jadi lama & baru tetap bisa dibuka
        string newEnc = VaultManager.EncryptFile(Secret("baru.txt", "isi berkas baru"));
        var data = File.ReadAllBytes(newEnc);
        byte[] plain = new byte[data.Length - 29];
        using (var gcm = new AesGcm(oldKey, 16)) gcm.Decrypt(data.AsSpan(1, 12), data.AsSpan(29), data.AsSpan(13, 16), plain);
        Assert.Equal("isi berkas baru", Encoding.UTF8.GetString(plain));
    }

    [Fact]
    public void UnreadableLegacyKeyIsNeverReplaced()
    {
        // kunci lama dibuat saat nama pengguna / komputer masih berbeda: tidak bisa dibuka di sini
        byte[] oldKey = RandomNumberGenerator.GetBytes(32);
        string wrapped = LegacyWrap(oldKey, "pengguna-lama", "PC-LAMA");
        AppStorage.Config.VaultMasterKeyProtectedBase64 = wrapped;
        AppStorage.SaveConfig();
        string oldEnc = LegacyEncFile(oldKey, "penting.pdf", "data penting");
        byte[] encBefore = File.ReadAllBytes(oldEnc);

        var ex = Assert.Throws<VaultKeyException>(() => VaultManager.EncryptFile(Secret("lain.txt", "x")));
        Assert.Contains("tidak diubah", ex.Message);
        Assert.Throws<VaultKeyException>(() => VaultManager.DecryptFile(oldEnc, _t.F("keluar.pdf")));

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
        string enc = VaultManager.EncryptFile(Secret("a.txt", "rahasia"));
        File.WriteAllBytes(KeyFile, "DVK1"u8.ToArray().Concat(RandomNumberGenerator.GetBytes(200)).ToArray());   // mis. disalin dari akun lain
        byte[] keyBefore = File.ReadAllBytes(KeyFile);

        Assert.Throws<VaultKeyException>(() => VaultManager.EncryptFile(Secret("b.txt", "lain")));
        Assert.Throws<VaultKeyException>(() => VaultManager.DecryptFile(enc, _t.F("keluar.txt")));

        Assert.Equal(keyBefore, File.ReadAllBytes(KeyFile));
        Assert.Single(VaultManager.ListEncryptedFiles());
    }

    [Fact]
    public void EmptyVaultSetsAnUnreadableKeyAsideInsteadOfDeletingIt()
    {
        Directory.CreateDirectory(AppStorage.VaultDir);
        File.WriteAllBytes(KeyFile, "DVK1"u8.ToArray().Concat(RandomNumberGenerator.GetBytes(200)).ToArray());
        byte[] unreadable = File.ReadAllBytes(KeyFile);

        string enc = VaultManager.EncryptFile(Secret("a.txt", "rahasia"));

        var aside = Directory.GetFiles(AppStorage.VaultDir, "vault.key.tidak-terbaca-*");
        Assert.Single(aside);
        Assert.Equal(unreadable, File.ReadAllBytes(aside[0]));
        string back = _t.F("a-kembali.txt");
        VaultManager.DecryptFile(enc, back);
        Assert.Equal("rahasia", File.ReadAllText(back));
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
