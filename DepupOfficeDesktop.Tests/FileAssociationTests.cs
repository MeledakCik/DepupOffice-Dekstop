using DepupOfficeDesktop.Core;
using Microsoft.Win32;
using Xunit;

namespace DepupOfficeDesktop.Tests;

/// <summary>
/// Menu "Buka dengan": pendaftaran per akun (HKCU) menambah Depup Office tanpa mengubah aplikasi bawaan, dan bisa dihapus
/// bersih. Uji memakai kunci terpisah, bukan Software\Classes yang asli.
/// </summary>
[Collection(StorageCollection.Name)]
public sealed class FileAssociationTests : IDisposable
{
    private readonly string _root = @"Software\DepupOfficeDesktop.Tests\Classes-" + Guid.NewGuid().ToString("N");
    private readonly string _saved = FileAssociations.ClassesRoot;

    public FileAssociationTests() => FileAssociations.ClassesRoot = _root;

    public void Dispose()
    {
        FileAssociations.ClassesRoot = _saved;
        Registry.CurrentUser.DeleteSubKeyTree(_root, throwOnMissingSubKey: false);
        using var parent = Registry.CurrentUser.OpenSubKey(@"Software\DepupOfficeDesktop.Tests", writable: true);
        if (parent != null && parent.SubKeyCount == 0 && parent.ValueCount == 0)
            Registry.CurrentUser.DeleteSubKey(@"Software\DepupOfficeDesktop.Tests", throwOnMissingSubKey: false);
    }

    [Fact]
    public void RegisterAddsOpenWithEntriesAndUnregisterRemovesThem()
    {
        const string exe = @"C:\Aplikasi\Depup\DepupOffice.exe";
        Assert.False(FileAssociations.IsRegistered());
        FileAssociations.Register(exe);
        Assert.True(FileAssociations.IsRegistered());

        using (var cmd = Registry.CurrentUser.OpenSubKey($@"{_root}\{FileAssociations.ProgId}\shell\open\command"))
            Assert.Equal($"\"{exe}\" \"%1\"", cmd!.GetValue(null));
        foreach (var ext in FileAssociations.Extensions)
        {
            using var open = Registry.CurrentUser.OpenSubKey($@"{_root}\{ext}\OpenWithProgids");
            Assert.Contains(FileAssociations.ProgId, open!.GetValueNames());
            using var ext0 = Registry.CurrentUser.OpenSubKey($@"{_root}\{ext}");
            Assert.Null(ext0!.GetValue(null));       // aplikasi bawaan (nilai default ekstensi) tidak disentuh
        }
        using (var app = Registry.CurrentUser.OpenSubKey($@"{_root}\Applications\DepupOffice.exe"))
            Assert.Equal(Theme.AppName, app!.GetValue("FriendlyAppName"));

        FileAssociations.Unregister(exe);
        Assert.False(FileAssociations.IsRegistered());
        Assert.Null(Registry.CurrentUser.OpenSubKey($@"{_root}\Applications\DepupOffice.exe"));
        foreach (var ext in FileAssociations.Extensions)
        {
            using var open = Registry.CurrentUser.OpenSubKey($@"{_root}\{ext}\OpenWithProgids");
            Assert.DoesNotContain(FileAssociations.ProgId, open?.GetValueNames() ?? Array.Empty<string>());
        }
    }
}
