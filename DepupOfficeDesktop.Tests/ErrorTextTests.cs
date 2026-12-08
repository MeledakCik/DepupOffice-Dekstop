using System.IO.Compression;
using DepupOfficeDesktop.Core;
using DepupOfficeDesktop.Forms;
using Xunit;

namespace DepupOfficeDesktop.Tests;

/// <summary>
/// Pesan galat untuk pengguna: kalimat yang ditulis aplikasi tampil apa adanya, sedangkan galat .NET (berbahasa Inggris
/// dan teknis) diganti kalimat bahasa Indonesia yang menyebut apa yang bisa dilakukan.
/// </summary>
public sealed class ErrorTextTests : IDisposable
{
    private readonly string _dir = Directory.CreateTempSubdirectory("depup-err-").FullName;

    public void Dispose()
    {
        try { Directory.Delete(_dir, true); } catch (IOException) { }
    }

    private static Exception Thrown(Action action)
    {
        try { action(); }
        catch (Exception ex) { return ex; }
        throw new Xunit.Sdk.XunitException("Seharusnya ada galat.");
    }

    [Fact]
    public void MessageWrittenByAppIsKept()
    {
        var missing = Thrown(() => RecycleBin.MoveFile(Path.Combine(_dir, "tidak-ada.pdf")));
        Assert.IsType<FileNotFoundException>(missing);
        Assert.Equal("Berkas tidak ditemukan.", Ui.ErrorText(missing));

        string zip = Path.Combine(_dir, "bukan-slide.pptx");
        using (var archive = ZipFile.Open(zip, ZipArchiveMode.Create)) archive.CreateEntry("lain.txt");
        var notPptx = Thrown(() => SlideDeck.Load(zip));
        Assert.IsType<InvalidDataException>(notPptx);
        Assert.Equal("Berkas ini bukan presentasi PowerPoint (.pptx) yang valid.", Ui.ErrorText(notPptx));
    }

    [Fact]
    public void DotNetMessagesAreTranslated()
    {
        var missing = Thrown(() => File.ReadAllBytes(Path.Combine(_dir, "tidak-ada.pdf")));
        Assert.Equal("Berkas tidak ditemukan. Mungkin sudah dipindah, diganti namanya, atau dihapus.", Ui.ErrorText(missing));
        Assert.Equal(Ui.ErrorText(missing), Ui.ErrorText(new AggregateException(missing)));

        string path = Path.Combine(_dir, "terkunci.docx");
        File.WriteAllText(path, "isi");
        using (new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.None))
        {
            var locked = Thrown(() => File.ReadAllBytes(path));
            Assert.Equal("Berkas sedang dipakai aplikasi lain. Tutup berkas itu, lalu coba lagi.", Ui.ErrorText(locked));
        }

        var corrupt = Thrown(() => new ZipArchive(new MemoryStream(new byte[64])));
        Assert.IsType<InvalidDataException>(corrupt);
        Assert.Equal("Berkas rusak atau isinya tidak bisa dibaca.", Ui.ErrorText(corrupt));

        var gone = Thrown(() => Directory.GetFiles(Path.Combine(_dir, "folder-hilang")));
        Assert.Equal("Folder tidak ditemukan. Mungkin sudah dipindah atau dihapus.", Ui.ErrorText(gone));
    }
}
