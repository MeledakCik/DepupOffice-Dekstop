using System.Drawing;
using System.Drawing.Imaging;
using DepupOfficeDesktop.Core;
using Xunit;

namespace DepupOfficeDesktop.Tests;

/// <summary>Semua uji yang memakai AppStorage (statis) berjalan berurutan di koleksi ini.</summary>
[CollectionDefinition(Name, DisableParallelization = true)]
public sealed class StorageCollection { public const string Name = "AppStorage"; }

/// <summary>
/// Folder uji terisolasi: hasil olahan, brankas, riwayat, konfigurasi, catatan, dan pustaka TTD semuanya di folder sementara,
/// sehingga uji tidak pernah menyentuh Documents\DepupOffice, PIN brankas, atau riwayat milik pengguna.
/// </summary>
public sealed class TestStorage : IDisposable
{
    public string Root { get; } = Directory.CreateTempSubdirectory("depup-all-").FullName;
    public string In { get; }

    public TestStorage()
    {
        AppStorage.InitializeForTests(Root);
        In = Directory.CreateDirectory(Path.Combine(Root, "masukan")).FullName;
    }

    public string F(string name) => Path.Combine(In, name);

    public string[] OutFiles(string pattern = "*") =>
        Directory.GetFiles(AppStorage.OutDir, pattern, SearchOption.AllDirectories)
            .Where(f => !f.EndsWith("privacy.html", StringComparison.OrdinalIgnoreCase)).ToArray();

    /// <summary>PDF teks vektor: satu baris "Halaman N" per halaman (bisa dibaca balik dengan PdfLayout.ReadText).</summary>
    public string TextPdf(string name, int pages, string prefix = "Halaman")
    {
        var c = new PdfCanvas();
        for (int i = 1; i <= pages; i++)
        {
            if (i > 1) c.NewPage();
            c.Text($"{prefix} {i}", 60, 80, 24, Color.Black, bold: true);
            c.Paragraph("Isi contoh untuk uji Depup Office. Kontrak nomor 123/ABC/2026 senilai Rp 1.500.000 jatuh tempo 12 Desember 2026.", 60, 130, 470, 12, Color.Black);
        }
        string p = F(name);
        File.WriteAllBytes(p, c.ToBytes());
        return p;
    }

    /// <summary>PDF berisi foto besar (untuk kompres, ekstrak gambar, PDF ke JPG).</summary>
    public string PhotoPdf(string name, int pages = 2)
    {
        var c = new PdfCanvas();
        for (int i = 0; i < pages; i++)
        {
            if (i > 0) c.NewPage();
            using var bmp = Noise(1400, 1000, i);
            c.Image(bmp, new RectangleF(40, 60, 515, 368));
            c.Text($"Foto {i + 1}", 60, 470, 18, Color.Black);
        }
        string p = F(name);
        File.WriteAllBytes(p, c.ToBytes());
        return p;
    }

    public static Bitmap Noise(int w, int h, int seed)
    {
        var rnd = new Random(seed);
        var bmp = new Bitmap(w, h, PixelFormat.Format24bppRgb);
        using var g = Graphics.FromImage(bmp);
        g.Clear(Color.FromArgb(200, 210, 230));
        for (int i = 0; i < 400; i++)
        {
            using var b = new SolidBrush(Color.FromArgb(rnd.Next(256), rnd.Next(256), rnd.Next(256)));
            g.FillEllipse(b, rnd.Next(w), rnd.Next(h), rnd.Next(20, 160), rnd.Next(20, 160));
        }
        return bmp;
    }

    public string Image(string name, Color color, int w = 800, int h = 600, ImageFormat? fmt = null, string? text = null)
    {
        using var bmp = new Bitmap(w, h);
        using (var g = Graphics.FromImage(bmp))
        {
            g.Clear(color);
            if (text != null)
            {
                using var f = new Font("Segoe UI", h / 10f, FontStyle.Bold, GraphicsUnit.Pixel);
                g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.AntiAliasGridFit;
                g.DrawString(text, f, Brushes.Black, 30, h / 3f);
            }
        }
        string p = F(name);
        bmp.Save(p, fmt ?? (name.EndsWith(".png") ? ImageFormat.Png : ImageFormat.Jpeg));
        return p;
    }

    public string Docx(string name, params string[] paragraphs)
    {
        string p = F(name);
        using (var w = new DocxWriter(p))
        {
            w.BeginPage();
            foreach (var para in paragraphs) w.Paragraph(para);
            w.Finish();
        }
        return p;
    }

    public string Xlsx(string name, IReadOnlyList<IReadOnlyList<string>> rows)
    {
        string p = F(name);
        XlsxWriter.Write(p, "Data", rows);
        return p;
    }

    public static string PdfText(string path, string password = "")
    {
        var f = PdfFile.Open(path, password);
        return string.Join("\n", f.Pages().Select(pg => PdfLayout.ReadText(f, pg)));
    }

    public void Dispose()
    {
        Notes.UseFileForTests(null);
        // Riwayat memakai SQLite dengan pool koneksi: tanpa ini depup_history.db tetap terbuka, folder uji gagal dihapus,
        // dan setiap uji meninggalkan satu folder depup-all-* di %TEMP%.
        Microsoft.Data.Sqlite.SqliteConnection.ClearAllPools();
        for (int i = 0; i < 3; i++)
        {
            try { Directory.Delete(Root, true); return; }
            catch { GC.Collect(); GC.WaitForPendingFinalizers(); Thread.Sleep(100); }
        }
    }
}
