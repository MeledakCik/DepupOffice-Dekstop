using System.Drawing;
using System.Drawing.Imaging;
using System.IO.Compression;
using DepupOfficeDesktop.Core;
using Xunit;

namespace DepupOfficeDesktop.Tests;

/// <summary>
/// Uji fungsi inti SEMUA fitur (selain presentasi yang punya ujinya sendiri): Kelola PDF, Konversi, Gambar &amp; foto,
/// Tanda tangan &amp; keamanan, Usaha &amp; UMKM, Baca &amp; bagikan, penyimpanan. Setiap hasil dibuka/dibaca kembali.
/// </summary>
[Collection(StorageCollection.Name)]
public sealed class AllFeaturesCoreTests : IDisposable
{
    private readonly TestStorage _t = new();
    public void Dispose() => _t.Dispose();

    private static int Pages(string pdf) => PdfToolsX.OpenPdf(pdf).Pages().Count;

    /// <summary>Pojok halaman (di luar isi) harus putih, bukan hitam/transparan.</summary>
    private static void AssertWhitePaper(string pdf, int page = 0)
    {
        using var t = PdfEngine.Thumbnail(pdf, page, 300)!;
        var c = t.GetPixel(4, 4);
        Assert.True(c.A == 255 && c.R > 235 && c.G > 235 && c.B > 235, $"pojok halaman {c}");
    }

    private static void AssertWhiteImage(string path)
    {
        using var b = new Bitmap(path);
        var c = b.GetPixel(4, 4);
        Assert.True(c.R > 235 && c.G > 235 && c.B > 235, $"pojok gambar {c}");
    }

    // ============================================================ KELOLA PDF

    [Fact]
    public void MergeKeepsOrderAndText()
    {
        var a = _t.TextPdf("a.pdf", 2, "Alpha");
        var b = _t.TextPdf("b.pdf", 3, "Beta");
        // jalur utama Gabung PDF: lossless, teks tetap teks
        string out1 = _t.F("gabung.pdf");
        PdfToolsX.MergeAny(new[] { a, b }, out1);
        Assert.Equal(5, Pages(out1));
        string text = TestStorage.PdfText(out1);
        Assert.True(text.IndexOf("Alpha 2") >= 0 && text.IndexOf("Alpha 2") < text.IndexOf("Beta 1"), text);

        // cadangan (PDF rusak): halaman digambar ulang dan harus tetap kertas putih
        string raster = _t.F("gabung_gambar.pdf");
        PdfEngine.Merge(new[] { a, b }, raster);
        Assert.Equal(5, Pages(raster));
        AssertWhitePaper(raster);

        // gabung campuran: foto + PDF
        string img = _t.Image("foto.jpg", Color.SteelBlue);
        string out2 = _t.F("campuran.pdf");
        PdfToolsX.MergeAny(new[] { img, a }, out2);
        Assert.Equal(3, Pages(out2));
        Assert.Contains("Alpha 1", TestStorage.PdfText(out2));
    }

    [Fact]
    public void SplitTakesRequestedRange()
    {
        var src = _t.TextPdf("s.pdf", 5);
        string o1 = _t.F("pisah.pdf");
        PdfToolsX.SplitLossless(src, 2, 4, o1);
        Assert.Equal(3, Pages(o1));
        var text = TestStorage.PdfText(o1);
        Assert.Contains("Halaman 2", text);
        Assert.Contains("Halaman 4", text);
        Assert.DoesNotContain("Halaman 5", text);

        string o2 = _t.F("pisah2.pdf");
        PdfToolsX.SplitLossless(src, 5, 5, o2);
        Assert.Equal("Halaman 5", TestStorage.PdfText(o2).Split('\n')[0].Trim());

        string o3 = _t.F("pisah_gambar.pdf");   // cadangan bila PDF rusak
        PdfEngine.Split(src, 1, 2, o3);
        Assert.Equal(2, Pages(o3));
        AssertWhitePaper(o3);
    }

    [Fact]
    public void OrganizeReordersRotatesAndDeletes()
    {
        var src = _t.TextPdf("o.pdf", 3);
        string o = _t.F("susun.pdf");
        PdfToolsX.OrganizeLossless(src, new[] { 2, 0 }, new Dictionary<int, int> { [0] = 90 }, o);
        var f = PdfToolsX.OpenPdf(o);
        var pages = f.Pages();
        Assert.Equal(2, pages.Count);
        Assert.StartsWith("Halaman 3", PdfLayout.ReadText(f, pages[0]).Trim());
        // halaman yang diputar: teks terbaca per huruf vertikal; cukup pastikan isinya halaman 1
        Assert.StartsWith("Halaman1", string.Concat(PdfLayout.ReadText(f, pages[1]).Where(ch => !char.IsWhiteSpace(ch))));
        Assert.Equal(90, pages[1].Rotate % 360);

        string o2 = _t.F("susun_render.pdf");
        PdfEngine.OrganizePdf(src, new[] { 1, 2 }, new Dictionary<int, int>(), o2);
        Assert.Equal(2, Pages(o2));
        Assert.Equal(3, PdfEngine.PageCount(src));
        AssertWhitePaper(o2);
    }

    [Theory]
    [InlineData(0, "Hal 1 dari 3")]
    [InlineData(1, "Halaman 2")]
    [InlineData(2, "3")]
    public void PageNumbersAreWritten(int format, string expected)
    {
        var src = _t.TextPdf("n.pdf", 3, "Isi");
        string o = _t.F($"nomor{format}.pdf");
        Assert.Equal(3, PdfToolsX.AddPageNumbers(src, o, format, 0, format == 0 ? "Laporan Kas" : "", skipCover: false));
        string text = TestStorage.PdfText(o);
        Assert.Contains(expected, text);
        if (format == 0) Assert.Contains("Laporan Kas", text);
        Assert.Contains("Isi 1", text);   // isi asli tetap ada
    }

    [Fact]
    public void PageNumbersSkipCover()
    {
        var src = _t.TextPdf("c.pdf", 2, "Isi");
        string o = _t.F("nomor_sampul.pdf");
        PdfToolsX.AddPageNumbers(src, o, 1, 1, "", skipCover: true);
        var f = PdfToolsX.OpenPdf(o);
        Assert.DoesNotContain("Halaman 1", PdfLayout.ReadText(f, f.Pages()[0]));
        Assert.Contains("Halaman 2", PdfLayout.ReadText(f, f.Pages()[1]));
    }

    [Theory]
    [InlineData(0)]
    [InlineData(1)]
    [InlineData(2)]
    public void WatermarkOnEveryPage(int style)
    {
        var src = _t.TextPdf("w.pdf", 2);
        string o = _t.F($"wm{style}.pdf");
        Assert.Equal(2, PdfToolsX.WatermarkPdf(src, o, "RAHASIA", style, Color.Red, 80));
        var f = PdfToolsX.OpenPdf(o);
        foreach (var p in f.Pages()) Assert.Contains("RAHASIA", PdfLayout.ReadText(f, p));
    }

    [Theory]
    [InlineData(0)]
    [InlineData(2)]
    public void CompressMakesValidSmallerPdf(int level)
    {
        var src = _t.PhotoPdf("foto.pdf");
        string o = _t.F($"kompres{level}.pdf");
        PdfEngine.Compress(src, level, o);
        Assert.Equal(2, Pages(o));
        Assert.True(new FileInfo(o).Length < new FileInfo(src).Length, $"{new FileInfo(o).Length} >= {new FileInfo(src).Length}");
        AssertWhitePaper(o);
    }

    [Fact]
    public void CompressToTargetRespectsLimit()
    {
        var src = _t.PhotoPdf("besar.pdf", 3);
        string o = _t.F("target.pdf");
        PdfEngine.CompressToTarget(src, 200, o);
        Assert.Equal(3, Pages(o));
        Assert.True(new FileInfo(o).Length <= 200 * 1024, $"{new FileInfo(o).Length / 1024} KB");
        AssertWhitePaper(o, 2);
    }

    [Fact]
    public void ExtractImagesAndPdfToJpg()
    {
        var src = _t.PhotoPdf("gambar.pdf", 2);
        Assert.Equal(2, PdfToolsX.ExtractEmbeddedImages(src, _t.In, "ambil"));
        Assert.Equal(2, Directory.GetFiles(_t.In, "ambil_*").Length);

        Assert.Equal(2, PdfEngine.ToJpg(src, "halaman"));
        var jpgs = Directory.GetFiles(AppStorage.PicturesDir, "halaman*.jpg");
        Assert.Equal(2, jpgs.Length);
        using (var bmp = new Bitmap(jpgs[0])) Assert.True(bmp.Width > 500);
        AssertWhiteImage(jpgs[0]);
        // PDF teks biasa (tanpa latar) juga jadi JPG berlatar putih
        Assert.Equal(1, PdfEngine.ToJpg(_t.TextPdf("polos.pdf", 1), "polos"));
        AssertWhiteImage(Directory.GetFiles(AppStorage.PicturesDir, "polos*.jpg").Single());
    }

    [Fact]
    public void BlankPagesAreFound()
    {
        var c = new PdfCanvas();
        c.Text("Ada isi", 60, 80, 20, Color.Black);
        c.NewPage();                       // kosong
        c.NewPage();
        c.Text("Isi lagi", 60, 80, 20, Color.Black);
        string p = _t.F("kosong.pdf");
        File.WriteAllBytes(p, c.ToBytes());
        var (total, blank) = PdfToolsX.FindBlankPages(p);
        Assert.Equal(3, total);
        Assert.Equal(new[] { 1 }, blank);
    }

    // ============================================================ KONVERSI

    [Fact]
    public void ImagesToPdfSingleAndBatch()
    {
        var imgs = new[] { _t.Image("1.jpg", Color.Red), _t.Image("2.png", Color.Green, 600, 900), _t.Image("3.jpg", Color.Blue) };
        string o = _t.F("foto.pdf");
        PdfEngine.ImagesToPdf(imgs, o);
        Assert.Equal(3, Pages(o));
        var pg = PdfToolsX.OpenPdf(o).Pages()[1];
        Assert.True(pg.Height > pg.Width, "foto tegak → halaman tegak");

        Assert.Equal(3, PdfEngine.BatchImagesToIndividualPdf(imgs));
        Assert.Equal(3, _t.OutFiles("*.pdf").Length);
    }

    [Fact]
    public void TextToPdfAndSummary()
    {
        string o = _t.F("teks.pdf");
        PdfEngine.TextToPdf("Catatan rapat\nBaris kedua dengan huruf é dan Rp 5.000", o);
        string text = TestStorage.PdfText(o);
        Assert.Contains("Catatan rapat", text);   // teks asli (bisa dipilih & dicari), bukan gambar
        Assert.Contains("Rp 5.000", text);
        Assert.True(new FileInfo(o).Length < 20_000, $"{new FileInfo(o).Length} byte");
        // teks panjang pindah halaman otomatis
        string longPdf = _t.F("panjang.pdf");
        PdfEngine.TextToPdf(string.Join("\n", Enumerable.Range(1, 120).Select(i => $"Baris nomor {i}")), longPdf);
        Assert.True(Pages(longPdf) >= 2);
        Assert.Contains("Baris nomor 120", TestStorage.PdfText(longPdf));
        // aksara non-Latin tetap tampil (jalur gambar)
        string cjk = _t.F("cjk.pdf");
        PdfEngine.TextToPdf("\u4F1A\u8BAE\u8BB0\u5F55 \u0645\u0631\u062D\u0628\u0627", cjk);
        Assert.Equal(1, Pages(cjk));
        AssertWhitePaper(cjk);

        string sum = _t.F("ringkas.pdf");
        DocTools.SummaryPdf(sum, "laporan.docx", 120, new[] { "Poin pertama", "Poin kedua" });
        string st = TestStorage.PdfText(sum);
        Assert.Contains("Poin pertama", st);
        Assert.Contains("laporan.docx", st);
    }

    [Fact]
    public void PdfToWordKeepsText()
    {
        var src = _t.TextPdf("kata.pdf", 2);
        string o = _t.F("kata.docx");
        PdfToolsX.PdfToWord(src, o);   // nilai balik = apakah password dipasang ulang, bukan tanda berhasil
        string text = OfficeReader.ReadDocxText(o);
        Assert.Contains("Halaman 1", text);
        Assert.Contains("Halaman 2", text);
    }

    [Fact]
    public void ReadTextFromEveryFormat()
    {
        var docx = _t.Docx("baca.docx", "Judul dokumen", "Paragraf kedua tentang anggaran.");
        var xlsx = _t.Xlsx("baca.xlsx", new[] { new[] { "Nama", "Nilai" }, new[] { "Budi", "90" } });
        var pdf = _t.TextPdf("baca.pdf", 1);
        string txt = _t.F("baca.txt");
        File.WriteAllText(txt, "Teks polos sederhana");
        Assert.Contains("anggaran", DocTools.ReadText(docx, 5));
        Assert.Contains("Budi", DocTools.ReadText(xlsx, 5));
        Assert.Contains("Halaman 1", DocTools.ReadText(pdf, 5));
        // PDF hasil pindaian (gambar saja): teks lewat OCR halaman
        string scanPdf = _t.F("pindaian.pdf");
        string scanImg = _t.Image("hal.png", Color.White, 1240, 1754, text: "INVOICE 2026");
        PdfEngine.ImagesToPdf(new[] { scanImg }, scanPdf);
        using (var probe = new Bitmap(scanImg))
            if (PdfEngine.RunOcr(probe).Text.Length > 0)
                Assert.Contains("INVOICE", DocTools.ReadText(scanPdf, 5).ToUpperInvariant());
        Assert.Contains("polos", DocTools.ReadText(txt, 5));
        Assert.Contains("anggaran", DocTools.DocxPlain(docx));
        Assert.Contains("90", DocTools.XlsxPlain(xlsx));
        Assert.Equal(3, DocTools.WordCount("satu dua  tiga"));
    }

    [Fact]
    public void ContentSearchFindsWordsInsideFiles()
    {
        var docx = _t.Docx("cari.docx", "Rapat koperasi membahas iuran bulanan.");
        var pdf = _t.TextPdf("cari.pdf", 1, "Notulen");
        File.Copy(docx, Path.Combine(AppStorage.OutDir, "cari.docx"));
        File.Copy(pdf, Path.Combine(AppStorage.OutDir, "cari.pdf"));
        var hits = DocTools.Search("koperasi", 50, 5);
        Assert.Contains(hits, h => h.FilePath.EndsWith("cari.docx") && h.Snippet.Contains("koperasi", StringComparison.OrdinalIgnoreCase));
        var hits2 = DocTools.Search("Notulen", 50, 5);
        Assert.Contains(hits2, h => h.FilePath.EndsWith("cari.pdf"));
        Assert.Empty(DocTools.Search("katayangtidakada", 50, 5));
    }

    [Fact]
    public void WordAndExcelRoundTrip()
    {
        var docx = _t.Docx("rt.docx", "Satu", "Dua", "Tiga");
        var paras = OfficeReader.ReadDocx(docx);
        Assert.True(paras.Count >= 3);
        Assert.Contains("Dua", OfficeReader.ReadDocxText(docx));

        string xlsx = _t.F("rt.xlsx");
        XlsxWriter.Write(xlsx, "Nilai", new[] { new[] { "A", "B", "Jumlah" }, new[] { "2", "3", "5" } }, null, 3,
            new Dictionary<(int, int), (string, object?)> { [(1, 2)] = ("SUM(A2:B2)", 5.0) });
        var sheet = OfficeReader.ReadXlsx(xlsx, preserveFormulas: true)!;
        Assert.Equal("Nilai", sheet.Name);
        Assert.Equal("=SUM(A2:B2)", sheet.Rows[1][2]);
        Assert.Equal("5", OfficeReader.ReadXlsx(xlsx)!.Rows[1][2]);
    }

    // ============================================================ GAMBAR & FOTO

    [Fact]
    public void ImageFiltersKeepSizeAndChangePixels()
    {
        using var src = TestStorage.Noise(400, 300, 1);
        using var doc = PdfEngine.ToDocument(src);
        Assert.Equal(src.Size, doc.Size);
        // ApplyMode mengambil alih gambar masukan (dibuang / dikembalikan), jadi beri salinan
        for (int mode = 0; mode < 4; mode++) using (var m = PdfEngine.ApplyMode((Bitmap)src.Clone(), mode)) Assert.Equal(src.Size, m.Size);
        // filter scan mengambil alih gambar masukan (alur scan selalu memberi salinan)
        Bitmap Copy() => (Bitmap)src.Clone();
        using var bright = PdfEngine.AdjustBrightnessContrast(Copy(), 40, 20);
        Assert.NotEqual(src.GetPixel(10, 10), bright.GetPixel(10, 10));
        using var rot = PdfEngine.Orient(Copy(), 90, false);
        Assert.Equal(new Size(300, 400), rot.Size);
        using var flip = PdfEngine.Orient(Copy(), 0, true);
        Assert.Equal(src.GetPixel(0, 5).ToArgb(), flip.GetPixel(399, 5).ToArgb());
        using var desk = PdfEngine.Deskew(Copy(), 3f);
        Assert.True(desk.Width >= 390);
    }

    [Fact]
    public void GalleryCompressShrinksPhotos()
    {
        string a = _t.F("besar.jpg");
        using (var big = TestStorage.Noise(3000, 2000, 3)) big.Save(a, ImageFormat.Jpeg);
        var (count, saved) = PdfEngine.CompressGalleryImages(new[] { a }, 1280, 70);
        Assert.Equal(1, count);
        Assert.True(saved > 0, $"hemat {saved}");
        var outImg = _t.OutFiles("*.jpg").Single();
        using var b = new Bitmap(outImg);
        Assert.True(Math.Max(b.Width, b.Height) <= 1280);
    }

    [Fact]
    public void TransparentSignatureAndLibrary()
    {
        using var photo = new Bitmap(300, 120);
        using (var g = Graphics.FromImage(photo))
        {
            g.Clear(Color.FromArgb(235, 232, 225));
            using var pen = new Pen(Color.FromArgb(20, 30, 90), 6);
            g.DrawBezier(pen, 20, 90, 80, 10, 160, 110, 280, 30);
        }
        using var sig = PdfEngine.ExtractTransparentSignature(photo);
        Assert.True(sig.GetPixel(5, 5).A < 30, "latar kertas jadi transparan");
        int ink = 0;
        for (int y = 0; y < sig.Height; y++) for (int x = 0; x < sig.Width; x++) if (sig.GetPixel(x, y).A > 200) ink++;
        Assert.True(ink > 200, $"goresan tinta tetap ({ink})");

        string saved = SignatureLibrary.Save("TTD Uji", sig);
        Assert.StartsWith(AppStorage.AppDataDir, saved);
        Assert.Contains(saved, SignatureLibrary.List());
        using (var loaded = SignatureLibrary.Load(saved)) Assert.NotNull(loaded);
        Assert.True(SignatureLibrary.Delete(saved));
        Assert.DoesNotContain(saved, SignatureLibrary.List());
    }

    [Fact]
    public void SignPdfStampsImageOnChosenPage()
    {
        var src = _t.TextPdf("ttd.pdf", 2);
        using var sig = new Bitmap(200, 80);
        using (var g = Graphics.FromImage(sig)) { g.Clear(Color.Transparent); g.FillRectangle(Brushes.DarkBlue, 10, 30, 180, 20); }
        string o = _t.F("ttd_out.pdf");
        PdfEngine.Sign(src, sig, 2, 2, o);
        Assert.Equal(2, Pages(o));
        using var p1 = PdfEngine.Thumbnail(o, 0, 400)!;
        using var p2 = PdfEngine.Thumbnail(o, 1, 400)!;
        static int Blue(Bitmap b) { int n = 0; for (int y = 0; y < b.Height; y += 2) for (int x = 0; x < b.Width; x += 2) { var c = b.GetPixel(x, y); if (c.B > 90 && c.R < 60 && c.G < 60) n++; } return n; }
        Assert.True(Blue(p2) > 20, "TTD di halaman 2");
        Assert.True(Blue(p1) < 5, "halaman 1 tanpa TTD");
        AssertWhitePaper(o, 0);
    }

    [Fact]
    public void WatermarkPhotoAndShadowClean()
    {
        using var src = new Bitmap(600, 400);
        using (var g = Graphics.FromImage(src)) g.Clear(Color.White);
        using var wm = DocTools.WatermarkImage(src, "TOKO MAJU", null, 0, 60);
        bool changed = false;
        for (int y = 0; y < 400 && !changed; y += 4) for (int x = 0; x < 600; x += 4) if (wm.GetPixel(x, y).ToArgb() != Color.White.ToArgb()) { changed = true; break; }
        Assert.True(changed);

        using var shadow = new Bitmap(400, 300);
        using (var g = Graphics.FromImage(shadow))
        using (var lg = new System.Drawing.Drawing2D.LinearGradientBrush(new Rectangle(0, 0, 400, 300), Color.FromArgb(150, 150, 150), Color.FromArgb(235, 235, 235), 0f))
            g.FillRectangle(lg, 0, 0, 400, 300);
        using var clean = DocFilter.Clean(shadow);
        Assert.True(clean.GetPixel(20, 150).GetBrightness() > shadow.GetPixel(20, 150).GetBrightness() + 0.1f, "bayangan diputihkan");
    }

    [Fact]
    public void ScanDetectsPaperAndExportsAllFormats()
    {
        // kertas putih miring di atas meja gelap
        string photo = _t.F("scan.jpg");
        using (var bmp = new Bitmap(1200, 900))
        {
            using var g = Graphics.FromImage(bmp);
            g.Clear(Color.FromArgb(60, 45, 35));
            g.FillRectangle(Brushes.White, 300, 150, 600, 600);
            using var f = new Font("Arial", 40);
            g.DrawString("SURAT JALAN 2026", f, Brushes.Black, 340, 300);
            bmp.Save(photo, ImageFormat.Jpeg);
        }
        using (var img = new Bitmap(photo))
        {
            var crop = ScanAi.DetectCrop(img);
            Assert.NotNull(crop);
            Assert.InRange(crop!.Value.X, 0.20f, 0.30f);
            Assert.InRange(crop.Value.Width, 0.45f, 0.55f);
        }
        var page = new ScanPage(photo) { Crop = new RectangleF(0.3f, 0.1f, 0.4f, 0.8f) };   // potongan tegak
        var pages = new[] { page };
        var a4 = PdfEngine.ASPECTS.First(x => x.Name == "A4");
        string pdf = Path.Combine(AppStorage.OutDir, "scan.pdf");
        PdfEngine.ExportPdf(pages, pdf, 0, 0, 0, 1, a4, ocr: false, password: null);
        var pg = PdfToolsX.OpenPdf(pdf).Pages().Single();
        Assert.Equal(210f / 297f, pg.Width / pg.Height, 2);

        string locked = Path.Combine(AppStorage.OutDir, "scan_kunci.pdf");
        PdfEngine.ExportPdf(pages, locked, 0, 0, 0, 1, a4, ocr: false, password: "rahasia");
        Assert.True(PdfRenderer.IsEncrypted(locked));

        string docx = Path.Combine(AppStorage.OutDir, "scan.docx");
        PdfEngine.ExportDocx(pages, docx, 0, 0, 0, asImage: true, a4);
        using (var z = ZipFile.OpenRead(docx)) Assert.Contains(z.Entries, e => e.FullName.StartsWith("word/media/"));

        Assert.Equal(1, PdfEngine.ExportJpg(pages, "scan_jpg", 0, 0, 0, 1, a4));
    }

    [Fact]
    public void KtpFrontBackOnOneA4()
    {
        var front = new ScanPage(_t.Image("ktp1.jpg", Color.LightBlue, 856, 540));
        var back = new ScanPage(_t.Image("ktp2.jpg", Color.LightPink, 856, 540));
        string o = _t.F("ktp.jpg");
        var combined = PdfEngine.RenderKtpA4(front, back, 1600, 0, 0, o);
        Assert.True(File.Exists(o));
        using var bmp = new Bitmap(o);
        Assert.True(bmp.Height > bmp.Width, "lembar A4 tegak");
    }

    [Fact]
    public void ReceiptAndDocumentSummaryParsing()
    {
        var s = PdfEngine.ExtractDocSummary("Kontrak No. 45/KTR/2026 tanggal 12 Desember 2026 sebesar Rp 2.500.000 harus dibayar.");
        Assert.Contains(s.Amounts, a => a.Contains("2.500.000"));
        Assert.DoesNotContain(s.Amounts, a => a.Trim() == "2026");   // tahun bukan jumlah uang
        Assert.Contains(s.Dates, d => d.Contains("2026"));
        Assert.NotEmpty(s.Numbers);
        Assert.NotEqual("", PdfEngine.TranslateDocText("invoice total date", toIndonesian: true));
    }

    // ============================================================ TANDA TANGAN & KEAMANAN

    [Fact]
    public void PasswordPdfNeedsPasswordAndKeepsText()
    {
        var src = _t.TextPdf("kunci.pdf", 1);
        string o = _t.F("kunci_out.pdf");
        PdfToolsX.LockLossless(src, o, "abc123", "pemilik", new PdfSave.Perms());
        Assert.True(PdfRenderer.IsEncrypted(o));
        Assert.True(PdfEngine.IsLocked(o));
        var opened = PdfFile.Open(o, "abc123");
        Assert.Contains("Halaman 1", PdfLayout.ReadText(opened, opened.Pages()[0]));
        Assert.Equal(PdfOpenStatus.WrongPassword, PdfRenderer.Unlock(o, "salah"));
        Assert.Equal(PdfOpenStatus.Ok, PdfRenderer.Unlock(o, "abc123"));
        Assert.Equal(1, PdfEngine.PageCount(o));
        PdfRenderer.Forget(o);
    }

    [Fact]
    public void RestrictPermissionsBlocksCopyAndPrint()
    {
        var src = _t.TextPdf("izin.pdf", 1);
        string o = _t.F("izin_out.pdf");
        PdfToolsX.RestrictPermissions(src, o, canCopy: false, canPrint: false, canModify: false);
        var f = PdfFile.Open(o);
        Assert.True(f.Encrypted);
        Assert.False(f.CanExtract);
        Assert.False(f.CanPrint);
        Assert.False(f.CanModify);
        Assert.False(PdfEngine.IsLocked(o), "tetap bisa dibuka tanpa password");
    }

    [Fact]
    public void ProtectedDocumentNeedsAccessCode()
    {
        var src = _t.TextPdf("lindung.pdf", 1);
        string o = _t.F("lindung_terlindungi.pdf");
        string code = SecurePackage.GenerateAccessCode();
        PdfToolsX.ProtectDocument(src, o, true, "", canCopy: false, canPrint: true, canModify: false, "guru123", code);
        Assert.True(ProtectedDoc.IsProtected(o));
        Assert.True(ProtectedDoc.VerifyEditPassword(File.ReadAllBytes(o), "guru123", code));
        Assert.False(ProtectedDoc.VerifyEditPassword(File.ReadAllBytes(o), "salah", code));
    }

    [Fact]
    public void VaultEncryptsDecryptsWithPin()
    {
        VaultManager.IterationsOverride = 2_000;
        try
        {
            Assert.False(VaultManager.HasPin());
            using (VaultManager.CreateVault("Rahasia2468")) { }
            Assert.True(VaultManager.HasPin());
            Assert.Throws<VaultPinException>(() => VaultManager.Unlock("1111"));
            using var vault = VaultManager.Unlock("Rahasia2468");

            string secret = _t.F("rahasia.txt");
            File.WriteAllText(secret, "Nomor rekening 123-456");
            string enc = VaultManager.EncryptFile(vault, secret);
            Assert.StartsWith(AppStorage.VaultDir, enc);
            Assert.DoesNotContain("123-456", File.ReadAllText(enc));
            var listed = VaultManager.ListEncryptedFiles();
            Assert.Single(listed);
            Assert.Equal("rahasia.txt", VaultManager.DisplayName(listed[0]));
            string back = _t.F("kembali.txt");
            VaultManager.DecryptFile(vault, enc, back);
            Assert.Equal("Nomor rekening 123-456", File.ReadAllText(back));

            // berkas brankas yang dirusak ditolak (AES-GCM terautentikasi)
            var bytes = File.ReadAllBytes(enc); bytes[^5] ^= 0xFF; File.WriteAllBytes(enc, bytes);
            Assert.ThrowsAny<Exception>(() => VaultManager.DecryptFile(vault, enc, _t.F("rusak.txt")));
        }
        finally { VaultManager.IterationsOverride = 0; }
    }

    [Fact]
    public void BarcodesFollowStandards()
    {
        // EAN-13: digit periksa 8999999 0 0 1 2 3 → contoh resmi GS1 "400638133393" → 1
        Assert.Equal("4006381333931", Barcode1D.Ean13Digits("400638133393"));
        var ean = Barcode1D.Ean13Pattern("4006381333931");
        Assert.Equal(95, ean.Length);
        Assert.StartsWith("101", ean);
        Assert.EndsWith("101", ean);
        var c128 = Barcode1D.Code128Pattern("DEPUP-01");
        Assert.EndsWith("1100011101011", c128);
        Assert.Equal(0, (c128.Length - 13) % 11);
        using var bmp = Barcode1D.Render("DEPUP-01", Barcode1D.Format.Code128);
        Assert.True(bmp.Width > 100);
    }

    // ============================================================ USAHA & UMKM

    [Fact]
    public void InvoiceTotalsAndOutputs()
    {
        var items = new List<InvoiceItem> { new("Kopi", 2, 15000), new("Roti", 3, 8000) };
        Assert.Equal("Rp 54.000", BizGenerators.Rupiah(items.Sum(i => i.Total)));
        string pdf = _t.F("nota.pdf");
        BizGenerators.InvoicePdf(pdf, "Toko Pagi", "INV-001", "28/11/2026", "Bu Sari", items, null);
        string text = TestStorage.PdfText(pdf);
        Assert.Contains("Toko Pagi", text);
        Assert.Contains("54.000", text);
        Assert.Contains("Kopi", text);
        var grid = BizGenerators.InvoiceGrid("Toko Pagi", "INV-001", "28/11/2026", "Bu Sari", items);
        Assert.Contains(grid, r => r.Any(c => c.Contains("54.000") || c == "54000"));
        string x = _t.F("nota.xlsx");
        XlsxWriter.Write(x, "Nota", grid);
        Assert.NotNull(OfficeReader.ReadXlsx(x));
    }

    [Fact]
    public void CatalogScheduleTagsIdPhotoChart()
    {
        string img = _t.Image("produk.jpg", Color.Orange);
        string cat = _t.F("katalog.pdf");
        Assert.True(BizGenerators.CatalogPdf(cat, "Katalog Kue", "0812-0000", new[]
        {
            new CatalogItem("Bolu", "Rp 50.000", "Bolu pandan", img), new CatalogItem("Brownies", "Rp 60.000", "Cokelat", null)
        }) >= 1);
        Assert.Contains("Brownies", TestStorage.PdfText(cat));

        var tasks = new[] { new ScheduleTask("Senin", "Belanja bahan", "pagi"), new ScheduleTask("Selasa", "Produksi", "") };
        string sch = _t.F("jadwal.pdf");
        BizGenerators.SchedulePdf(sch, "Jadwal Minggu Ini", "Toko Pagi", tasks);
        Assert.Contains("Belanja bahan", TestStorage.PdfText(sch));
        Assert.Contains(BizGenerators.ScheduleGrid("J", "O", tasks), r => r.Contains("Produksi"));

        string tag = _t.F("label.pdf");
        BizGenerators.PriceTagSheetPdf(tag, "Gula 1 kg", "Rp 18.000", Barcode1D.Ean13Digits("899123456789"), Barcode1D.Format.Ean13);
        Assert.Contains("Gula 1 kg", TestStorage.PdfText(tag));
        using (var tb = BizGenerators.PriceTagBitmap("Gula", "Rp 18.000", "GULA-01", Barcode1D.Format.Code128)) Assert.True(tb.Width > 100);

        using var face = new Bitmap(600, 800);
        using (var g = Graphics.FromImage(face)) { g.Clear(Color.White); g.FillEllipse(Brushes.Peru, 200, 200, 200, 260); }
        using var cropped = BizGenerators.CropRatio(face, 3, 4);
        Assert.Equal(0.75f, cropped.Width / (float)cropped.Height, 2);
        using var red = BizGenerators.ChangeBackground(cropped, Color.Red);
        Assert.Equal(Color.Red.ToArgb(), red.GetPixel(2, 2).ToArgb());
        string idp = _t.F("pasfoto.pdf");
        Assert.True(BizGenerators.IdPhotoSheetPdf(idp, red, 3, 4) >= 4);

        var rows = new List<IReadOnlyList<string>> { new[] { "Bulan", "Omzet" }, new[] { "Jan", "100" }, new[] { "Feb", "250" } };
        var series = BizGenerators.ExtractSeries(rows);
        Assert.Equal(2, series.Count);
        Assert.Equal(250f, series[1].Value);
        for (int type = 0; type < 3; type++) using (var chart = BizGenerators.ChartBitmap(series, type, "Omzet")) Assert.Equal(1600, chart.Width);
        string chartPdf = _t.F("grafik.pdf");
        BizGenerators.ChartPdf(chartPdf, series, 0, "Omzet");
        Assert.Equal(1, Pages(chartPdf));
    }

    [Fact]
    public void BusinessCardAndTableOcrParsing()
    {
        var card = DocTools.ParseCard("Andi Pratama\nManajer Penjualan\nPT Maju Jaya\n0812-3456-7890\nandi@majujaya.co.id\nwww.majujaya.co.id");
        Assert.Equal("Andi Pratama", card.Name);
        Assert.Contains("0812", card.Phone);
        Assert.Equal("andi@majujaya.co.id", card.Email);
        string vcf = DocTools.Vcf(card);
        Assert.Contains("BEGIN:VCARD", vcf);
        Assert.Contains("FN:Andi Pratama", vcf);
        Assert.Contains("END:VCARD", vcf);

        var words = new List<OcrLine>
        {
            new("Nama", new Rectangle(10, 10, 60, 20)), new("Harga", new Rectangle(300, 10, 60, 20)),
            new("Kopi", new Rectangle(10, 50, 60, 20)), new("15000", new Rectangle(300, 50, 60, 20)),
        };
        var grid = DocTools.WordsToGrid(words, 400);
        Assert.Equal(2, grid.Count);
        Assert.Equal(new[] { "Kopi", "15000" }, grid[1].ToArray());
    }

    [Fact]
    public void OcrReadsPrintedText()
    {
        using var bmp = new Bitmap(1200, 300);
        using (var g = Graphics.FromImage(bmp))
        {
            g.Clear(Color.White);
            g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.AntiAlias;
            using var f = new Font("Arial", 64, FontStyle.Bold, GraphicsUnit.Pixel);
            g.DrawString("FAKTUR PAJAK 2026", f, Brushes.Black, 40, 100);
        }
        PdfEngine.ClearOcrError();
        var page = PdfEngine.RunOcr(bmp);
        if (PdfEngine.LastOcrError != null) return;   // PC tanpa paket bahasa OCR: fitur memberi pesan, bukan crash
        Assert.Contains("FAKTUR", page.Text.ToUpperInvariant());
        Assert.Contains("2026", page.Text);
    }

    // ============================================================ PENYIMPANAN, RIWAYAT, SEMATAN

    [Fact]
    public void StorageRecentPinBookmarkRename()
    {
        Assert.StartsWith(_t.Root, AppStorage.OutDir);
        string a = _t.TextPdf("riwayat.pdf", 1);
        AppStorage.AddRecent(a);
        Assert.Contains(AppStorage.Config.RecentFiles, r => r.FilePath == a);
        Assert.True(AppStorage.TogglePin(a));
        Assert.True(AppStorage.IsPinned(a));
        Assert.False(AppStorage.TogglePin(a));
        AppStorage.SetBookmark(a, true);
        AppStorage.RemoveRecent(a);

        string n1 = AppStorage.NamedOut("Laporan Kas", "pdf");
        File.WriteAllText(n1, "x");
        string n2 = AppStorage.NamedOut("Laporan Kas", "pdf");
        Assert.NotEqual(n1, n2);
        Assert.Equal("Laporan Kas.pdf", Path.GetFileName(n1));
        Assert.Equal("dokumen.pdf", Path.GetFileName(AppStorage.NamedOut("///", "pdf")));

        string? renamed = AppStorage.RenameFile(n1, "Laporan Baru");
        Assert.NotNull(renamed);
        Assert.True(File.Exists(renamed));
        Assert.False(File.Exists(n1));

        foreach (var ext in new[] { ".pdf", ".docx", ".xlsx", ".pptx", ".csv", ".txt", ".png" })
            Assert.True(AppStorage.IsSupportedDocument("x" + ext), ext);
        Assert.False(AppStorage.IsSupportedDocument("x.exe"));
        Assert.EndsWith("KB", AppStorage.FmtSize(1536));
        Assert.EndsWith("MB", AppStorage.FmtSize(5L << 20));
    }
}
