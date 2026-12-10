using System.Drawing;
using System.Drawing.Imaging;
using System.Reflection;
using System.Windows.Forms;
using DepupOfficeDesktop.Controls;
using DepupOfficeDesktop.Core;
using DepupOfficeDesktop.Forms;
using Xunit;
using Xunit.Abstractions;
using static DepupOfficeDesktop.Tests.UiRobot;

namespace DepupOfficeDesktop.Tests;

/// <summary>
/// Menjalankan SETIAP alur fitur di jendela utama seperti pengguna: memilih berkas di dialog Windows, mengisi dialog aplikasi,
/// menekan tombol utama, lalu memeriksa berkas hasil &amp; memastikan tidak ada pesan galat.
/// </summary>
[Collection(StorageCollection.Name)]
public sealed class AllFlowsUiTests(ITestOutputHelper output)
{
    private const BindingFlags Any = BindingFlags.Instance | BindingFlags.NonPublic | BindingFlags.Public;

    private sealed record Case(string Flow, Func<Fixtures, Step[]> Script, string OutPattern = "*", int MinNew = 1, object?[]? Args = null, Func<Fixtures, object?[]>? ArgsOf = null,
        int MaxNew = int.MaxValue, string? Toast = null);

    public sealed class Fixtures
    {
        public required string Pdf, Pdf2, PhotoPdf, Jpg, Jpg2, Png, Docx, Xlsx, Csv, Pptx, Exe, Signature, Face, Card, Table, ScanPdf, BlankPdf;
    }

    private static Fixtures MakeFixtures(TestStorage t)
    {
        string Exe()
        {
            var c = new PdfCanvas(); c.Text("Isi PDF dalam EXE", 60, 80, 20, Color.Black); var pdf = c.ToBytes();
            var pe = new byte[0x300]; pe[0] = (byte)'M'; pe[1] = (byte)'Z'; BitConverter.GetBytes(0x40).CopyTo(pe, 0x3C);
            pe[0x40] = (byte)'P'; pe[0x41] = (byte)'E'; BitConverter.GetBytes((ushort)1).CopyTo(pe, 0x46);
            BitConverter.GetBytes(0x100).CopyTo(pe, 0x40 + 24 + 16); BitConverter.GetBytes(0x200).CopyTo(pe, 0x40 + 24 + 20);
            string p = t.F("buku.exe"); File.WriteAllBytes(p, pe.Concat(pdf).ToArray()); return p;
        }
        string Sig()
        {
            string p = t.F("ttd.png");
            using var b = new Bitmap(500, 200);
            using (var g = Graphics.FromImage(b)) { g.Clear(Color.FromArgb(240, 238, 232)); using var pen = new Pen(Color.Navy, 8); g.DrawBezier(pen, 30, 150, 120, 20, 300, 190, 470, 40); }
            b.Save(p, ImageFormat.Png); return p;
        }
        string Face()
        {
            string p = t.F("wajah.jpg");
            using var b = new Bitmap(600, 800);
            using (var g = Graphics.FromImage(b)) { g.Clear(Color.FromArgb(30, 90, 200)); g.FillEllipse(Brushes.Peru, 180, 180, 240, 300); g.FillRectangle(Brushes.DimGray, 120, 520, 360, 280); }
            b.Save(p, ImageFormat.Jpeg); return p;
        }
        string Card()
        {
            string p = t.F("kartu.png");
            using var b = new Bitmap(1400, 800);
            using (var g = Graphics.FromImage(b))
            {
                g.Clear(Color.White);
                using var f1 = new Font("Arial", 64, FontStyle.Bold, GraphicsUnit.Pixel); using var f2 = new Font("Arial", 44, GraphicsUnit.Pixel);
                g.DrawString("Andi Pratama", f1, Brushes.Black, 80, 120);
                g.DrawString("0812-3456-7890", f2, Brushes.Black, 80, 300);
                g.DrawString("andi@majujaya.co.id", f2, Brushes.Black, 80, 400);
            }
            b.Save(p, ImageFormat.Png); return p;
        }
        string Table()
        {
            string p = t.F("tabel.png");
            using var b = new Bitmap(1400, 600);
            using (var g = Graphics.FromImage(b))
            {
                g.Clear(Color.White);
                using var f = new Font("Arial", 48, GraphicsUnit.Pixel);
                string[,] cells = { { "Barang", "Harga" }, { "Kopi", "15000" }, { "Roti", "8000" } };
                for (int r = 0; r < 3; r++) for (int c = 0; c < 2; c++) g.DrawString(cells[r, c], f, Brushes.Black, 80 + c * 700, 80 + r * 150);
            }
            b.Save(p, ImageFormat.Png); return p;
        }
        var deck = SlideDeck.Create(SlideDeck.TEMPLATE_SCHOOL);
        string pptx = t.F("slide.pptx"); deck.Save(pptx);
        string csv = t.F("omzet.csv"); File.WriteAllText(csv, "Bulan,Omzet\nJan,100\nFeb,250\nMar,180\n");
        return new Fixtures
        {
            Pdf = t.TextPdf("laporan.pdf", 4), Pdf2 = t.TextPdf("lampiran.pdf", 2, "Lampiran"), PhotoPdf = t.PhotoPdf("foto.pdf", 2),
            Jpg = t.Image("foto1.jpg", Color.SteelBlue, text: "FOTO SATU"), Jpg2 = t.Image("foto2.jpg", Color.Orange), Png = t.Image("logo.png", Color.SeaGreen, 400, 400),
            Docx = t.Docx("surat.docx", "Surat Undangan", "Dengan hormat, kami mengundang Bapak/Ibu."),
            Xlsx = t.Xlsx("omzet.xlsx", new[] { new[] { "Bulan", "Omzet" }, new[] { "Jan", "100" }, new[] { "Feb", "250" } }),
            Csv = csv, Pptx = pptx, Exe = Exe(), Signature = Sig(), Face = Face(), Card = Card(), Table = Table(),
            ScanPdf = ScanPdf(), BlankPdf = BlankPdf(),
        };
        string ScanPdf()
        {
            string img = t.Image("halaman_pindai.png", Color.White, 1240, 1754, text: "SURAT TUGAS 2026");
            string p = t.F("pindaian.pdf"); PdfEngine.ImagesToPdf(new[] { img }, p); return p;
        }
        string BlankPdf()
        {
            var c = new PdfCanvas(); c.Text("Halaman isi", 60, 80, 20, Color.Black); c.NewPage(); c.NewPage(); c.Text("Penutup", 60, 80, 20, Color.Black);
            string p = t.F("ada_kosong.pdf"); File.WriteAllBytes(p, c.ToBytes()); return p;
        }
    }

    private static Step Primary(string note = "klik tombol utama") => new OnForm(f =>
    {
        var b = f.AcceptButton as Button ?? All(f).OfType<Button>().FirstOrDefault(x => x.Visible && x.Enabled
            && !System.Text.RegularExpressions.Regex.IsMatch(x.Text, "kamera|cetak|print|hapus|explorer|brankas|batal|tutup", System.Text.RegularExpressions.RegexOptions.IgnoreCase)
            && x.BackColor.GetSaturation() > 0.15f && x.BackColor.GetBrightness() is > 0.15f and < 0.72f);
        if (b == null) return false;
        Press(b);
        return true;
    }, note);

    /// <summary>Goreskan tanda tangan di pad seperti mouse sungguhan.</summary>
    private static bool DrawSignature(Form f)
    {
        var pad = All(f).OfType<SignaturePadControl>().FirstOrDefault();
        if (pad == null) return false;
        var flags = BindingFlags.Instance | BindingFlags.NonPublic;
        void Mouse(string name, int x, int y) => typeof(SignaturePadControl).GetMethod(name, flags)!
            .Invoke(pad, new object[] { new MouseEventArgs(MouseButtons.Left, 1, x, y, 0) });
        Mouse("OnMouseDown", 30, 120);
        for (int i = 1; i <= 20; i++) Mouse("OnMouseMove", 30 + i * 18, 120 - (int)(60 * Math.Sin(i / 3.0)));
        Mouse("OnMouseUp", 390, 80);
        return !pad.IsEmpty;
    }

    /// <summary>Kompres PDF: "Ukuran lain…" dengan batas separuh ukuran berkas, supaya kompresi sungguhan berjalan.</summary>
    private static Step CompressBelow(string pdf) => new OnForm(f =>
    {
        var target = All(f).OfType<ComboBox>().FirstOrDefault(c => c.Items.Count == 6);
        var size = All(f).OfType<NumericUpDown>().FirstOrDefault();
        if (target == null || size == null) return false;
        target.SelectedIndex = 4;
        size.Value = Math.Clamp(new FileInfo(pdf).Length / 2000, size.Minimum, size.Maximum);
        return true;
    }, "pilih ukuran lain di bawah ukuran berkas");

    private static Step ClickText(string pattern) => new OnForm(f => Click(f, pattern), "klik «" + pattern + "»");

    private static readonly Case[] Cases =
    {
        new("MergePdfFlow", x => new[] { new Files(x.Pdf, x.Pdf2), Primary() }, "*.pdf"),
        new("SplitPdfFlow", x => new[] { new Files(x.Pdf), Primary() }, "*.pdf"),
        new("OrganizePdfFlow", x => new[] { new Files(x.Pdf), Primary() }, "*.pdf"),
        new("ExtractPdfImagesFlow", x => new Step[] { new Files(x.PhotoPdf) }, "*.jpg"),
        new("CompressPdfFlow", x => new[] { new Files(x.PhotoPdf), CompressBelow(x.PhotoPdf), Primary() }, "*.pdf"),
        // berkas sudah di bawah batas: diberi tahu, tanpa salinan kembar di Hasil olahan
        new("CompressPdfFlow", x => new[] { new Files(x.Pdf), Primary() }, "*.pdf", MinNew: 0, MaxNew: 0, Toast: "sudah di bawah"),
        new("BatchImagesToPdfFlow", x => new Step[] { new Files(x.Jpg, x.Jpg2) }, "*.pdf", 2),
        new("CompressGalleryImagesFlow", x => new Step[] { new Files(x.Jpg, x.Jpg2) }, "*.jpg"),
        new("ImagesToSinglePdfFlow", x => new[] { new Files(x.Jpg, x.Png), Primary() }, "*.pdf"),
        new("ExtractTransparentSignatureFlow", x => new Step[] { new Files(x.Signature) }, "*.png"),
        new("SignExistingPdfFlow", x => new[] { new Files(x.Pdf), new OnForm(DrawSignature, "gambar tanda tangan"), Primary() }, "*.pdf"),
        new("ProtectedDocFlow", x => new[] { new Files(x.Pdf), new OnForm(f => Type(f, 1, "Guru#2026kuat"), "isi password edit guru"), Primary() }, "*.pdf"),
        new("PageNumberFlow", x => new[] { new Files(x.Pdf), Primary() }, "*.pdf"),
        new("WatermarkPdfFlow", x => new[] { new Files(x.Pdf), Primary() }, "*.pdf"),
        new("RestrictPdfFlow", x => new[] { new Files(x.Pdf), Primary() }, "*.pdf"),
        new("PasswordPdfFlow", x => new[] { new Files(x.Pdf), new OnForm(f => Type(f, 0, "rahasia1") && Type(f, 1, "rahasia1"), "isi password"), Primary() }, "*.pdf"),
        new("UniversalMergeFlow", x => new[] { new Files(x.Pdf, x.Jpg), Primary() }, "*.pdf"),
        new("PdfToWordFlow", x => new Step[] { new Files(x.Pdf) }, "*.docx"),
        new("ExeToPdfFlow", x => new Step[]
        {
            new OnForm(f => All(f).OfType<CheckBox>().FirstOrDefault() is { } c && (c.Checked = true), "centang pernyataan hak"),
            Primary("Lanjutkan"), new Files(x.Exe)
        }, "*.pdf"),
        new("SlideshowFlow", x => new Step[] { new Files(x.Pptx) }, "*", 0),
        new("InvoiceFlow", x => new[] { Primary() }, "*.pdf"),
        new("CatalogFlow", x => new[] { new OnForm(f =>
        {
            var g = All(f).OfType<DataGridView>().FirstOrDefault();
            if (g == null) return false;
            g.Rows.Add("Bolu Pandan", "Rp 50.000", "Lembut, tanpa pengawet", "");
            g.Rows.Add("Brownies", "Rp 60.000", "Cokelat pekat", "");
            return true;
        }, "isi 2 produk"), Primary() }, "*.pdf"),
        new("ScheduleFlow", x => new[] { Primary() }, "*.pdf"),
        new("PriceTagFlow", x => new[] { Primary() }, "*.pdf"),
        new("IdPhotoFlow", x => new[] { new Files(x.Face), Primary() }, "*.pdf"),
        new("ChartFlow", x => new[] { new Files(x.Xlsx), Primary() }, "*.pdf"),
        new("TableToExcelFlow", x => new[] { new Files(x.Table), Primary() }, "*.xlsx"),
        new("BusinessCardFlow", x => new[] { new Files(x.Card), Primary() }, "*.vcf"),
        new("BatchWatermarkFlow", x => new[] { new Files(x.Jpg, x.Jpg2), Primary() }, "*", 2),
        new("ShadowRemoverFlow", x => new[] { new Files(x.Jpg), Primary() }, "*"),
        new("GlobalSearchFlow", x => new[] { new OnForm(f => Type(f, 0, "Halaman"), "isi kata kunci"), Primary() }, "*", 0),
        new("SummarizerFlow", x => new[] { new Files(x.Pdf), Primary() }, "*.pdf"),
        new("SearchablePdfFlow", x => new[] { new Files(x.ScanPdf), Primary() }, "*.pdf"),
        new("RemoveBlankPagesFlow", x => new[] { new Files(x.BlankPdf), Primary() }, "*.pdf"),
        new("PdfToJpgFlow", x => new[] { new Files(x.Pdf), Primary() }, "*.jpg"),
        new("OfficeToPdfFlow", x => new Step[] { new Files(x.Docx) }, "*", 0),   // membuka Reader; ekspor PDF diuji di ViewerTests
        new("SaveDocumentCopyFlow", x => new[] { new Files(x.Docx) }, "*.docx"),
        new("StartScanFlow", x => new[] { ClickText("Impor foto"), new Files(x.Jpg), Primary("buka ekspor"), Primary("ekspor PDF") }, "*.pdf", 1, new object?[] { null, false }),
        new("QuickPrintFlow", x => new Step[] { new Files(x.Pdf) }, "*", 0),
        new("StartPdfEditorFlow", x => new Step[] { new Files(x.Pdf) }, "*", 0, new object?[] { false }),
        new("OpenFromLinkFlow", x => new[] { new OnForm(f => Type(f, 0, "https://127.0.0.1:9/tidak-ada.pdf"), "isi link"), Primary() }, "*", 0, new object?[] { null }),
        new("QuickTextToPdfDialog", x => new[] { new OnForm(f => Type(f, 0, "Notulen") && Type(f, 1, "Catatan uji\r\nBaris kedua"), "isi judul & teks"), Primary() }, "*.pdf"),
    };

    /// <summary>Alur yang memang berakhir dengan pesan galat (mis. link yang tidak bisa dihubungi).</summary>
    private static readonly HashSet<string> ExpectsError = new() { "OpenFromLinkFlow" };

    [Fact]
    public void EveryFlowRunsLikeAUser()
    {
        var report = new List<string>();
        var failures = new List<string>();
        Exception? err = null;
        var th = new Thread(() =>
        {
            try
            {
                using var t = new TestStorage();
                Application.EnableVisualStyles();
                Theme.Init();
                Theme.SetMode(Theme.MODE_LIGHT);
                var fx = MakeFixtures(t);
                using var main = new MainForm { StartPosition = FormStartPosition.Manual, Location = new Point(0, 0), Size = new Size(1280, 860) };
                main.Show();
                for (int k = 0; k < 20; k++) { Application.DoEvents(); Thread.Sleep(10); }
                using var robot = new UiRobot();
                var only = Environment.GetEnvironmentVariable("DEPUP_FLOW_ONLY");
                foreach (var c in Cases.Where(c => string.IsNullOrEmpty(only) || only.Split(',').Contains(c.Flow)))
                {
                    var before = t.OutFiles(c.OutPattern).ToHashSet();
                    robot.Reset();
                    robot.Script(c.Script(fx));
                    var args = c.ArgsOf?.Invoke(fx) ?? c.Args ?? Array.Empty<object?>();
                    var m = typeof(MainForm).GetMethods(Any).FirstOrDefault(x => x.Name == c.Flow && x.GetParameters().Length == args.Length);
                    string outcome;
                    try
                    {
                        if (m == null) throw new MissingMethodException(c.Flow);
                        robot.Run(() => m.Invoke(main, args));
                        outcome = "ok";
                    }
                    catch (TargetInvocationException ex) { outcome = "EXCEPTION " + ex.InnerException; }
                    catch (Exception ex) { outcome = "EXCEPTION " + ex; }
                    for (int k = 0; k < 10; k++) { Application.DoEvents(); Thread.Sleep(10); }
                    var created = t.OutFiles(c.OutPattern).Where(f => !before.Contains(f)).ToList();
                    var problems = new List<string>();
                    if (outcome != "ok") problems.Add(outcome);
                    if (robot.Pending > 0) problems.Add($"{robot.Pending} langkah skenario tidak terpakai (dialog yang diharapkan tidak muncul)");
                    if (created.Count < c.MinNew) problems.Add($"berkas hasil {created.Count} < {c.MinNew}");
                    if (created.Count > c.MaxNew) problems.Add($"berkas hasil {created.Count} > {c.MaxNew}");
                    if (c.Toast != null) lock (robot.Shell) if (!robot.Toasts.Any(s => s.Contains(c.Toast, StringComparison.Ordinal))) problems.Add($"pemberitahuan «{c.Toast}» tidak muncul");
                    if (!ExpectsError.Contains(c.Flow) && robot.ErrorMessages.Any()) problems.Add("pesan galat: " + string.Join(" / ", robot.ErrorMessages));
                    if (ExpectsError.Contains(c.Flow) && !robot.ErrorMessages.Any()) problems.Add("galat yang diharapkan tidak muncul");
                    foreach (var f in created.Where(f => f.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase)))
                        try { if (PdfEngine.PageCount(f) < 1 && !ProtectedDoc.IsProtected(f) && !PdfRenderer.IsEncrypted(f)) problems.Add($"{Path.GetFileName(f)} tidak terbaca"); }
                        catch (Exception ex) { problems.Add($"{Path.GetFileName(f)}: {ex.Message}"); }
                    if (problems.Count > 0) failures.Add($"{c.Flow}: {string.Join("; ", problems)}");
                    report.Add($"### {c.Flow}: {outcome} | sisa skenario {robot.Pending} | baru: {string.Join(", ", created.Select(Path.GetFileName))}");
                    report.AddRange(robot.Log.Select(l => "    " + l));
                    lock (robot.Shell) { report.AddRange(robot.Shell.Select(s => "    shell " + s)); report.AddRange(robot.Toasts.Select(s => "    toast " + s)); }
                }
                main.Close();
            }
            catch (Exception ex) { err = ex; }
        });
        th.SetApartmentState(ApartmentState.STA);
        th.Start();
        th.Join();
        string text = string.Join("\n", report);
        output.WriteLine(text);
        if (Environment.GetEnvironmentVariable("DEPUP_FLOW_REPORT") is { Length: > 0 } rp) File.WriteAllText(rp, text);
        if (err != null) throw err;
        Assert.True(failures.Count == 0, "Alur bermasalah:\n" + string.Join("\n", failures) + "\n\n" + text);
    }
}
