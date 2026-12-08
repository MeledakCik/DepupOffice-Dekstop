using System.Drawing;
using System.Reflection;
using System.Text;
using System.Windows.Forms;
using DepupOfficeDesktop.Core;
using DepupOfficeDesktop.Forms;
using Xunit;

namespace DepupOfficeDesktop.Tests;

/// <summary>
/// Simpan Editor PDF tanpa render ulang: halaman asli tetap (teks bisa dibaca), perubahan ditulis di atasnya, halaman tanpa
/// perubahan identik byte-demi-byte, dan halaman dengan area ditutup benar-benar kehilangan isi lamanya di seluruh berkas.
/// </summary>
[Collection(StorageCollection.Name)]
public sealed class PdfEditSaveTests : IDisposable
{
    private readonly TestStorage _t = new();
    public void Dispose() => _t.Dispose();

    private const BindingFlags Any = BindingFlags.Instance | BindingFlags.NonPublic;

    private static void Sta(Action body)
    {
        Exception? err = null;
        var th = new Thread(() => { try { body(); } catch (Exception ex) { err = ex; } });
        th.SetApartmentState(ApartmentState.STA);
        th.Start(); th.Join();
        if (err != null) throw err;
    }

    private static string Text(PdfFile f, int page) => PdfLayout.ReadText(f, f.Pages()[page]);

    private static string Contents(PdfFile f, int page)
    {
        var c = f.Res(f.Pages()[page].Dict["Contents"]);
        var parts = c is List<object?> l ? l.Select(f.Res).ToList() : new List<object?> { c };
        var sb = new StringBuilder();
        foreach (var part in parts)
            if (part is PStream s) sb.Append(Pdf.Latin1.GetString(f.Decode(s, null))).Append('\n');
        return sb.ToString();
    }

    /// <summary>Semua teks di berkas: isi aliran (sudah diurai) dan setiap string di objek mana pun.</summary>
    private static string Everything(PdfFile f)
    {
        var sb = new StringBuilder();
        void Walk(object? o, int depth)
        {
            if (depth > 40) return;
            switch (o)
            {
                case PStr s: sb.Append(Pdf.Latin1.GetString(s.B)).Append('\n'); break;
                case PDict d: foreach (var v in d.M.Values) Walk(v, depth + 1); break;
                case List<object?> l: foreach (var v in l) Walk(v, depth + 1); break;
                case PStream st:
                    Walk(st.Dict, depth + 1);
                    try { sb.Append(Pdf.Latin1.GetString(f.Decode(st, new HashSet<string> { "DCTDecode" }))).Append('\n'); } catch { }
                    break;
            }
        }
        foreach (int n in f.ObjectNumbers()) Walk(f.Obj(n), 0);
        return sb.ToString();
    }

    private static Bitmap SignatureBitmap()
    {
        var bmp = new Bitmap(120, 40, System.Drawing.Imaging.PixelFormat.Format32bppArgb);
        using var g = Graphics.FromImage(bmp);
        g.Clear(Color.Transparent);
        using var pen = new Pen(Color.DarkBlue, 4f);
        g.DrawBezier(pen, 5, 30, 40, 0, 70, 40, 115, 10);
        return bmp;
    }

    [Fact]
    public void LayerKeepsOriginalPageAndCopiesUntouchedPagesAsIs()
    {
        string src = _t.TextPdf("kontrak.pdf", 3);
        string outPath = _t.F("kontrak_edit.pdf");
        var f = PdfToolsX.OpenPdf(src);
        using (var layer = new PdfEditSave.Layer(1000, 1414))
        using (var sig = SignatureBitmap())
        {
            layer.Fill(new RectangleF(50, 100, 400, 40), Color.FromArgb(105, 255, 230, 0));
            layer.Stroke(new RectangleF(40, 400, 300, 120), Color.Red, 3f);
            layer.Polyline(new[] { new PointF(100, 700), new PointF(200, 760), new PointF(300, 700) }, Color.Blue, 5f);
            layer.Polyline(new[] { new PointF(500, 500) }, Color.Black, 6f);
            layer.Image(sig, new RectangleF(600, 1200, 240, 80));
            layer.HiddenText("Disetujui oleh Budi", new RectangleF(600, 1150, 300, 40));
            PdfEditSave.Save(f, outPath, new PdfEditSave.PageEdit?[] { layer, null, null });
        }

        var src2 = PdfToolsX.OpenPdf(src);
        var back = PdfToolsX.OpenPdf(outPath);
        Assert.Equal(3, back.Pages().Count);
        Assert.Contains("Halaman 1", Text(back, 0));                 // teks asli tetap teks, bukan gambar
        Assert.Contains("Disetujui oleh Budi", Text(back, 0));       // teks baru bisa dicari & disalin
        Assert.Contains("Halaman 2", Text(back, 1));
        Assert.Equal(Contents(src2, 1), Contents(back, 1));           // halaman tanpa perubahan: isi persis sama
        Assert.Equal(Contents(src2, 2), Contents(back, 2));
        string ink = Contents(back, 0);
        Assert.Contains("/DpA105 gs", ink);                           // sorot transparan, vektor
        Assert.Contains(" re S", ink);
        Assert.Contains("1 J 1 j", ink);
        Assert.Contains("BT 3 Tr", ink);
        var xo = back.RDict(back.RDict(back.Pages()[0].Dict["Resources"])!["XObject"])!;
        var img = Assert.Single(xo.M.Values.Select(back.Res).OfType<PStream>());
        Assert.NotNull(img.Dict["SMask"]);                            // tanda tangan tetap transparan
        Assert.True(new FileInfo(outPath).Length < new FileInfo(src).Length + 40_000, "tanpa gambar halaman penuh");
    }

    [Fact]
    public void FlatPageRemovesCoveredContentAndFormValuesFromTheWholeFile()
    {
        string plain = _t.TextPdf("formulir.pdf", 2, prefix: "Rahasia");
        string src = _t.F("formulir_isi.pdf");
        var f0 = PdfToolsX.OpenPdf(plain);
        using (var fs = File.Create(src))
            PdfSave.Write(f0, fs, null, ctx =>
            {
                var widget = new PDict();
                widget["Type"] = new PName("Annot");
                widget["Subtype"] = new PName("Widget");
                widget["FT"] = new PName("Tx");
                widget["T"] = new PStr(Encoding.ASCII.GetBytes("nik"));
                widget["V"] = new PStr(Encoding.ASCII.GetBytes("3201987654321000"));
                widget["Rect"] = new List<object?> { 100L, 700L, 300L, 720L };
                var wr = ctx.Add(widget);
                ctx.PageDict(f0.Pages()[0])["Annots"] = new List<object?> { wr };
                var acro = new PDict();
                acro["Fields"] = new List<object?> { wr };
                ctx.Catalog["AcroForm"] = acro;
            });
        Assert.Contains("3201987654321000", Everything(PdfToolsX.OpenPdf(src)));

        string outPath = _t.F("formulir_edit.pdf");
        using (var page = new Bitmap(200, 283))
        {
            using (var g = Graphics.FromImage(page)) g.Clear(Color.White);
            var ocr = new OcrPage("Data baru", new List<string> { "Data baru" }, new List<OcrLine> { new("Data baru", new Rectangle(20, 30, 120, 18)) }, 200, 283);
            var flat = new PdfEditSave.Flat(PdfEngine.EncodeJpeg(page, 85), page.Width, page.Height, ocr);
            PdfEditSave.Save(PdfToolsX.OpenPdf(src), outPath, new PdfEditSave.PageEdit?[] { flat, null });
        }

        var back = PdfToolsX.OpenPdf(outPath);
        Assert.Equal(2, back.Pages().Count);
        Assert.Contains("Data baru", Text(back, 0));
        Assert.DoesNotContain("Rahasia 1", Text(back, 0));
        Assert.Contains("Rahasia 2", Text(back, 1));
        string all = Everything(back);
        Assert.DoesNotContain("Rahasia 1", all);                      // aliran isi lama tidak tertinggal sebagai objek yatim
        Assert.DoesNotContain("3201987654321000", all);               // nilai isian formulir di halaman itu ikut hilang
        Assert.Null(back.Pages()[0].Dict["Annots"]);
        var fields = back.Res(back.RDict(back.Catalog["AcroForm"])!["Fields"]) as List<object?>;
        Assert.Empty(fields!);
    }

    [Fact]
    public void EditorFlattensOnlyCoveredPages()
    {
        string src = _t.TextPdf("surat.pdf", 3);
        string outPath = _t.F("surat_edit.pdf");
        Sta(() =>
        {
            using var form = new PdfEditorForm(src);
            Assert.True(form.Ready);
            var objs = (List<EditObj>[])typeof(PdfEditorForm).GetField("_objs", Any)!.GetValue(form)!;
            var pages = (List<Bitmap>)typeof(PdfEditorForm).GetField("_pages", Any)!.GetValue(form)!;
            objs[0].Add(new TextObj { Bounds = new RectangleF(60, 120, pages[0].Width * 0.6f, 60), Text = "Disetujui oleh Budi", SizePx = 36 });
            objs[0].Add(new RectObj { Kind = 0, Fill = Color.FromArgb(105, 255, 230, 0), Bounds = new RectangleF(50, 220, 300, 40) });
            objs[0].Add(new StrokeObj(new[] { new PointF(0, 0), new PointF(0.5f, 1), new PointF(1, 0) }, Color.Blue, 4f) { Bounds = new RectangleF(100, 320, 200, 100) });
            objs[1].Add(new RectObj { Kind = 1, Fill = Color.White, Bounds = new RectangleF(0, 0, pages[1].Width, pages[1].Height) });
            Assert.Equal(new[] { 1 }, form.CoveredPages());

            var pdf = form.OpenForLossless();
            Assert.NotNull(pdf);
            var task = form.WriteEditedAsync(pdf, new HashSet<int> { 1 }, outPath, ocr: false, quality: 85);
            var until = DateTime.UtcNow.AddSeconds(60);
            while (!task.IsCompleted && DateTime.UtcNow < until) { Application.DoEvents(); Thread.Sleep(10); }
            task.GetAwaiter().GetResult();
            form.Close();
        });

        var srcPdf = PdfToolsX.OpenPdf(src);
        var back = PdfToolsX.OpenPdf(outPath);
        Assert.Equal(3, back.Pages().Count);
        Assert.Contains("Halaman 1", Text(back, 0));
        Assert.Contains("Disetujui oleh Budi", Text(back, 0));
        Assert.DoesNotContain("Halaman 2", Text(back, 1));            // tertutup penuh: teks lama hilang
        Assert.DoesNotContain("Halaman 2", Everything(back));
        Assert.Equal(Contents(srcPdf, 2), Contents(back, 2));
        Assert.Empty(Directory.GetFiles(_t.In, "*.tmp"));
    }
}
