using System.Drawing;
using System.Reflection;
using System.Runtime.ExceptionServices;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using DepupOfficeDesktop.Controls;
using DepupOfficeDesktop.Core;
using DepupOfficeDesktop.Core.Office;
using DepupOfficeDesktop.Forms;
using Xunit;

namespace DepupOfficeDesktop.Tests;

/// <summary>Editor Word: header, footer, nomor halaman, dan tautan dari pita sampai berkas tersimpan.</summary>
[Collection(StorageCollection.Name)]
public sealed class DocEditorHeaderLinkTests : IDisposable
{
    private readonly TestStorage _t = new();
    public void Dispose() => _t.Dispose();
    private const BindingFlags Any = BindingFlags.Instance | BindingFlags.NonPublic;

    private static void Sta(Action body)
    {
        Exception? err = null;
        var th = new Thread(() =>
        {
            try { body(); }
            catch (Exception ex) { err = ex; }
        });
        th.SetApartmentState(ApartmentState.STA);
        th.Start();
        th.Join();
        if (err is TargetInvocationException { InnerException: { } inner }) err = inner;
        if (err != null) ExceptionDispatchInfo.Capture(err).Throw();
    }

    private static void Pump(int ms = 150)
    {
        var until = DateTime.UtcNow.AddMilliseconds(ms);
        do { Application.DoEvents(); Thread.Sleep(5); } while (DateTime.UtcNow < until);
    }

    private static DocEditorForm Open(string path)
    {
        Theme.Init();
        Theme.SetMode(Theme.MODE_LIGHT);
        var f = new DocEditorForm(path) { ShowInTaskbar = false, StartPosition = FormStartPosition.Manual, Location = new Point(-4000, -4000), Size = new Size(1300, 860) };
        f.Show();
        Pump(300);
        return f;
    }

    private static void Close(DocEditorForm f)
    {
        typeof(DocEditorForm).GetField("_dirty", Any)!.SetValue(f, false);   // tanpa dialog "Simpan perubahan?"
        f.Close();
    }

    [DllImport("user32.dll")] private static extern IntPtr SendMessage(IntPtr hWnd, int msg, IntPtr wParam, IntPtr lParam);

    private static T Field<T>(object o, string name) => (T)o.GetType().GetField(name, Any)!.GetValue(o)!;
    private static ParaBox Current(DocEditorForm f) => Field<ParaBox>(f, "_current");
    private static bool Save(DocEditorForm f, string path) => (bool)typeof(DocEditorForm).GetMethod("SaveTo", Any)!.Invoke(f, new object[] { path })!;

    /// <summary>Jumlah piksel gelap (teks) di area kontrol ini.</summary>
    private static int Ink(Control c, Rectangle area)
    {
        using var bmp = new Bitmap(c.Width, c.Height);
        c.DrawToBitmap(bmp, new Rectangle(0, 0, c.Width, c.Height));
        int n = 0;
        for (int y = Math.Max(0, area.Top); y < Math.Min(bmp.Height, area.Bottom); y++)
            for (int x = Math.Max(0, area.Left); x < Math.Min(bmp.Width, area.Right); x++)
            {
                var p = bmp.GetPixel(x, y);
                if (p.R < 200 && p.G < 200 && p.B < 200) n++;
            }
        return n;
    }

    [Fact]
    public void InsertTabOffersHeaderFooterPageNumbersAndLinks()
    {
        string path = _t.Docx("sisip.docx", "Paragraf pertama.");
        Sta(() =>
        {
            var f = Open(path);
            var ribbon = Field<OfficeRibbon>(f, "_ribbon");
            ribbon.SelectedIndex = 1;
            Pump(100);
            var tips = UiRobot.All(ribbon).OfType<OfficeButton>().Select(b => b.AccessibleName).ToList();
            Assert.Contains("Sisipkan atau ubah tautan web / email (Ctrl+K)", tips);
            Assert.Contains("Teks di bagian atas dan bawah setiap halaman", tips);
            Assert.Contains("Tambahkan nomor halaman", tips);
            Close(f);
        });
    }

    [Fact]
    public void PageNumbersAndHeaderAreDrawnInTheMarginsAndSaved()
    {
        string path = _t.Docx("halaman.docx", "Isi laporan.");
        string outp = _t.F("halaman-out.docx");
        Sta(() =>
        {
            var f = Open(path);
            var vp = f.Viewport;
            var pg = f.Doc.Page!;
            var paper = vp.PaperBounds;
            int mid = paper.Left + paper.Width / 2;
            Assert.Equal(1, f.HfZoneAt(new Point(mid, paper.Top + 4)));
            Assert.Equal(0, f.HfZoneAt(new Point(mid, paper.Top + f.Px(pg.Top) + 4)));
            Assert.Equal(2, f.HfZoneAt(new Point(mid, paper.Bottom - 4)));
            var band = new Rectangle(paper.Left + 2, paper.Top + 2, paper.Width - 4, f.Px(pg.Top) - 4);
            Assert.Equal(0, Ink(vp, band));   // belum ada header

            f.PlacePageNumber(false, 1, HeaderFooter.PAGE, confirm: false);
            f.PlacePageNumber(false, 2, HeaderFooter.PAGE, confirm: false);   // dipindah ke kanan, bukan jadi dua
            Assert.Equal(new HfText(Right: HeaderFooter.PAGE), f.Doc.Hf.Footer);
            f.SetHf(f.Doc.Hf with { Header = new HfText(Left: "PT Contoh", Right: "Laporan 2026") });
            Assert.True(Field<bool>(f, "_dirty"));
            Pump(100);
            Assert.True(Ink(vp, band) > 30, "header tergambar di margin atas kertas");

            Assert.True(Save(f, outp));
            var back = DocxDocument.Open(outp)!;
            Assert.Equal(new HfText(Left: "PT Contoh", Right: "Laporan 2026"), back.Hf.Header);
            Assert.Equal(new HfText(Right: HeaderFooter.PAGE), back.Hf.Footer);
            Assert.Equal(back.Hf, f.Doc.Hf);   // editor memuat ulang berkas tersimpan
            Assert.False(f.Doc.HfChanged);
            Close(f);
        });
    }

    [Fact]
    public void PageNumberReplacesALetterheadFooterFromScratchAndRemovalLeavesKeptPartsAlone()
    {
        // kop surat bergambar di header, footer berupa tabel (keduanya dipertahankan apa adanya)
        var hdr = DocxHeaderFooterLinkTests.HfPart("hdr", "<w:p><w:r><w:drawing><wp:inline><wp:extent cx=\"100\" cy=\"100\"/></wp:inline></w:drawing></w:r><w:r><w:t>PT Kop Surat</w:t></w:r></w:p>");
        var ftr = DocxHeaderFooterLinkTests.HfPart("ftr", "<w:tbl><w:tr><w:tc><w:p><w:r><w:t>Jl. Merdeka 1</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>Telp. 021</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p/>");
        var sect = "<w:headerReference w:type=\"default\" r:id=\"rIdH\"/><w:footerReference w:type=\"default\" r:id=\"rIdF\"/>" + DocxHeaderFooterLinkTests.PG;
        var src = DocxHeaderFooterLinkTests.Docx("<w:p><w:r><w:t>Isi surat</w:t></w:r></w:p>", sect,
            DocxHeaderFooterLinkTests.Rel("rIdH", "header", "header1.xml") + DocxHeaderFooterLinkTests.Rel("rIdF", "footer", "footer1.xml"),
            ("header1.xml", hdr, "header"), ("footer1.xml", ftr, "footer"));
        string path = _t.F("kop.docx");
        File.Move(src, path);
        string outp = _t.F("kop-out.docx");
        Sta(() =>
        {
            var f = Open(path);
            Assert.True(f.Doc.Hf.KeepHeader);
            Assert.True(f.Doc.Hf.KeepFooter);
            f.RemovePageNumbers();
            Assert.False(Field<bool>(f, "_dirty"));   // tidak ada yang dihapus: dokumen tidak ditandai berubah

            f.PlacePageNumber(false, 1, HeaderFooter.PAGE, confirm: false);   // pengguna setuju mengganti footer
            Assert.Equal(new HfText(Center: HeaderFooter.PAGE), f.Doc.Hf.Footer);   // teks alamat dari tabel tidak ikut
            Assert.False(f.Doc.Hf.KeepFooter);
            Assert.True(f.Doc.Hf.KeepHeader);   // kop surat tetap

            Assert.True(Save(f, outp));
            var back = DocxDocument.Open(outp)!;
            Assert.True(back.HeaderPicture);
            Assert.True(back.Hf.KeepHeader);
            Assert.Equal(new HfText(Center: HeaderFooter.PAGE), back.Hf.Footer);
            f.RemovePageNumbers();
            Assert.True(f.Doc.Hf.Footer.IsEmpty);
            Assert.True(f.Doc.Hf.KeepHeader);
            Close(f);
        });
    }

    [Fact]
    public void LinksAreInsertedFoundUnderTheMouseTypedAroundAndRemoved()
    {
        string path = _t.Docx("tautan.docx", "Kunjungi situs kami sekarang.");
        string outp = _t.F("tautan-out.docx");
        const string Url = "https://contoh.id/";
        Sta(() =>
        {
            var f = Open(path);
            var b = Current(f);
            int s = b.Para.Text.IndexOf("situs kami", StringComparison.Ordinal);
            b.Select(s, 10);
            f.ApplyLink(b, s, 10, "situs kami", Url, wasLink: false);
            Pump(50);
            for (int i = 0; i < b.Para.Text.Length; i++) Assert.Equal(i >= s && i < s + 10 ? Url : null, b.Para.Fmts[i].Link);
            Assert.Equal(CharFmt.LINK_COLOR, b.Para.Fmts[s].Color);
            Assert.Equal(true, b.Para.Fmts[s].U);
            Assert.Equal(s + 10, b.SelectionStart);   // kursor di akhir tautan
            Assert.Equal(Url, b.LinkAtCaret());
            Assert.Contains("Ctrl+klik untuk membuka", Field<OfficeStatusBar>(f, "_statusBar").RightText);

            // Ctrl+klik: hanya huruf bertautan di bawah mouse yang membuka tautan
            var on = b.GetPositionFromCharIndex(s + 2);
            Assert.Equal(Url, b.LinkAt(new Point(on.X + 2, on.Y + 3)));
            var off = b.GetPositionFromCharIndex(1);
            Assert.Null(b.LinkAt(new Point(off.X + 2, off.Y + 3)));

            // mengetik tepat sesudah tautan: bukan bagian tautan dan tampil seperti teks biasa
            b.Select(s + 10, 0);
            b.SelectedText = "!";
            Assert.Null(b.Para.Fmts[s + 10].Link);
            Assert.NotEqual(CharFmt.LINK_COLOR, b.Para.Fmts[s + 10].Color);
            Assert.NotEqual(true, b.Para.Fmts[s + 10].U);
            // mengetik di tengah tautan: ikut tautannya
            b.Select(s + 2, 0);
            b.SelectedText = "x";
            Assert.Equal(Url, b.Para.Fmts[s + 2].Link);
            Assert.Equal("Kunjungi sixtus kami! sekarang.", b.Para.Text);

            Assert.True(Save(f, outp));
            var saved = DocxDocument.Open(outp)!.Body.OfType<EPara>().First();
            Assert.Equal("Kunjungi sixtus kami! sekarang.", saved.Text);
            Assert.Equal(Url, saved.Fmts[s].Link);
            Assert.Equal(Url, saved.Fmts[s + 10].Link);
            Assert.Null(saved.Fmts[s + 11].Link);   // "!"
            Assert.Null(saved.Fmts[s - 1].Link);

            // hapus tautan dari kursor di dalamnya
            Pump(200);
            b = Current(f);
            b.Select(s + 3, 0);
            f.RemoveLinkAt(b);
            Assert.All(b.Para.Fmts, x => Assert.Null(x.Link));
            Assert.NotEqual(CharFmt.LINK_COLOR, b.Para.Fmts[s].Color);
            Assert.NotEqual(true, b.Para.Fmts[s].U);
            Close(f);
        });
    }

    [Fact]
    public void RightClickMovesTheCaretToTheClickedSpotSoTheMenuActsOnIt()
    {
        string path = _t.Docx("klik.docx", "Satu dua tiga");
        Sta(() =>
        {
            var f = Open(path);
            var b = Current(f);
            int n = b.Para.Text.Length;
            void Right(Point p) => SendMessage(b.Handle, 0x0204, (IntPtr)2, (IntPtr)((p.Y << 16) | (p.X & 0xFFFF)));
            b.Select(0, 0);
            var last = b.GetPositionFromCharIndex(n - 1);
            Right(new Point(last.X + 40, last.Y + 4));
            Assert.Equal(n, b.SelectionStart);   // lewat ujung baris: sesudah huruf terakhir (Tempel tidak menyisip sebelum huruf itu)
            var dua = b.GetPositionFromCharIndex(5);
            Right(new Point(dua.X + 1, dua.Y + 4));
            Assert.Equal(5, b.SelectionStart);
            b.Select(0, 4);
            var one = b.GetPositionFromCharIndex(1);
            Right(new Point(one.X + 1, one.Y + 4));
            Assert.Equal((0, 4), (b.SelectionStart, b.SelectionLength));   // di dalam pilihan: pilihannya tetap
            Close(f);
        });
    }

    [Fact]
    public void HeaderFooterAndPageSetupAreUndoneAndRedoneLikeText()
    {
        string path = _t.Docx("urung.docx", "Isi surat.");
        Sta(() =>
        {
            var f = Open(path);
            void Do(string name, params object[] args) => typeof(DocEditorForm).GetMethod(name, Any)!.Invoke(f, args);
            var hf0 = f.Doc.Hf;
            var page0 = f.Doc.Page!;

            f.SetHf(f.Doc.Hf with { Header = new HfText(Left: "PT Contoh") });
            Do("SetPage", new Func<PageSetup, PageSetup>(p => p with { W = p.H, H = p.W, Landscape = true }));
            Assert.True(f.Doc.Page!.Landscape);

            Do("Undo");   // langkah terakhir dulu: orientasi kembali, header tetap
            Assert.Equal(page0, f.Doc.Page);
            Assert.Equal("PT Contoh", f.Doc.Hf.Header.Left);
            Do("Undo");
            Assert.Equal(hf0, f.Doc.Hf);
            Assert.Equal("Isi surat.", f.Doc.AllParas().First().Text);   // isi dokumen tidak ikut berubah

            Do("Redo");
            Assert.Equal("PT Contoh", f.Doc.Hf.Header.Left);
            Assert.Equal(page0, f.Doc.Page);
            Do("Redo");
            Assert.True(f.Doc.Page!.Landscape);
            Assert.InRange(f.Viewport.PaperBounds.Width, f.Px(f.Doc.Page.W) - 2, f.Px(f.Doc.Page.W) + 2);   // kertas digambar ulang selebar lanskap
            Close(f);
        });
    }

    [Theory]
    [InlineData("contoh.id", "https://contoh.id")]
    [InlineData("www.contoh.id/halaman?a=1", "https://www.contoh.id/halaman?a=1")]
    [InlineData("nama@contoh.id", "mailto:nama@contoh.id")]
    [InlineData("mailto:nama@contoh.id", "mailto:nama@contoh.id")]
    [InlineData("https://contoh.id/x", "https://contoh.id/x")]
    [InlineData("https://contoh.id/a b", null)]
    [InlineData("javascript:alert(1)", null)]
    [InlineData("localhost", null)]
    [InlineData("", null)]
    [InlineData("#_Toc123", "#_Toc123")]
    [InlineData("#", null)]
    public void LinkAddressesAreNormalized(string input, string? expected) => Assert.Equal(expected, DocEditorForm.NormalizeLink(input));
}
