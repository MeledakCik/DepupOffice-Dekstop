using System.Diagnostics;
using System.Drawing;
using System.Drawing.Imaging;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Runtime.ExceptionServices;
using System.Windows.Forms;
using DepupOfficeDesktop.Core;
using DepupOfficeDesktop.Core.Office;
using DepupOfficeDesktop.Forms;
using Xunit;

namespace DepupOfficeDesktop.Tests;

/// <summary>
/// Editor Word untuk dokumen panjang. Editor lama menaruh semua paragraf di satu panel tinggi: setelah ±300 paragraf isinya
/// bertumpuk (Windows memotong posisi jendela di 32.767 piksel), akhir dokumen tak terjangkau, 2.000 paragraf butuh ±23 detik
/// untuk dibuka, dan ±5.000 paragraf gagal dibuka karena handle jendela habis. Sekarang hanya paragraf di sekitar layar yang
/// dibuatkan kotak teks, dan semua navigasi (cari, panah, Enter, Backspace, urungkan, simpan) bekerja di seluruh dokumen.
/// </summary>
[Collection(StorageCollection.Name)]
public sealed partial class DocEditorLongDocumentTests : IDisposable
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

    private static object? Call(object o, string method, params object?[] args) =>
        o.GetType().GetMethods(Any).First(m => m.Name == method && m.GetParameters().Length == args.Length).Invoke(o, args);

    private static void Pump(int ms = 150)
    {
        var until = DateTime.UtcNow.AddMilliseconds(ms);
        do { Application.DoEvents(); Thread.Sleep(5); } while (DateTime.UtcNow < until);
    }

    private string LongDocx(string name, int n, string tail = "")
    {
        var paras = Enumerable.Range(1, n)
            .Select(i => $"Paragraf {i}. " + string.Concat(Enumerable.Repeat("Isi dokumen panjang untuk menguji editor Word. ", 3)))
            .ToArray();
        paras[^1] += tail;
        return _t.Docx(name, paras);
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

    private static ParaBox Current(DocEditorForm f) => (ParaBox)typeof(DocEditorForm).GetField("_current", Any)!.GetValue(f)!;

    private static List<EPara> BodyParas(DocEditorForm f) => f.Doc.Body.OfType<EPara>().ToList();

    /// <summary>Kotak ini benar-benar terlihat di area kertas (bukan diparkir di luar layar).</summary>
    private static bool OnScreen(DocViewport vp, Control c)
    {
        var r = vp.RectangleToClient(c.RectangleToScreen(c.ClientRectangle));
        return r.Bottom > 0 && r.Top < vp.ClientSize.Height;
    }

    /// <summary>Kontrol blok yang terlihat tidak saling bertumpuk dan posisinya sama dengan jendela Windows-nya.</summary>
    private static void AssertLaidOut(DocViewport vp)
    {
        var visible = vp.LiveControls().Where(c => c.Bottom > 0 && c.Top < vp.ClientSize.Height).ToList();
        Assert.NotEmpty(visible);
        for (int i = 1; i < visible.Count; i++)
            Assert.True(visible[i].Top >= visible[i - 1].Bottom, $"blok bertumpuk: {visible[i - 1].Bounds} lalu {visible[i].Bounds}");
        foreach (var c in vp.LiveControls())
        {
            Assert.InRange(c.Top, -32000, 32000);
            var real = vp.RectangleToClient(c.RectangleToScreen(new Rectangle(Point.Empty, c.Size)));
            Assert.Equal(c.Location, real.Location);   // digeser ScrollWindowEx: posisi yang dicatat WinForms ikut benar
        }
    }

    [Fact]
    public void LongDocumentOpensQuicklyAndBuildsOnlyWhatIsOnScreen()
    {
        string path = LongDocx("panjang.docx", 3000);
        Sta(() =>
        {
            var sw = Stopwatch.StartNew();
            var f = Open(path);
            long ms = sw.ElapsedMilliseconds;
            var vp = f.Viewport;
            Assert.True(BodyParas(f).Count >= 3000);
            Assert.Equal(f.Doc.Body.Count, vp.UnitCount);
            Assert.InRange(vp.LiveCount, 1, 60);
            Assert.InRange(UiRobot.All(f).OfType<RichTextBox>().Count(), 1, 60);
            Assert.True(ms < 10000, $"membuka 3.000 paragraf {ms} ms");
            Assert.True(vp.ContentHeight > 100000);   // tinggi seluruh dokumen sudah diperhitungkan untuk bilah gulir
            Assert.Same(BodyParas(f)[0], Current(f).Para);   // kursor di awal dokumen
            AssertLaidOut(vp);
            Close(f);
        });
    }

    [Fact]
    public void TheEndOfALongDocumentIsReachableAndDrawnInPlace()
    {
        string path = LongDocx("akhir.docx", 3000);
        Sta(() =>
        {
            var f = Open(path);
            var vp = f.Viewport;
            var last = f.Doc.AllParas().Last();
            Assert.Null(vp.ControlOf(last));                   // jauh dari layar: belum punya kotak

            Call(f, "ProcessCmdKey", KeyMsg(Keys.End), Keys.Control | Keys.End);   // Ctrl+End
            Pump();
            var box = Current(f);
            Assert.Same(last, box.Para);
            Assert.Equal(box.TextLength, box.SelectionStart);
            Assert.True(OnScreen(vp, box));
            Assert.Equal(vp.MaxScrollY, vp.ScrollY);
            var r = vp.RectangleToClient(box.RectangleToScreen(box.ClientRectangle));
            Assert.True(r.Bottom <= vp.ClientSize.Height, $"paragraf terakhir terpotong: {r}, tinggi layar {vp.ClientSize.Height}");
            AssertLaidOut(vp);

            // roda mouse ke atas beberapa langkah: posisi tetap rapi, kontrol yang jauh dibuang
            for (int i = 0; i < 30; i++) { vp.Wheel(120, horizontal: false); Application.DoEvents(); }
            Pump();
            Assert.True(vp.ScrollY < vp.MaxScrollY);
            AssertLaidOut(vp);
            Assert.InRange(vp.LiveCount, 1, 60);

            // Ctrl+Home kembali ke awal dokumen
            Call(f, "ProcessCmdKey", KeyMsg(Keys.Home), Keys.Control | Keys.Home);
            Pump();
            Assert.Same(BodyParas(f)[0], Current(f).Para);
            Assert.Equal(0, vp.ScrollY);
            Close(f);
        });
    }

    private static Message KeyMsg(Keys key) => Message.Create(IntPtr.Zero, 0x0100, (IntPtr)(int)key, IntPtr.Zero);

    [Fact]
    public void ParagraphsCanBeSplitAndJoinedDeepInsideALongDocument()
    {
        string path = LongDocx("sambung.docx", 3000);
        Sta(() =>
        {
            var f = Open(path);
            var vp = f.Viewport;
            int count = f.Doc.Body.Count;
            var target = BodyParas(f)[1500];
            string original = target.Text, following = BodyParas(f)[1501].Text;

            var box = f.GoToParagraph(target, 9)!;             // setelah "Paragraf "
            Pump();
            f.SplitParagraph(box);                             // Enter
            Pump();
            Assert.Equal(count + 1, f.Doc.Body.Count);
            Assert.Equal(original[..9], target.Text);
            var split = (EPara)f.Doc.Body[f.Doc.Body.IndexOf(target) + 1];
            Assert.Equal(original[9..], split.Text);
            Assert.Same(split, Current(f).Para);
            Assert.True(OnScreen(vp, Current(f)));
            AssertLaidOut(vp);

            f.MergeWithPrevious(Current(f));                   // Backspace di awal paragraf
            Pump();
            Assert.Equal(count, f.Doc.Body.Count);
            Assert.Equal(original, target.Text);
            Assert.Same(target, Current(f).Para);
            Assert.Equal(9, Current(f).SelectionStart);

            box = f.GoToParagraph(target, int.MaxValue)!;      // Delete di akhir paragraf
            f.MergeNext(box);
            Pump();
            Assert.Equal(count - 1, f.Doc.Body.Count);
            Assert.Equal(original + following, target.Text);
            Assert.Equal(original.Length, Current(f).SelectionStart);
            AssertLaidOut(vp);
            Close(f);
        });
    }

    [Fact]
    public void FindReachesAParagraphThatHasNoControlYet()
    {
        string path = LongDocx("cari.docx", 2500, "kata-unik-di-akhir");
        Sta(() =>
        {
            var f = Open(path);
            var vp = f.Viewport;
            var last = BodyParas(f).Last(p => p.Text.Contains("kata-unik-di-akhir"));
            Assert.Null(vp.ControlOf(last));
            Assert.True((bool)Call(f, "FindNext", "KATA-UNIK-di-akhir", StringComparison.OrdinalIgnoreCase)!);
            Pump();
            var box = Current(f);
            Assert.Same(last, box.Para);
            Assert.Equal("kata-unik-di-akhir", box.SelectedText);
            Assert.True(OnScreen(vp, box));
            // mencari lagi: satu-satunya kemunculan, kembali ke tempat yang sama
            Assert.True((bool)Call(f, "FindNext", "kata-unik-di-akhir", StringComparison.Ordinal)!);
            Assert.Same(last, Current(f).Para);
            Assert.False((bool)Call(f, "FindNext", "tidak-ada-di-dokumen", StringComparison.Ordinal)!);
            Close(f);
        });
    }

    [Fact]
    public void ArrowKeysWalkPastTheBuiltWindowWithoutPilingUpControls()
    {
        string path = LongDocx("panah.docx", 2000);
        Sta(() =>
        {
            var f = Open(path);
            var vp = f.Viewport;
            var paras = BodyParas(f);
            f.GoToParagraph(paras[0]);
            for (int i = 0; i < 150; i++)
            {
                f.MoveFocus(Current(f), 1);                    // panah bawah di baris terakhir paragraf
                if (i % 25 == 0) Application.DoEvents();
            }
            Pump();
            Assert.Same(paras[150], Current(f).Para);
            Assert.True(OnScreen(vp, Current(f)));
            Assert.InRange(vp.LiveCount, 1, 60);
            AssertLaidOut(vp);
            f.MoveFocus(Current(f), -1);                       // panah atas: kursor di akhir paragraf sebelumnya
            Assert.Same(paras[149], Current(f).Para);
            Assert.Equal(Current(f).TextLength, Current(f).SelectionStart);
            Close(f);
        });
    }

    [Fact]
    public void UndoKeepsTheCursorWhereItWasInsteadOfJumpingToTheTop()
    {
        string path = LongDocx("urung.docx", 2500);
        Sta(() =>
        {
            var f = Open(path);
            var vp = f.Viewport;
            var box = f.GoToParagraph(BodyParas(f)[2000], 0)!;
            Pump();
            int scroll = vp.ScrollY;
            Assert.True(scroll > 0);
            box.SelectedText = "Baru: ";                       // mengetik
            Assert.StartsWith("Baru: ", BodyParas(f)[2000].Text);
            Call(f, "Undo");
            Pump(300);
            Assert.Same(BodyParas(f)[2000], Current(f).Para);
            Assert.StartsWith("Paragraf 2001.", Current(f).Para.Text);
            Assert.True(Math.Abs(vp.ScrollY - scroll) < vp.ClientSize.Height, $"gulir {scroll} → {vp.ScrollY}");
            AssertLaidOut(vp);
            Close(f);
        });
    }

    [Fact]
    public void SavingALongDocumentKeepsEveryParagraphAndThePlace()
    {
        string path = LongDocx("simpan.docx", 3000);
        string outPath = _t.F("simpan-hasil.docx");
        Sta(() =>
        {
            var f = Open(path);
            var vp = f.Viewport;
            int count = BodyParas(f).Count;
            var box = f.GoToParagraph(BodyParas(f)[1234], 0)!;
            box.SelectedText = "Diubah. ";
            Assert.True((bool)Call(f, "SaveTo", outPath)!);
            Pump(300);
            Assert.StartsWith("Diubah. Paragraf 1235.", Current(f).Para.Text);   // dimuat ulang: kursor tetap di sana
            Assert.True(OnScreen(vp, Current(f)));
            Close(f);

            var back = DocxDocument.Open(outPath)!;
            var ps = back.Body.OfType<EPara>().ToList();
            Assert.Equal(count, ps.Count);
            Assert.StartsWith("Diubah. Paragraf 1235.", ps[1234].Text);
            Assert.StartsWith("Paragraf 3000.", ps.Last(p => p.Text.Length > 0).Text);
        });
    }

    [Fact]
    public void TablesImagesAndPastedLinesWorkFarDownALongDocument()
    {
        string path = LongDocx("campuran.docx", 1500);
        using var png = new Bitmap(120, 60);
        using (var g = Graphics.FromImage(png)) g.Clear(Color.SteelBlue);
        using var ms = new MemoryStream();
        png.Save(ms, ImageFormat.Png);
        byte[] pngBytes = ms.ToArray();
        Sta(() =>
        {
            var f = Open(path);
            var vp = f.Viewport;
            var cell = new ECell(-1, new List<EPara> { EPara.Blank(-1, new ParaFmt(), text: "Sel A1") });
            var table = new ETable(-1, new List<ERow> { new(-1, new List<ECell> { cell, new(-1, new List<EPara> { EPara.Blank(-1, new ParaFmt(), text: "Sel B1") }) }) },
                new List<int> { 4000, 4000 }, simple: true);
            var image = new EImage(pngBytes, "png", 120, 60);
            f.Doc.Body.Add(table);
            f.Doc.Body.Add(image);
            f.Doc.Body.Add(EPara.Blank(-1, new ParaFmt(), text: "Penutup"));
            vp.Sync();
            var part = Assert.Single(f.PartsOf(table));       // tabel kecil tetap satu kontrol, seperti dulu
            Assert.Equal(f.Doc.Body.Count, vp.UnitCount);
            Assert.Null(vp.ControlOf(part));

            var box = f.GoToParagraph(cell.Paras[0], 3)!;      // isi tabel di akhir dokumen
            Pump();
            Assert.Same(cell.Paras[0], Current(f).Para);
            Assert.IsType<TableHost>(vp.ControlOf(f.PartsOf(table)[0]));
            Assert.True(OnScreen(vp, box));
            var pic = Assert.Single(UiRobot.All(vp.ControlOf(image)!).OfType<PictureBox>());
            using (var shot = new Bitmap(pic.Width, pic.Height)) pic.DrawToBitmap(shot, new Rectangle(Point.Empty, pic.Size));   // gambar tetap bisa digambar
            AssertLaidOut(vp);

            // tempel dua baris di sel tabel: sel mendapat paragraf baru, tabelnya dibangun ulang
            SetClipboard("x\ny");
            f.PasteText(Current(f));
            Pump();
            Assert.Equal(new[] { "Selx", "y A1" }, cell.Paras.Select(p => p.Text).ToArray());
            Assert.Same(cell.Paras[1], Current(f).Para);
            Assert.Equal(1, Current(f).SelectionStart);
            Assert.True(OnScreen(vp, Current(f)));

            // tempel beberapa baris di paragraf terakhir: menjadi paragraf baru sekaligus
            var closing = BodyParas(f).Last();
            box = f.GoToParagraph(closing, int.MaxValue)!;
            SetClipboard("satu\r\ndua\r\ntiga");
            f.PasteText(box);
            Pump();
            var tail = BodyParas(f).TakeLast(3).Select(p => p.Text).ToArray();
            Assert.Equal(new[] { "Penutupsatu", "dua", "tiga" }, tail);
            Assert.Same(BodyParas(f).Last(), Current(f).Para);
            Assert.Equal(4, Current(f).SelectionStart);
            AssertLaidOut(vp);
            Close(f);
        });
    }

    [DllImport("user32.dll")] private static extern IntPtr SendMessage(IntPtr hwnd, int msg, IntPtr wParam, IntPtr lParam);

    [Fact]
    public void ScrollBarPageKeysAndTypingAfterScrollingAwayAllWork()
    {
        string path = LongDocx("gulir.docx", 2000);
        Sta(() =>
        {
            var f = Open(path);
            var vp = f.Viewport;
            const int WM_VSCROLL = 0x0115, SB_PAGEDOWN = 3, SB_TOP = 6, SB_BOTTOM = 7;

            // bilah gulir (jendela, bukan kontrol: klik di sana tidak mengambil kursor dari paragraf)
            SendMessage(vp.Handle, WM_VSCROLL, (IntPtr)SB_BOTTOM, IntPtr.Zero);
            Pump();
            Assert.Equal(vp.MaxScrollY, vp.ScrollY);
            AssertLaidOut(vp);
            SendMessage(vp.Handle, WM_VSCROLL, (IntPtr)SB_TOP, IntPtr.Zero);
            SendMessage(vp.Handle, WM_VSCROLL, (IntPtr)SB_PAGEDOWN, IntPtr.Zero);
            Pump();
            Assert.InRange(vp.ScrollY, vp.ClientSize.Height / 2, vp.ClientSize.Height);
            AssertLaidOut(vp);

            // Page Down / Page Up memindahkan kursor satu layar
            var paras = BodyParas(f);
            f.GoToParagraph(paras[0]);
            Call(f, "ProcessCmdKey", KeyMsg(Keys.PageDown), Keys.PageDown);
            Pump();
            int down = paras.IndexOf(Current(f).Para);
            Assert.True(down > 0, "Page Down tidak memindahkan kursor");
            Assert.True(OnScreen(vp, Current(f)));
            Call(f, "ProcessCmdKey", KeyMsg(Keys.PageDown), Keys.PageDown);
            Pump();
            Assert.True(paras.IndexOf(Current(f).Para) > down);
            Call(f, "ProcessCmdKey", KeyMsg(Keys.PageUp), Keys.PageUp);
            Call(f, "ProcessCmdKey", KeyMsg(Keys.PageUp), Keys.PageUp);
            Call(f, "ProcessCmdKey", KeyMsg(Keys.PageUp), Keys.PageUp);
            Pump();
            Assert.Same(paras[0], Current(f).Para);
            Assert.Equal(0, vp.ScrollY);

            // gulir menjauh dengan roda: kotak yang memegang kursor tetap hidup (diparkir di luar layar)...
            var box = f.GoToParagraph(paras[10], 0)!;
            for (int i = 0; i < 80; i++) { vp.Wheel(-120, horizontal: false); Application.DoEvents(); }
            Pump();
            Assert.False(box.IsDisposed);
            Assert.False(OnScreen(vp, box));
            Assert.InRange(vp.LiveCount, 1, 60);
            AssertLaidOut(vp);
            // ...dan mengetik membawa layar kembali ke kursor
            box.SelectedText = "Ketik ";
            Pump();
            Assert.StartsWith("Ketik Paragraf 11.", paras[10].Text);
            Assert.True(OnScreen(vp, box));
            Close(f);
        });
    }

    [Fact]
    public void ClickingThePaperBelowTheTextPutsTheCursorAtTheEnd()
    {
        string path = _t.Docx("pendek.docx", "Dengan hormat,", "Kalimat penutup");
        Sta(() =>
        {
            var f = Open(path);
            var vp = f.Viewport;
            var paper = vp.PaperBounds;
            int x = paper.Left + paper.Width / 2, y = Math.Min(paper.Bottom, vp.ClientSize.Height) - 10;
            Assert.Null(vp.UnitAt(y));                         // di bawah paragraf terakhir, masih di kertas
            const int WM_LBUTTONDOWN = 0x0201, WM_LBUTTONUP = 0x0202;
            SendMessage(vp.Handle, WM_LBUTTONDOWN, (IntPtr)1, (IntPtr)((y << 16) | x));
            SendMessage(vp.Handle, WM_LBUTTONUP, IntPtr.Zero, (IntPtr)((y << 16) | x));
            Pump();
            var last = BodyParas(f).Last(p => p.Text.Length > 0);
            Assert.Same(last, Current(f).Para);
            Assert.Equal(last.Text.Length, Current(f).SelectionStart);
            Close(f);
        });
    }

    private static void SetClipboard(string text)
    {
        for (int i = 0; ; i++)
        {
            try { Clipboard.SetText(text); return; }
            catch (System.Runtime.InteropServices.ExternalException) when (i < 10) { Thread.Sleep(50); }
        }
    }
}
