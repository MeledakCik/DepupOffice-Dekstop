using System.Diagnostics;
using System.Drawing;
using System.Drawing.Imaging;
using System.Windows.Forms;
using DepupOfficeDesktop.Core.Office;
using DepupOfficeDesktop.Forms;
using Xunit;

namespace DepupOfficeDesktop.Tests;

/// <summary>
/// Blok yang sendirinya sangat tinggi: tabel ribuan baris, satu sel berisi ribuan paragraf, satu paragraf ribuan baris, dan
/// gambar yang jauh lebih tinggi dari halaman. Dulu tabel 1.000 baris tidak pernah selesai dibuka (satu kontrol berisi 5.000
/// kotak teks), dan blok setinggi itu melewati batas koordinat jendela sehingga yang tergambar adalah isi yang salah. Sekarang
/// tabel dipecah menjadi bagian beberapa baris (baris yang sangat tinggi dipotong per kelompok paragraf), paragraf raksasa
/// menjadi kotak setinggi layar yang isinya ikut gulir dokumen (di sel tabel: area teks dengan bilah gulir sendiri), dan
/// gambar paling tinggi setinggi area teks halaman.
/// </summary>
public sealed partial class DocEditorLongDocumentTests
{
    private static EPara P(string text) => EPara.Blank(-1, new ParaFmt(), text: text);

    private static ERow Row(params string[] cells) => new(-1, cells.Select(c => new ECell(-1, new List<EPara> { P(c) })).ToList());

    /// <summary>Dokumen: satu paragraf pembuka, blok yang diuji, satu paragraf penutup.</summary>
    private string BlockDocx(string name, Action<DocxDocument> fill)
    {
        var doc = DocxDocument.Open(_t.Docx("benih-" + name, "Pembuka dokumen uji."))!;
        fill(doc);
        doc.Body.Add(P("Penutup dokumen uji."));
        string path = _t.F(name);
        doc.Save(path);
        return path;
    }

    [Fact]
    public void AThousandRowTableOpensQuicklyAndStaysEditableToTheLastRow()
    {
        string path = BlockDocx("tabel1000.docx", doc =>
        {
            var rows = new List<ERow> { Row("No", "Nama", "Jabatan", "No. HP", "Tanda tangan") };
            for (int i = 1; i <= 1000; i++) rows.Add(Row($"{i}", $"Nama Peserta {i}", $"Staf bagian {i % 7}", $"0812{i:D6}", ""));
            doc.Body.Add(new ETable(-1, rows, new List<int> { 700, 3200, 2600, 1600, 1600 }, simple: true));
        });
        string outPath = _t.F("tabel1000-hasil.docx");
        Sta(() =>
        {
            var sw = Stopwatch.StartNew();
            var f = Open(path);
            long ms = sw.ElapsedMilliseconds;
            var vp = f.Viewport;
            var table = f.Doc.Body.OfType<ETable>().Single();
            var parts = f.PartsOf(table);
            Assert.True(ms < 15000, $"membuka tabel 1.000 baris {ms} ms");
            Assert.True(parts.Count > 20, $"tabel tidak dipecah: {parts.Count} bagian");
            Assert.Equal(0, parts[0].Row0);
            Assert.All(parts.Zip(parts.Skip(1)), w => Assert.Equal(w.First.Row1, w.Second.Row0));   // tiap baris tepat di satu bagian
            Assert.Equal(table.Rows.Count, parts[^1].Row1);
            Assert.InRange(UiRobot.All(f).OfType<RichTextBox>().Count(), 1, 1000);                 // bukan 5.000 kotak sekaligus
            AssertLaidOut(vp);

            // sel di baris terakhir: tampil di layar dan bisa diketik
            var cell = table.Rows[^1].Cells[1];
            var box = f.GoToParagraph(cell.Paras[0], 0)!;
            Pump();
            Assert.Same(cell.Paras[0], Current(f).Para);
            Assert.True(OnScreen(vp, box));
            box.SelectedText = "Ubah ";
            Assert.Equal("Ubah Nama Peserta 1000", cell.Paras[0].Text);
            AssertLaidOut(vp);

            // Enter lalu Backspace di sel itu
            f.SplitParagraph(f.GoToParagraph(cell.Paras[0], 4)!);
            Pump();
            Assert.Equal(new[] { "Ubah", " Nama Peserta 1000" }, cell.Paras.Select(p => p.Text).ToArray());
            Assert.Same(cell.Paras[1], Current(f).Para);
            Assert.True(OnScreen(vp, Current(f)));
            f.MergeWithPrevious(Current(f));
            Pump();
            Assert.Equal("Ubah Nama Peserta 1000", Assert.Single(cell.Paras).Text);
            Assert.Equal(4, Current(f).SelectionStart);

            // sisipkan dan hapus baris jauh di tengah tabel: bagian-bagiannya dibagi ulang
            int rowCount = table.Rows.Count;
            f.TableOp(table, table.Rows[700], table.Rows[700].Cells[0], "rowBelow");
            Pump();
            Assert.Equal(rowCount + 1, table.Rows.Count);
            Assert.Equal(table.Rows.Count, f.PartsOf(table)[^1].Row1);
            f.TableOp(table, table.Rows[701], table.Rows[701].Cells[0], "rowDel");
            Pump();
            Assert.Equal(rowCount, table.Rows.Count);
            Assert.Equal("Nama Peserta 701", table.Rows[701].Cells[1].Paras[0].Text);
            AssertLaidOut(vp);

            // cari teks di baris yang belum punya kotak, ganti, lalu urungkan
            Assert.True((bool)Call(f, "FindNext", "Nama Peserta 333", StringComparison.Ordinal)!);
            Pump();
            Assert.Equal("Nama Peserta 333", Current(f).SelectedText);
            Assert.True(OnScreen(vp, Current(f)));
            Current(f).SelectedText = "Diganti";
            Assert.Equal("Diganti", table.Rows[333].Cells[1].Paras[0].Text);
            Call(f, "Undo");
            Pump(300);
            Assert.Equal("Nama Peserta 333", f.Doc.Body.OfType<ETable>().Single().Rows[333].Cells[1].Paras[0].Text);

            Assert.True((bool)Call(f, "SaveTo", outPath)!);
            Pump(300);
            Close(f);
        });
        var back = DocxDocument.Open(outPath)!.Body.OfType<ETable>().Single();
        Assert.Equal(1001, back.Rows.Count);
        Assert.Equal("Ubah Nama Peserta 1000", back.Rows[^1].Cells[1].Paras[0].Text);
        Assert.Equal("Nama Peserta 333", back.Rows[333].Cells[1].Paras[0].Text);
    }

    [Fact]
    public void ACellWithThousandsOfParagraphsIsSlicedAndEditsCrossTheSlices()
    {
        string path = BlockDocx("sel1500.docx", doc =>
        {
            var paras = Enumerable.Range(1, 1500).Select(i => P($"Paragraf {i} di dalam sel tabel tata letak.")).ToList();
            doc.Body.Add(new ETable(-1, new List<ERow> { new(-1, new List<ECell> { new(-1, paras) }) }, new List<int> { 9000 }, simple: true));
        });
        Sta(() =>
        {
            var f = Open(path);
            var vp = f.Viewport;
            var table = f.Doc.Body.OfType<ETable>().Single();
            var cell = table.Rows[0].Cells[0];
            var parts = f.PartsOf(table);
            Assert.True(parts.Count > 5, $"sel tidak dipotong: {parts.Count} bagian");
            int next = 0;
            foreach (var part in parts)   // tiap paragraf sel tepat di satu potongan, berurutan
            {
                Assert.True(part.IsSlice);
                Assert.True(part.Range(0, cell, out int from, out int to));
                Assert.Equal(next, from);
                next = to;
            }
            Assert.Equal(cell.Paras.Count, next);

            // paragraf terakhir sel tampil utuh di layar
            var box = f.GoToParagraph(cell.Paras[^1], int.MaxValue)!;
            Pump();
            Assert.True(OnScreen(vp, box));
            var r = vp.RectangleToClient(box.RectangleToScreen(box.ClientRectangle));
            Assert.True(r.Bottom <= vp.ClientSize.Height, $"paragraf terakhir sel terpotong: {r}");
            AssertLaidOut(vp);

            // Backspace di awal potongan: bergabung dengan paragraf terakhir potongan sebelumnya
            int count = cell.Paras.Count;
            f.PartsOf(table)[2].Range(0, cell, out int head, out _);
            var prev = cell.Paras[head - 1];
            string prevText = prev.Text, headText = cell.Paras[head].Text;
            f.MergeWithPrevious(f.GoToParagraph(cell.Paras[head], 0)!);
            Pump(300);
            Assert.Equal(count - 1, cell.Paras.Count);
            Assert.Equal(prevText + headText, prev.Text);
            Assert.Same(prev, Current(f).Para);
            Assert.Equal(prevText.Length, Current(f).SelectionStart);
            Assert.True(OnScreen(vp, Current(f)));

            // Delete di akhir potongan: bergabung dengan paragraf pertama potongan berikutnya
            f.PartsOf(table)[3].Range(0, cell, out int start3, out _);
            var tail = cell.Paras[start3 - 1];
            string tailText = tail.Text, afterText = cell.Paras[start3].Text;
            f.MergeNext(f.GoToParagraph(tail, int.MaxValue)!);
            Pump(300);
            Assert.Equal(count - 2, cell.Paras.Count);
            Assert.Equal(tailText + afterText, tail.Text);
            Assert.Same(tail, Current(f).Para);
            Assert.Equal(tailText.Length, Current(f).SelectionStart);

            // tempel beberapa baris di sel yang dipotong
            var target = cell.Paras[800];
            string targetText = target.Text;
            SetClipboard("satu\r\ndua\r\ntiga ");
            f.PasteText(f.GoToParagraph(target, 0)!);
            Pump(300);
            Assert.Equal(count, cell.Paras.Count);
            Assert.Equal(new[] { "satu", "dua", "tiga " + targetText }, cell.Paras.Skip(800).Take(3).Select(p => p.Text).ToArray());
            Assert.Same(cell.Paras[802], Current(f).Para);
            Assert.Equal(5, Current(f).SelectionStart);
            Assert.True(OnScreen(vp, Current(f)));
            AssertLaidOut(vp);
            Close(f);
        });
    }

    /// <summary>Posisi huruf ke-<paramref name="index"/> kotak ini di area kertas (koordinat layar dokumen).</summary>
    private static int CharY(DocViewport vp, ParaBox box, int index) =>
        vp.PointToClient(box.PointToScreen(box.GetPositionFromCharIndex(index))).Y;

    [Fact]
    public void AParagraphThousandsOfLinesLongScrollsWithTheDocument()
    {
        string text = string.Join("\n", Enumerable.Range(1, 2500).Select(i => $"Baris {i} dari satu paragraf yang sangat panjang."));
        string path = BlockDocx("paragraf-raksasa.docx", doc => doc.Body.Add(P(text)));
        Sta(() =>
        {
            var f = Open(path);
            var vp = f.Viewport;
            var giant = BodyParas(f).Single(p => p.Text.StartsWith("Baris 1 "));
            var box = f.GoToParagraph(giant, int.MaxValue)!;
            Pump(300);

            // kotaknya setinggi layar (ditambah sedikit di atas dan bawah), bukan 60.000 piksel, dan tanpa bilah gulir sendiri
            Assert.True(box.Windowed);
            Assert.Equal(f.WindowedBoxHeight, box.Height);
            Assert.Equal(RichTextBoxScrollBars.None, box.ScrollBars);
            // seluruh tinggi paragraf ada di kertas: bilah gulir dokumen yang menjangkaunya, seperti di Word
            Assert.True(vp.ContentHeight > box.ContentHeight, $"tinggi isi {vp.ContentHeight}, paragraf {box.ContentHeight}");
            Assert.True(OnScreen(vp, box));
            int end = Math.Max(0, box.TextLength - 1);
            Assert.InRange(CharY(vp, box, end), 0, vp.ClientSize.Height);   // akhir paragraf terlihat di layar
            AssertLaidOut(vp);

            // menggulir dokumen menggeser isi paragraf sejauh gulirannya: baris yang sama tetap di tempatnya di dokumen
            int scroll = vp.ScrollY, before = CharY(vp, box, end);
            vp.ScrollBy(0, -DepupOfficeDesktop.Core.Theme.S(240));
            Pump();
            int moved = scroll - vp.ScrollY;
            Assert.True(moved > 0, "dokumen tidak tergulir");
            Assert.InRange(CharY(vp, box, end) - before, moved - 2, moved + 2);
            Assert.True(OnScreen(vp, box));
            AssertLaidOut(vp);

            // mengetik di akhir paragraf: dokumen kembali ke kursor dan teksnya tersimpan di model
            f.GoToParagraph(giant, int.MaxValue);
            Pump();
            box.SelectedText = " Tamat.";
            Assert.EndsWith("sangat panjang. Tamat.", giant.Text);
            Assert.InRange(CharY(vp, box, Math.Max(0, box.TextLength - 1)), 0, vp.ClientSize.Height);
            AssertLaidOut(vp);
            Close(f);
        });
    }

    [Fact]
    public void AParagraphThousandsOfLinesLongInATableCellGetsItsOwnScrollBar()
    {
        string text = string.Join("\n", Enumerable.Range(1, 2500).Select(i => $"Baris {i} di dalam satu sel tabel."));
        string path = BlockDocx("sel-raksasa.docx", doc =>
            doc.Body.Add(new ETable(-1, new List<ERow> { new(-1, new List<ECell> { new(-1, new List<EPara> { P(text) }) }) }, new List<int> { 9000 }, simple: true)));
        Sta(() =>
        {
            var f = Open(path);
            var vp = f.Viewport;
            var para = f.Doc.Body.OfType<ETable>().Single().Rows[0].Cells[0].Paras[0];
            var box = f.GoToParagraph(para, int.MaxValue)!;
            Pump(300);

            // di sel tabel isi sepanjang itu menjadi area teks setinggi layar dengan bilah gulir sendiri
            Assert.False(box.Windowed);
            Assert.Equal(f.TextAreaHeight, box.Height);
            Assert.Equal(RichTextBoxScrollBars.Vertical, box.ScrollBars);
            Assert.True(vp.ContentHeight < 10000, $"tinggi isi {vp.ContentHeight}");
            Assert.True(OnScreen(vp, box));
            var caret = box.GetPositionFromCharIndex(Math.Max(0, box.TextLength - 1));
            Assert.InRange(caret.Y, 0, box.ClientSize.Height);   // akhir isi terlihat di dalam area teksnya
            box.SelectedText = " Tamat.";
            Assert.EndsWith("satu sel tabel. Tamat.", para.Text);
            AssertLaidOut(vp);
            Close(f);
        });
    }

    [Fact]
    public void ImagesTallerThanThePageAreShownAtMostOnePageHigh()
    {
        byte[] png;
        using (var bmp = new Bitmap(100, 4000))
        {
            using (var g = Graphics.FromImage(bmp)) g.Clear(Color.SteelBlue);
            using var ms = new MemoryStream();
            bmp.Save(ms, ImageFormat.Png);
            png = ms.ToArray();
        }
        string path = BlockDocx("gambar-tinggi.docx", doc => doc.Body.Add(new EImage(png, "png", 100, 4000, 0.6f)));
        Sta(() =>
        {
            var f = Open(path);
            var vp = f.Viewport;
            // gambar dari berkas (dimuat sebagai gambar di dalam paragraf)
            var para = BodyParas(f).Single(p => p.Images.Count > 0);
            var pic = Assert.Single(UiRobot.All(vp.ControlOf(para)!).OfType<PictureBox>());
            Assert.InRange(pic.Height, f.PageTextHeightPx / 2, f.PageTextHeightPx);
            // gambar blok yang disisipkan di editor
            var block = new EImage(png, "png", 100, 4000, 0.6f);
            f.Doc.Body.Insert(f.Doc.Body.Count - 1, block);
            vp.Sync();
            vp.RevealUnit(block);
            Pump();
            var pic2 = Assert.Single(UiRobot.All(vp.ControlOf(block)!).OfType<PictureBox>());
            Assert.InRange(pic2.Height, f.PageTextHeightPx / 2, f.PageTextHeightPx);
            Assert.True(vp.ContentHeight < f.PageTextHeightPx * 3, $"tinggi isi {vp.ContentHeight}");
            AssertLaidOut(vp);
            // gambar baru: lebarnya dikecilkan agar tingginya muat di satu halaman
            float frac = (float)Call(f, "FitImageFrac", 0.6f, 100, 4000)!;
            Assert.InRange(frac, EImage.MinWidthFrac, 0.2f);
            Assert.Equal(0.6f, (float)Call(f, "FitImageFrac", 0.6f, 4000, 100)!);   // gambar melebar tidak diubah
            Close(f);
        });
    }
}
