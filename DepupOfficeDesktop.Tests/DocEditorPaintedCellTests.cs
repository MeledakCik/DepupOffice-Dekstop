using System.Drawing;
using System.Drawing.Imaging;
using System.Runtime.InteropServices;
using DepupOfficeDesktop.Core.Office;
using DepupOfficeDesktop.Forms;
using Xunit;

namespace DepupOfficeDesktop.Tests;

/// <summary>
/// Sel tabel digambar langsung dari tata letak teksnya, tanpa kotak RichEdit, sampai diklik atau dituju. Saat kotaknya
/// dibuat, isi sel tidak boleh bergeser: tiap huruf harus berada di baris, posisi, dan garis dasar yang sama dengan yang
/// dihitung kotak teks RichEdit sendiri, dan tinggi sel tidak berubah.
/// </summary>
public sealed partial class DocEditorLongDocumentTests
{
    private static EPara Rich(ParaFmt pf, params (string Text, CharFmt Fmt)[] runs) =>
        new(-1, string.Concat(runs.Select(r => r.Text)), runs.SelectMany(r => Enumerable.Repeat(r.Fmt, r.Text.Length)).ToArray(), pf);

    /// <summary>Paragraf yang bisa digambar tanpa kotak, masing-masing dengan hal yang menentukan letak huruf.</summary>
    private static List<(string Name, EPara Para)> PaintableParas()
    {
        var plain = CharFmt.EMPTY;
        const string Long = "Surat keterangan ini dibuat untuk dipergunakan sebagaimana mestinya oleh yang bersangkutan.";
        return new()
        {
            ("teks biasa", Rich(new ParaFmt(), (Long, plain))),
            ("format campuran", Rich(new ParaFmt(),
                ("Rapat ", new CharFmt(B: true)), ("pengurus RT 05 ", new CharFmt(I: true)), ("dimulai pukul 19.30 ", new CharFmt(Sz: 32)),
                ("di balai warga ", new CharFmt(Color: 0x1F4E79)), ("dan selesai tepat waktu.", new CharFmt(Font: "Times New Roman", Sz: 26)))),
            ("kata lebih panjang dari baris", Rich(new ParaFmt(), ("Kode:" + string.Concat(Enumerable.Repeat("ABCDEFGHIJ0123456789", 4)), plain))),
            ("tanda hubung", Rich(new ParaFmt(), ("Kerja-bakti-membersihkan-saluran-air-dan-taman-bermain-anak-anak-di-lingkungan-RT", plain))),
            ("ganti baris", Rich(new ParaFmt(), ("Baris pertama\nBaris kedua yang sedikit lebih panjang dari baris pertama\nBaris ketiga", plain))),
            ("rata tengah", Rich(new ParaFmt(Align: 1), ("Mengetahui,\nKetua RT 05 / RW 02 Kelurahan Sukamaju Kecamatan Sukasari", plain))),
            ("rata kanan", Rich(new ParaFmt(Align: 2), ("Bandung, 9 Desember 2026\nSekretaris panitia peringatan hari kemerdekaan", plain))),
            ("rata kiri-kanan satu baris", Rich(new ParaFmt(Align: 3), ("Disetujui\nKetua", plain))),
            ("indentasi", Rich(new ParaFmt(Left: 360, Right: 360, FirstLine: 360), (Long, plain))),
            ("indentasi gantung", Rich(new ParaFmt(Left: 720, FirstLine: -360), (Long, plain))),
            ("spasi 1,15 baris", Rich(new ParaFmt(Line: 276), (Long, plain))),
            ("spasi 1,5 baris", Rich(new ParaFmt(Line: 360), (Long, plain))),
            ("spasi 1,5 baris huruf besar", Rich(new ParaFmt(Line: 360), (Long, new CharFmt(Sz: 28)))),
            ("spasi 1,5 baris format campuran", Rich(new ParaFmt(Line: 360),
                ("Rapat ", new CharFmt(B: true)), ("pengurus RT 05 ", new CharFmt(I: true)), ("dimulai pukul 19.30 ", new CharFmt(Sz: 32)),
                ("di balai warga ", new CharFmt(Font: "Times New Roman", Sz: 26)), ("dan selesai tepat waktu.", plain))),
            ("spasi 2 baris", Rich(new ParaFmt(Line: 480), (Long, plain))),
            ("spasi 2,5 baris", Rich(new ParaFmt(Line: 600), (Long, plain))),
            ("spasi paling sedikit", Rich(new ParaFmt(Line: 480, LineRule: "atLeast"), (Long, plain))),
            ("spasi tepat", Rich(new ParaFmt(Line: 420, LineRule: "exact"), (Long, plain))),
            ("spasi sebelum dan sesudah", Rich(new ParaFmt(Before: 120, After: 240), (Long, plain))),
            // pindah baris di paragraf yang sama (w:br): spasi paragraf & indentasi baris pertama tidak berulang di tiap baris
            ("ganti baris dengan spasi dan indentasi", Rich(new ParaFmt(Before: 120, After: 240, FirstLine: 360, Line: 276),
                ("Kepada Yth.\nBapak/Ibu Pimpinan " + Long + "\n\n(Nama Lengkap)", plain))),
            ("huruf Latin-1", Rich(new ParaFmt(), ("Café naïve di São Paulo, Ñandú, Müller & Søn: hemat 50% ± 5°.", plain))),
        };
    }

    [Fact]
    public void TableCellsDrawnWithoutABoxLineUpExactlyWithTheirTextBox()
    {
        var cases = PaintableParas();
        string path = BlockDocx("sel-digambar.docx", doc =>
        {
            // tiap paragraf di sel sempit dan sel lebar: pemenggalan baris diuji pada dua lebar
            var rows = cases.Select(c => new ERow(-1, new List<ECell>
            {
                new(-1, new List<EPara> { c.Para }),
                new(-1, new List<EPara> { c.Para.DeepCopy() }),
            })).ToList();
            doc.Body.Add(new ETable(-1, rows, new List<int> { 2600, 6200 }, simple: true));
        });
        Sta(() =>
        {
            var f = Open(path);
            var table = f.Doc.Body.OfType<ETable>().Single();
            var layoutOf = typeof(ParaHost).GetField("_layout", Any)!;
            var widthOf = typeof(ParaHost).GetField("_width", Any)!;
            for (int r = 0; r < cases.Count; r++)
                for (int c = 0; c < 2; c++)
                {
                    string name = $"{cases[r].Name}, sel {(c == 0 ? "sempit" : "lebar")}";
                    // tabel setinggi ini dipecah per bagian: munculkan bagian baris ini tanpa membuat kotak teksnya
                    var part = f.PartsOf(table).Single(t => t.Row0 <= r && r < t.Row1);
                    var host = Assert.IsType<TableHost>(f.Viewport.Ensure(part));
                    var p = table.Rows[r].Cells[c].Paras[0];
                    var cell = host.HostOf(p)!;
                    Assert.True(cell.Box == null, $"{name}: sudah dibuatkan kotak sebelum diklik");
                    var lay = (DocEditorForm.ParaLayout)layoutOf.GetValue(cell)!;   // tata letak yang sedang digambar
                    Assert.True(lay.Lines.Count > (c == 0 ? 1 : 0), $"{name}: hanya {lay.Lines.Count} baris");
                    using (var shot = f.RenderParaForTest(p, (int)widthOf.GetValue(cell)!, lay.TextHeight + 2, Color.White)!)
                        AssertInkInsideLines(name, p, lay, shot);

                    int height = cell.Height;
                    var box = cell.Realize();
                    Pump(30);
                    AssertSameLayout(name, p, lay, box);
                    Assert.True(height == cell.Height, $"{name}: tinggi sel {height} menjadi {cell.Height} setelah kotaknya dibuat");
                }
            Close(f);
        });
    }

    [Fact]
    public void LineBreakInsideParagraphGetsNoParagraphSpacing()
    {
        // pindah baris di paragraf yang sama (Shift+Enter, w:br) seperti Word: tanpa spasi sesudah/sebelum di antara barisnya,
        // dan baris berikutnya tidak memakai indentasi baris pertama (dulu tiap baris menjadi paragraf RichEdit sendiri)
        var para = Rich(new ParaFmt(Before: 240, After: 480, FirstLine: 720), ("Kepada Yth.\nBapak Ketua RT 05\ndi Tempat", CharFmt.EMPTY));
        string path = BlockDocx("ganti-baris.docx", doc => doc.Body.Add(new ETable(-1,
            new List<ERow> { new(-1, new List<ECell> { new(-1, new List<EPara> { para }) }) }, new List<int> { 6000 }, simple: true)));
        Sta(() =>
        {
            var f = Open(path);
            var table = f.Doc.Body.OfType<ETable>().Single();
            var host = Assert.IsType<TableHost>(f.Viewport.Ensure(f.PartsOf(table).Single()));
            var p = table.Rows[0].Cells[0].Paras[0];
            var cell = host.HostOf(p)!;
            var lay = (DocEditorForm.ParaLayout)typeof(ParaHost).GetField("_layout", Any)!.GetValue(cell)!;
            Assert.Equal(3, lay.Lines.Count);
            for (int k = 1; k < 3; k++)
            {
                Assert.Equal(lay.Lines[k - 1].Top + lay.Lines[k - 1].Height, lay.Lines[k].Top);
                Assert.True(lay.Lines[k].X < lay.Lines[0].X, $"baris {k} memakai indentasi baris pertama");
            }
            var box = cell.Realize();
            Pump(30);
            AssertSameLayout("ganti baris", p, lay, box);
            Assert.Equal(p.Text, box.Text);   // teks model tetap memakai \n
            Close(f);
        });
    }

    /// <summary>Tiap huruf di baris, posisi x, dan garis dasar yang sama dengan kotak teks RichEdit-nya.</summary>
    private static void AssertSameLayout(string name, EPara p, DocEditorForm.ParaLayout lay, ParaBox box)
    {
        bool below = lay.LineRule is "exact" or "atLeast";   // spasi "tepat" dan "paling sedikit" ada di atas teks
        dynamic doc = TextDocument(box);
        for (int k = 0; k < lay.Lines.Count; k++)
        {
            var ln = lay.Lines[k];
            int x = 1 + ln.X + lay.Align switch { 1 => (ln.Avail - ln.Width) / 2, 2 => ln.Avail - ln.Width, _ => 0 };
            int baseline = ln.Top + (below ? ln.Height - ln.Natural : 0) + ln.Ascent;
            for (int i = ln.Start; i < ln.End; i++)
            {
                if (p.Text[i] is not (' ' or '\n'))
                {
                    string at = $"{name}: huruf {i} '{p.Text[i]}' di baris {k}";
                    int line = box.GetLineFromCharIndex(i);
                    Assert.True(line == k, $"{at}: kotak teks menaruhnya di baris {line}");
                    int boxX = box.GetPositionFromCharIndex(i).X;
                    Assert.True(boxX == x, $"{at}: digambar di x={x}, kotak teks x={boxX}");
                    int boxBaseline = BaselineOf(doc, box, i);
                    Assert.True(boxBaseline == baseline, $"{at}: garis dasar {baseline}, kotak teks {boxBaseline} (baris: atas {ln.Top}, tinggi {ln.Height}, alami {ln.Natural}, ascent {ln.Ascent}; spasi {p.Pf.Line} {lay.LineRule})");
                }
                x += lay.W[i];
            }
        }
    }

    /// <summary>Model objek teks (TOM) kotak ini: satu-satunya cara membaca garis dasar huruf dari RichEdit sendiri.</summary>
    private static dynamic TextDocument(ParaBox box)
    {
        SendMessage(box.Handle, 0x043C, IntPtr.Zero, out IntPtr ole);   // EM_GETOLEINTERFACE
        Assert.NotEqual(IntPtr.Zero, ole);
        try { return Marshal.GetObjectForIUnknown(ole); }
        finally { Marshal.Release(ole); }
    }

    /// <summary>Garis dasar huruf ke-<paramref name="i"/> menurut RichEdit, dalam koordinat kotaknya.</summary>
    private static int BaselineOf(dynamic doc, ParaBox box, int i)
    {
        const int TomStart = 0x20, TaBaseline = 24, TomAllowOffClient = 0x200;
        int x = 0, y = 0;
        doc.Range(i, i + 1).GetPoint(TomStart | TaBaseline | TomAllowOffClient, out x, out y);
        return box.PointToClient(new Point(x, y)).Y;
    }

    [DllImport("user32.dll")] private static extern IntPtr SendMessage(IntPtr hwnd, int msg, IntPtr wParam, out IntPtr lParam);

    /// <summary>Gambar sel benar-benar berisi teks: tiap baris yang berhuruf bertinta, dan tak ada tinta di luar baris.</summary>
    private static void AssertInkInsideLines(string name, EPara p, DocEditorForm.ParaLayout lay, Bitmap shot)
    {
        var ink = InkRows(shot);
        for (int k = 0; k < lay.Lines.Count; k++)
        {
            var ln = lay.Lines[k];
            if (!Enumerable.Range(ln.Start, ln.End - ln.Start).Any(i => p.Text[i] is not (' ' or '\n'))) continue;
            Assert.True(Enumerable.Range(ln.Top, ln.Height).Any(y => y < ink.Length && ink[y]), $"{name}: baris {k} tidak tergambar");
        }
        for (int y = 0; y < ink.Length; y++)
            Assert.True(!ink[y] || lay.Lines.Any(ln => y >= ln.Top && y < ln.Top + ln.Height), $"{name}: ada tinta di luar baris, y={y}");
    }

    /// <summary>Baris piksel yang lebih gelap dari latar putih.</summary>
    private static bool[] InkRows(Bitmap bmp)
    {
        var rows = new bool[bmp.Height];
        var data = bmp.LockBits(new Rectangle(Point.Empty, bmp.Size), ImageLockMode.ReadOnly, PixelFormat.Format32bppArgb);
        try
        {
            var px = new int[data.Width];
            for (int y = 0; y < data.Height; y++)
            {
                Marshal.Copy(data.Scan0 + y * data.Stride, px, 0, data.Width);
                rows[y] = px.Any(v => (v & 0xFF) < 200 || ((v >> 8) & 0xFF) < 200 || ((v >> 16) & 0xFF) < 200);
            }
        }
        finally { bmp.UnlockBits(data); }
        return rows;
    }
}
