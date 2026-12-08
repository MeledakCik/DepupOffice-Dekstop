using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;

namespace DepupOfficeDesktop.Core
{
    /// <summary>
    /// Simpan hasil Editor PDF tanpa merender ulang halaman, dengan cara yang sama seperti watermark &amp; nomor halaman:
    /// isi halaman asli (teks, font, vektor, foto) tetap, perubahan ditulis di atasnya. Halaman tanpa perubahan disalin
    /// apa adanya. Halaman yang punya area ditutup diganti gambar utuh: bila hanya ditimpa kotak, teks di bawahnya masih
    /// bisa disalin dan dicari. Isi lama halaman itu (aliran isi, gambar, anotasi, isian formulir) ikut dibuang dari berkas.
    /// </summary>
    public static class PdfEditSave
    {
        public abstract class PageEdit : IDisposable
        {
            public virtual void Dispose() { }
        }

        /// <summary>
        /// Lapisan di atas isi halaman asli. Koordinat dalam piksel bitmap halaman di editor (asal kiri-atas, y ke bawah);
        /// dipetakan ke halaman PDF sesuai ukuran tampil dan putaran /Rotate-nya.
        /// </summary>
        public sealed class Layer : PageEdit
        {
            public float PixelWidth { get; }
            public float PixelHeight { get; }
            internal readonly List<Op> Ops = new();

            public Layer(float pixelWidth, float pixelHeight)
            {
                PixelWidth = Math.Max(1f, pixelWidth);
                PixelHeight = Math.Max(1f, pixelHeight);
            }

            public bool IsEmpty => Ops.Count == 0;

            /// <summary>Kotak berisi; warna beralfa (sorot) ditulis transparan.</summary>
            public void Fill(RectangleF r, Color c)
            {
                if (r.Width > 0 && r.Height > 0 && c.A > 0) Ops.Add(new FillOp(r, c));
            }

            /// <summary>Garis tepi kotak; tebal garis dalam piksel, di tengah tepi seperti GDI+.</summary>
            public void Stroke(RectangleF r, Color c, float width)
            {
                if (c.A > 0 && width > 0) Ops.Add(new StrokeOp(r, c, width));
            }

            /// <summary>Goresan pena dengan ujung &amp; sambungan bulat; satu titik menjadi bulatan.</summary>
            public void Polyline(IReadOnlyList<PointF> points, Color c, float width)
            {
                if (points.Count > 0 && c.A > 0 && width > 0) Ops.Add(new LineOp(points.ToArray(), c, width));
            }

            /// <summary>
            /// Gambar di kotak <paramref name="r"/>. Bitmap disalin (pemanggil tetap pemiliknya) dengan resolusi paling banyak
            /// 2,5× ukuran kotak: tetap tajam saat dicetak tanpa membawa foto 12 MP utuh ke dalam PDF.
            /// </summary>
            public void Image(Bitmap bmp, RectangleF r)
            {
                if (r.Width <= 0 || r.Height <= 0 || bmp.Width <= 0 || bmp.Height <= 0) return;
                double scale = Math.Min(1.0, Math.Max(r.Width * 2.5 / bmp.Width, r.Height * 2.5 / bmp.Height));
                int w = Math.Max(1, (int)Math.Round(bmp.Width * scale)), h = Math.Max(1, (int)Math.Round(bmp.Height * scale));
                var copy = new Bitmap(w, h, PixelFormat.Format32bppArgb);
                try
                {
                    using var g = Graphics.FromImage(copy);
                    g.CompositingMode = CompositingMode.SourceCopy;
                    g.InterpolationMode = w == bmp.Width && h == bmp.Height ? InterpolationMode.NearestNeighbor : InterpolationMode.HighQualityBicubic;
                    g.PixelOffsetMode = PixelOffsetMode.HighQuality;
                    using var wrap = new ImageAttributes();
                    wrap.SetWrapMode(WrapMode.TileFlipXY);   // tanpa garis gelap di tepi hasil perkecil
                    g.DrawImage(bmp, new Rectangle(0, 0, w, h), 0, 0, bmp.Width, bmp.Height, GraphicsUnit.Pixel, wrap);
                }
                catch { copy.Dispose(); throw; }
                Ops.Add(new ImageOp(copy, r));
            }

            /// <summary>Teks tak terlihat (bisa dicari &amp; disalin) yang direntangkan selebar kotak satu baris <paramref name="line"/>.</summary>
            public void HiddenText(string text, RectangleF line)
            {
                if (!string.IsNullOrWhiteSpace(text) && line.Width > 0 && line.Height > 0) Ops.Add(new TextOp(text, line));
            }

            public override void Dispose()
            {
                foreach (var op in Ops) if (op is ImageOp i) i.Bitmap.Dispose();
                Ops.Clear();
            }
        }

        /// <summary>Halaman diganti gambar utuh (JPEG) + teks OCR tak terlihat; isi asli halaman tidak ikut tersimpan.</summary>
        public sealed class Flat : PageEdit
        {
            public byte[] Jpeg { get; }
            public int Width { get; }
            public int Height { get; }
            public OcrPage? Ocr { get; }

            public Flat(byte[] jpeg, int width, int height, OcrPage? ocr = null)
            {
                Jpeg = jpeg; Width = Math.Max(1, width); Height = Math.Max(1, height); Ocr = ocr;
            }
        }

        internal abstract record Op;
        internal sealed record FillOp(RectangleF R, Color C) : Op;
        internal sealed record StrokeOp(RectangleF R, Color C, float W) : Op;
        internal sealed record LineOp(PointF[] P, Color C, float W) : Op;
        internal sealed record ImageOp(Bitmap Bitmap, RectangleF R) : Op;
        internal sealed record TextOp(string Text, RectangleF R) : Op;

        /// <summary>
        /// Tulis <paramref name="f"/> ke <paramref name="outPath"/> dengan perubahan per halaman (null = halaman asli apa
        /// adanya). Berkas ditulis lewat berkas sementara di folder yang sama. Hasil tidak memakai password, juga bila PDF
        /// asli berpassword.
        /// </summary>
        public static void Save(PdfFile f, string outPath, IReadOnlyList<PageEdit?> edits)
        {
            var pages = f.Pages();
            if (edits.Count != pages.Count) throw new ArgumentException("Jumlah halaman tidak cocok dengan PDF asli.", nameof(edits));
            string tmp = outPath + "." + Guid.NewGuid().ToString("N") + ".tmp";
            try
            {
                using (var fs = File.Create(tmp))
                    PdfSave.Write(f, fs, null, ctx => Apply(ctx, f, pages, edits));
                File.Move(tmp, outPath, overwrite: true);
            }
            finally
            {
                try { if (File.Exists(tmp)) File.Delete(tmp); }
                catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { }
            }
        }

        private static void Apply(PdfSave.Ctx ctx, PdfFile f, List<PdfFile.Page> pages, IReadOnlyList<PageEdit?> edits)
        {
            var removedAnnots = new HashSet<int>();
            bool anyFlat = false;
            for (int i = 0; i < pages.Count; i++)
            {
                switch (edits[i])
                {
                    case Layer { IsEmpty: false } layer:
                        WriteLayer(ctx, f, pages[i], layer);
                        break;
                    case Flat flat:
                        WriteFlat(ctx, f, pages[i], flat, removedAnnots);
                        anyFlat = true;
                        break;
                }
            }
            if (anyFlat)
            {
                PruneFields(ctx, f, removedAnnots);
                // pohon tag aksesibilitas bisa memuat teks halaman yang ditutup (/ActualText, /Alt) dan kini tidak cocok lagi
                ctx.Catalog["StructTreeRoot"] = null;
                ctx.Catalog["MarkInfo"] = null;
            }
            DropUnreachable(ctx, f);
        }

        // ------------------------------------------------------------------ lapisan di atas isi asli

        private static void WriteLayer(PdfSave.Ctx ctx, PdfFile f, PdfFile.Page p, Layer layer)
        {
            var (cm, vw, vh) = PdfToolsX.VisualSpace(p);
            float sx = vw / layer.PixelWidth, sy = vh / layer.PixelHeight, sw = (sx + sy) / 2f;
            string X(float px) => PdfToolsX.F(px * sx);
            string Y(float py) => PdfToolsX.F(vh - py * sy);
            string Box(RectangleF r) => $"{X(r.Left)} {Y(r.Bottom)} {PdfToolsX.F(r.Width * sx)} {PdfToolsX.F(r.Height * sy)}";

            var alphas = new HashSet<int>();
            string Alpha(Color c)
            {
                if (c.A >= 255) return "";
                alphas.Add(c.A);
                return $"/DpA{c.A} gs ";
            }

            var used = new HashSet<string>(f.RDict(p.Resources["XObject"])?.M.Keys ?? Enumerable.Empty<string>());
            var xobjects = new Dictionary<string, PRef>();
            var ops = new StringBuilder("q ").Append(cm).Append('\n');
            foreach (var op in layer.Ops)
            {
                switch (op)
                {
                    case FillOp o:
                        ops.Append("q ").Append(Alpha(o.C)).Append(PdfToolsX.Rgb(o.C)).Append(" rg ").Append(Box(o.R)).Append(" re f Q\n");
                        break;
                    case StrokeOp o:
                        ops.Append("q ").Append(Alpha(o.C)).Append(PdfToolsX.Rgb(o.C)).Append(" RG ").Append(PdfToolsX.F(o.W * sw))
                           .Append(" w 0 j ").Append(Box(o.R)).Append(" re S Q\n");
                        break;
                    case LineOp o:
                        ops.Append("q ").Append(Alpha(o.C)).Append(PdfToolsX.Rgb(o.C)).Append(" RG ").Append(PdfToolsX.F(o.W * sw)).Append(" w 1 J 1 j\n");
                        ops.Append(X(o.P[0].X)).Append(' ').Append(Y(o.P[0].Y)).Append(" m");
                        // satu titik: garis nol panjang berujung bulat = bulatan selebar pena
                        if (o.P.Length == 1) ops.Append(' ').Append(X(o.P[0].X)).Append(' ').Append(Y(o.P[0].Y)).Append(" l");
                        for (int k = 1; k < o.P.Length; k++)
                        {
                            ops.Append(k % 12 == 0 ? '\n' : ' ').Append(X(o.P[k].X)).Append(' ').Append(Y(o.P[k].Y)).Append(" l");
                        }
                        ops.Append(" S Q\n");
                        break;
                    case ImageOp o:
                        string name = UniqueName(used, "DpEd");
                        xobjects[name] = ImageXObject(ctx, o.Bitmap);
                        ops.Append($"q {PdfToolsX.F(o.R.Width * sx)} 0 0 {PdfToolsX.F(o.R.Height * sy)} {X(o.R.Left)} {Y(o.R.Bottom)} cm /{name} Do Q\n");
                        break;
                    case TextOp o:
                        ops.Append(HiddenLine(o.Text, o.R, sx, sy, vh));
                        break;
                }
            }
            ops.Append("Q\n");
            PdfToolsX.Overlay(ctx, f, p, ops.ToString(), alphas, xobjects);
            ctx.PageDict(p)["Thumb"] = null;   // gambar mini lama tanpa perubahan: biar penampil membuat ulang
        }

        private static string UniqueName(HashSet<string> used, string prefix)
        {
            for (int n = 1; ; n++)
            {
                string name = prefix + n;
                if (used.Add(name)) return name;
            }
        }

        /// <summary>
        /// Teks tak terlihat (mode 3) dengan Helvetica, direntangkan (Tz) selebar kotak baris agar pilihan teks di penampil
        /// kira-kira menutupi tulisan yang tampak.
        /// </summary>
        private static string HiddenLine(string text, RectangleF r, float sx, float sy, float vh)
        {
            string s = text.Replace('\t', ' ').Replace('\r', ' ').Replace('\n', ' ').Trim();
            if (s.Length == 0 || r.Width <= 0 || r.Height <= 0) return "";
            float h = r.Height * sy, w = r.Width * sx;
            float size = Math.Clamp(h * 0.8f, 1f, 300f);
            float natural = Math.Max(0.1f, PdfCanvas.Measure(s, size));
            float tz = Math.Clamp(w / natural * 100f, 5f, 1000f);
            float x = r.Left * sx, y = vh - r.Bottom * sy + h * 0.22f;
            return $"BT 3 Tr /DpFR {PdfToolsX.F(size)} Tf {PdfToolsX.F(tz)} Tz 1 0 0 1 {PdfToolsX.F(x)} {PdfToolsX.F(y)} Tm {PdfCanvas.Lit(s)} Tj ET\n";
        }

        /// <summary>
        /// Gambar sebagai XObject. Beralfa: Flate + SMask (tetap transparan, tanpa tepi gelap). Tanpa alfa: JPEG untuk foto,
        /// Flate untuk gambar berwarna sedikit (tanda tangan, logo) agar garisnya tetap tajam.
        /// </summary>
        private static PRef ImageXObject(PdfSave.Ctx ctx, Bitmap bmp)
        {
            int w = bmp.Width, h = bmp.Height;
            var rgb = new byte[w * h * 3];
            var alpha = new byte[w * h];
            bool transparent = false;
            var colors = new HashSet<int>();
            int sampleStep = Math.Max(1, (w * h) / 4096);
            var bd = bmp.LockBits(new Rectangle(0, 0, w, h), ImageLockMode.ReadOnly, PixelFormat.Format32bppArgb);
            try
            {
                var row = new byte[w * 4];
                for (int y = 0; y < h; y++)
                {
                    Marshal.Copy(bd.Scan0 + y * bd.Stride, row, 0, w * 4);
                    for (int x = 0; x < w; x++)
                    {
                        int i = y * w + x;
                        byte a = row[x * 4 + 3];
                        alpha[i] = a;
                        if (a < 255) transparent = true;
                        rgb[i * 3] = row[x * 4 + 2]; rgb[i * 3 + 1] = row[x * 4 + 1]; rgb[i * 3 + 2] = row[x * 4];
                        if (i % sampleStep == 0 && colors.Count <= 512) colors.Add(BitConverter.ToInt32(row, x * 4) & 0xFFFFFF);
                    }
                }
            }
            finally { bmp.UnlockBits(bd); }

            var d = new PDict();
            d["Type"] = new PName("XObject");
            d["Subtype"] = new PName("Image");
            d["Width"] = (long)w;
            d["Height"] = (long)h;
            d["ColorSpace"] = new PName("DeviceRGB");
            d["BitsPerComponent"] = 8L;
            byte[] data;
            if (!transparent && colors.Count > 512)
            {
                data = PdfEngine.EncodeJpeg(bmp, 90);
                d["Filter"] = new PName("DCTDecode");
            }
            else
            {
                data = Pdf.Deflate(rgb);
                d["Filter"] = new PName("FlateDecode");
            }
            if (transparent)
            {
                var sm = new PDict();
                sm["Type"] = new PName("XObject");
                sm["Subtype"] = new PName("Image");
                sm["Width"] = (long)w;
                sm["Height"] = (long)h;
                sm["ColorSpace"] = new PName("DeviceGray");
                sm["BitsPerComponent"] = 8L;
                sm["Filter"] = new PName("FlateDecode");
                d["SMask"] = ctx.Add(new PStream(sm, Pdf.Deflate(alpha)));
            }
            return ctx.Add(new PStream(d, data));
        }

        // ------------------------------------------------------------------ halaman diratakan

        private static void WriteFlat(PdfSave.Ctx ctx, PdfFile f, PdfFile.Page p, Flat flat, HashSet<int> removedAnnots)
        {
            var (cm, vw, vh) = PdfToolsX.VisualSpace(p);
            var img = new PDict();
            img["Type"] = new PName("XObject");
            img["Subtype"] = new PName("Image");
            img["Width"] = (long)flat.Width;
            img["Height"] = (long)flat.Height;
            img["ColorSpace"] = new PName("DeviceRGB");
            img["BitsPerComponent"] = 8L;
            img["Filter"] = new PName("DCTDecode");
            var imgRef = ctx.Add(new PStream(img, flat.Jpeg));

            var ops = new StringBuilder("q ").Append(cm).Append('\n');
            ops.Append($"q {PdfToolsX.F(vw)} 0 0 {PdfToolsX.F(vh)} 0 0 cm /DpPg Do Q\n");
            if (flat.Ocr is { Lines.Count: > 0 } ocr)
            {
                float ow = ocr.Width > 0 ? ocr.Width : flat.Width, oh = ocr.Height > 0 ? ocr.Height : flat.Height;
                foreach (var line in ocr.Lines) ops.Append(HiddenLine(line.Text, line.Box, vw / ow, vh / oh, vh));
            }
            ops.Append("Q\n");

            var pd = ctx.PageDict(p);
            var cd = new PDict();
            cd["Filter"] = new PName("FlateDecode");
            pd["Contents"] = ctx.Add(new PStream(cd, Pdf.Deflate(Pdf.Latin1.GetBytes(ops.ToString()))));
            var font = new PDict();
            font["Type"] = new PName("Font");
            font["Subtype"] = new PName("Type1");
            font["BaseFont"] = new PName("Helvetica");
            font["Encoding"] = new PName("WinAnsiEncoding");
            var fonts = new PDict();
            fonts["DpFR"] = ctx.Add(font);
            var xo = new PDict();
            xo["DpPg"] = imgRef;
            var res = new PDict();
            res["XObject"] = xo;
            res["Font"] = fonts;
            pd["Resources"] = res;

            // anotasi (tautan, isian formulir, catatan) sudah tergambar di halaman; bila dibiarkan, isinya tampil lagi di atas
            // area yang ditutup. Data pribadi aplikasi pembuat & gambar mini juga memuat isi lama halaman.
            if (f.Res(pd["Annots"]) is List<object?> annots)
                foreach (var a in annots) if (a is PRef r) removedAnnots.Add(r.Num);
            foreach (var key in new[] { "Annots", "Thumb", "PieceInfo", "Metadata", "StructParents", "Group" }) pd[key] = null;
        }

        /// <summary>Isian formulir yang widget-nya ikut dibuang (halaman diratakan) dihapus dari AcroForm: nilainya tidak tertinggal di berkas.</summary>
        private static void PruneFields(PdfSave.Ctx ctx, PdfFile f, HashSet<int> removedAnnots)
        {
            var catalog = ctx.Catalog;
            var acroObj = catalog["AcroForm"];
            var acro = f.RDict(acroObj);
            if (acro == null || removedAnnots.Count == 0) return;
            var dropped = new HashSet<int>();

            List<object?> Prune(List<object?> items, int depth)
            {
                var keep = new List<object?>(items.Count);
                foreach (var item in items)
                {
                    if (item is PRef r && (removedAnnots.Contains(r.Num) || dropped.Contains(r.Num))) { dropped.Add(r.Num); continue; }
                    var d = item is PRef rr && ctx.Objs.TryGetValue(rr.Num, out var mine) ? mine as PDict : f.RDict(item);
                    if (d != null && depth < 32 && f.Res(d["Kids"]) is List<object?> kids && kids.Count > 0)
                    {
                        var left = Prune(kids, depth + 1);
                        if (left.Count == 0)
                        {
                            if (item is PRef pr) dropped.Add(pr.Num);
                            continue;
                        }
                        if (left.Count != kids.Count)
                        {
                            var copy = new PDict(d);
                            copy["Kids"] = left;
                            if (item is PRef pr) ctx.Put(pr, copy);
                            else { keep.Add(copy); continue; }
                        }
                    }
                    keep.Add(item);
                }
                return keep;
            }

            var updated = new PDict(acro);
            if (f.Res(acro["Fields"]) is List<object?> fields) updated["Fields"] = Prune(fields, 0);
            if (f.Res(acro["CO"]) is List<object?> co) updated["CO"] = co.Where(x => !(x is PRef r && dropped.Contains(r.Num))).ToList();
            updated["XFA"] = null;   // data XFA menyimpan nilai isian sendiri
            if (acroObj is PRef ar) ctx.Put(ar, updated); else catalog["AcroForm"] = updated;
        }

        /// <summary>
        /// Objek yang tidak lagi dirujuk dari katalog/info (isi lama halaman yang diratakan, gambar &amp; font yang hanya
        /// dipakainya) tidak ditulis. PdfSave menulis semua objek berkas, termasuk yang tak terpakai.
        /// </summary>
        private static void DropUnreachable(PdfSave.Ctx ctx, PdfFile f)
        {
            object? Get(int n) => ctx.Objs.TryGetValue(n, out var o) ? o : f.Obj(n);
            var seen = new HashSet<int>();
            var stack = new Stack<object?>();
            stack.Push(f.Trailer["Root"]);
            if (ctx.InfoRef != null) stack.Push(ctx.InfoRef);
            else if (!ctx.DropInfo) stack.Push(f.Trailer["Info"]);
            while (stack.Count > 0)
            {
                switch (stack.Pop())
                {
                    case PRef r:
                        if (seen.Add(r.Num)) stack.Push(Get(r.Num));
                        break;
                    case PDict d:
                        foreach (var v in d.M.Values) stack.Push(v);
                        break;
                    case List<object?> l:
                        foreach (var v in l) stack.Push(v);
                        break;
                    case PStream s:
                        stack.Push(s.Dict);
                        break;
                }
            }
            foreach (int n in f.ObjectNumbers()) if (!seen.Contains(n)) ctx.Objs[n] = null;
            foreach (int n in ctx.Objs.Keys.ToList()) if (!seen.Contains(n)) ctx.Objs[n] = null;
        }
    }
}
