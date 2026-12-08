using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.IO.Compression;
using System.Runtime.CompilerServices;
using System.Text.Json;
using DepupOfficeDesktop.Core;

namespace DepupOfficeDesktop.Forms
{
    /// <summary>
    /// Salinan otomatis Editor PDF (<see cref="Recovery"/>). Yang disimpan adalah objek edit per halaman (teks, kotak,
    /// coretan, gambar), bukan PDF yang sudah dipipihkan, sehingga setelah dipulihkan semuanya masih bisa digeser, diubah,
    /// dan dihapus. PDF atau gambar sumber tidak berubah selama disunting, jadi disimpan sekali sebagai lampiran salinan.
    /// </summary>
    internal static class PdfEditRecovery
    {
        /// <summary>Nama lampiran untuk PDF/gambar sumber (<see cref="Recovery.WriteAttachment"/>).</summary>
        public const string SourceAttachment = "sumber";

        public sealed class State
        {
            /// <summary>Tujuan Ctrl+S sebelum aplikasi tertutup; null = pilih lokasi saat menyimpan.</summary>
            public string? SavePath;
            /// <summary>Ekstensi berkas sumber (.pdf, .jpg, ...), untuk nama salinan sumber saat dipulihkan.</summary>
            public string SourceExt = ".pdf";
            /// <summary>Ukuran gambar halaman tempat koordinat objek berlaku.</summary>
            public List<Size> Pages = new();
            public List<List<EditObj>> Objects = new();
            /// <summary>Gambar yang dibuat saat membaca: pemiliknya editor (dibuang saat jendela ditutup).</summary>
            public List<Bitmap> Bitmaps = new();
        }

        private sealed class Manifest
        {
            public int Version = 1;
            public string? SavePath;
            public string SourceExt = ".pdf";
            public List<PageDto> Pages = new();
        }

        private sealed class PageDto
        {
            public int W, H;
            public List<ObjDto> Objects = new();
        }

        private sealed class ObjDto
        {
            public string T = "";
            public float X, Y, W, H;
            public string? Text, Font, Image;
            public float Size, Width;
            public bool B, I, U;
            public int Ink, Align, Kind, Fill, Line;
            public float[]? Points;
        }

        private static readonly JsonSerializerOptions Json = new() { IncludeFields = true };
        private const string ManifestName = "edit.json";

        /// <summary>PNG gambar yang sudah pernah ditulis: salinan berkala tidak perlu mengodekan tanda tangan yang sama lagi.</summary>
        private static readonly ConditionalWeakTable<Bitmap, byte[]> PngCache = new();

        public static void Write(string path, State s)
        {
            using var fs = new FileStream(path, FileMode.Create, FileAccess.Write, FileShare.None);
            using var zip = new ZipArchive(fs, ZipArchiveMode.Create);
            var manifest = new Manifest { SavePath = s.SavePath, SourceExt = s.SourceExt };
            var written = new Dictionary<Bitmap, string>(ReferenceEqualityComparer.Instance);
            for (int i = 0; i < s.Pages.Count; i++)
            {
                var page = new PageDto { W = s.Pages[i].Width, H = s.Pages[i].Height };
                if (i < s.Objects.Count)
                    foreach (var o in s.Objects[i])
                    {
                        var d = new ObjDto { X = o.Bounds.X, Y = o.Bounds.Y, W = o.Bounds.Width, H = o.Bounds.Height };
                        switch (o)
                        {
                            case TextObj t:
                                d.T = "text"; d.Text = t.Text; d.Font = t.FontName; d.Size = t.SizePx;
                                d.B = t.Bold; d.I = t.Italic; d.U = t.Underline; d.Ink = t.Ink.ToArgb(); d.Align = (int)t.Align;
                                break;
                            case RectObj r:
                                d.T = "rect"; d.Kind = r.Kind; d.Fill = r.Fill.ToArgb(); d.Line = r.Line.ToArgb(); d.Width = r.LineW;
                                break;
                            case StrokeObj st:
                                d.T = "stroke"; d.Ink = st.Ink.ToArgb(); d.Width = st.Width;
                                var pts = st.Normalized;
                                d.Points = new float[pts.Length * 2];
                                for (int k = 0; k < pts.Length; k++) { d.Points[2 * k] = pts[k].X; d.Points[2 * k + 1] = pts[k].Y; }
                                break;
                            case ImageObj im:
                                d.T = "image";
                                if (!written.TryGetValue(im.Img, out var name))
                                {
                                    name = $"img/{written.Count}.png";
                                    written[im.Img] = name;
                                    var entry = zip.CreateEntry(name, CompressionLevel.NoCompression);   // PNG sudah terkompresi
                                    using var es = entry.Open();
                                    es.Write(Png(im.Img));
                                }
                                d.Image = name;
                                break;
                            default:
                                continue;
                        }
                        page.Objects.Add(d);
                    }
                manifest.Pages.Add(page);
            }
            var m = zip.CreateEntry(ManifestName, CompressionLevel.Fastest);
            using var ms = m.Open();
            JsonSerializer.Serialize(ms, manifest, Json);
        }

        private static byte[] Png(Bitmap bmp)
        {
            lock (PngCache)
            {
                if (PngCache.TryGetValue(bmp, out var cached)) return cached;
                using var ms = new MemoryStream();
                bmp.Save(ms, ImageFormat.Png);
                var bytes = ms.ToArray();
                PngCache.AddOrUpdate(bmp, bytes);
                return bytes;
            }
        }

        /// <summary>Baca salinan; null = rusak atau bukan salinan Editor PDF.</summary>
        public static State? Read(byte[] payload)
        {
            var created = new List<Bitmap>();
            try
            {
                using var zip = new ZipArchive(new MemoryStream(payload), ZipArchiveMode.Read);
                var me = zip.GetEntry(ManifestName);
                if (me == null) return null;
                Manifest? manifest;
                using (var ms = me.Open()) manifest = JsonSerializer.Deserialize<Manifest>(ms, Json);
                if (manifest == null || manifest.Version != 1) return null;
                var s = new State { SavePath = manifest.SavePath, SourceExt = SafeExt(manifest.SourceExt) };
                var images = new Dictionary<string, Bitmap>();
                foreach (var page in manifest.Pages)
                {
                    s.Pages.Add(new Size(Math.Max(1, page.W), Math.Max(1, page.H)));
                    var list = new List<EditObj>();
                    foreach (var d in page.Objects)
                    {
                        var bounds = new RectangleF(d.X, d.Y, d.W, d.H);
                        EditObj? o = d.T switch
                        {
                            "text" => new TextObj
                            {
                                Text = d.Text ?? "", FontName = string.IsNullOrWhiteSpace(d.Font) ? "Segoe UI" : d.Font!, SizePx = d.Size > 0 ? d.Size : 28f,
                                Bold = d.B, Italic = d.I, Underline = d.U, Ink = Color.FromArgb(d.Ink),
                                Align = Enum.IsDefined(typeof(StringAlignment), d.Align) ? (StringAlignment)d.Align : StringAlignment.Near
                            },
                            "rect" => new RectObj { Kind = Math.Clamp(d.Kind, 0, 2), Fill = Color.FromArgb(d.Fill), Line = Color.FromArgb(d.Line), LineW = d.Width > 0 ? d.Width : 3f },
                            "stroke" when d.Points is { Length: >= 2 } p => new StrokeObj(Points(p), Color.FromArgb(d.Ink), d.Width > 0 ? d.Width : 3f),
                            "image" when d.Image != null && Image(zip, d.Image, images, created) is { } bmp => new ImageObj(bmp),
                            _ => null
                        };
                        if (o == null) continue;
                        o.Bounds = bounds;
                        list.Add(o);
                    }
                    s.Objects.Add(list);
                }
                s.Bitmaps.AddRange(created);
                return s;
            }
            catch (Exception ex) when (ex is InvalidDataException or JsonException or IOException or ArgumentException or NotSupportedException)
            {
                foreach (var b in created) b.Dispose();
                return null;
            }
        }

        private static PointF[] Points(float[] flat)
        {
            var pts = new PointF[flat.Length / 2];
            for (int k = 0; k < pts.Length; k++) pts[k] = new PointF(flat[2 * k], flat[2 * k + 1]);
            return pts;
        }

        private static Bitmap? Image(ZipArchive zip, string name, Dictionary<string, Bitmap> seen, List<Bitmap> created)
        {
            if (seen.TryGetValue(name, out var known)) return known;
            var entry = zip.GetEntry(name);
            if (entry == null) return null;
            using var es = entry.Open();
            using var ms = new MemoryStream();
            es.CopyTo(ms);
            ms.Position = 0;
            using var raw = System.Drawing.Image.FromStream(ms);
            var bmp = new Bitmap(raw);
            created.Add(bmp);
            seen[name] = bmp;
            return bmp;
        }

        private static string SafeExt(string ext) =>
            ext.ToLowerInvariant() is ".pdf" or ".jpg" or ".jpeg" or ".png" or ".bmp" ? ext.ToLowerInvariant() : ".pdf";

        /// <summary>
        /// Objek dengan koordinat halaman berukuran berbeda (halaman dirender ulang dengan resolusi lain saat dipulihkan):
        /// posisi, ukuran huruf, dan tebal garis ikut diskalakan.
        /// </summary>
        public static EditObj Scale(EditObj o, float sx, float sy)
        {
            var b = new RectangleF(o.Bounds.X * sx, o.Bounds.Y * sy, o.Bounds.Width * sx, o.Bounds.Height * sy);
            switch (o)
            {
                case TextObj t: t.SizePx *= sy; break;
                case RectObj r: r.LineW *= sy; break;
                case StrokeObj st: return new StrokeObj(st.Normalized, st.Ink, st.Width * sy) { Bounds = b };
            }
            o.Bounds = b;
            return o;
        }
    }
}
