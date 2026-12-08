using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Text;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace DepupOfficeDesktop.Core
{
    /// <summary>
    /// Pratinjau halaman pertama untuk kartu "Baru dibuka" (PDF, Word, Excel/CSV, PowerPoint, gambar, teks).
    /// Dibuat di latar dan disimpan HANYA di memori: tidak ada salinan isi dokumen yang tertinggal di folder cache.
    /// Dokumen Terlindungi dan PDF berpassword tidak pernah dipratinjau.
    /// </summary>
    internal static class ThumbCache
    {
        private const int MaxEntries = 24;
        /// <summary>Lebar render (px); kartu menampilkannya lebih kecil, jadi tetap tajam di layar 150–200%.</summary>
        private const int RenderWidth = 480;

        private static readonly Dictionary<string, Bitmap?> Cache = new();
        private static readonly LinkedList<string> Order = new();
        private static readonly HashSet<string> Pending = new();
        private static readonly object Gate = new();

        private static string? Key(string path)
        {
            try
            {
                var fi = new FileInfo(path);
                return fi.Exists ? $"{fi.FullName.ToLowerInvariant()}|{fi.LastWriteTimeUtc.Ticks}|{fi.Length}" : null;
            }
            catch { return null; }
        }

        /// <summary>Pratinjau yang sudah dibuat (true + null = sudah dicoba tetapi tidak tersedia).</summary>
        public static bool TryGet(string path, out Bitmap? bmp)
        {
            bmp = null;
            string? key = Key(path);
            if (key == null) return true;
            lock (Gate) return Cache.TryGetValue(key, out bmp);
        }

        /// <summary>Buat pratinjau di latar; <paramref name="done"/> dipanggil di thread UI milik <paramref name="ui"/>.</summary>
        public static void Request(string path, Control ui, Action<Bitmap> done)
        {
            string? key = Key(path);
            if (key == null) return;
            lock (Gate)
            {
                if (Cache.TryGetValue(key, out var have))
                {
                    if (have != null) done(have);
                    return;
                }
                if (!Pending.Add(key)) return;
            }
            Task.Run(() =>
            {
                Bitmap? bmp = null;
                try { bmp = Render(path); }
                catch { bmp = null; }   // berkas rusak / sedang dipakai: kartu tetap memakai ikon jenis berkas
                lock (Gate)
                {
                    Pending.Remove(key);
                    Cache[key] = bmp;
                    Order.AddLast(key);
                    // Pratinjau lama hanya dilepas dari cache, TIDAK di-Dispose: kartu yang masih tampil boleh terus
                    // melukisnya; GC membereskannya setelah kartu itu dibuang.
                    while (Order.Count > MaxEntries)
                    {
                        string old = Order.First!.Value;
                        Order.RemoveFirst();
                        Cache.Remove(old);
                    }
                }
                if (bmp == null) return;
                try
                {
                    if (!ui.IsDisposed && ui.IsHandleCreated)
                        ui.BeginInvoke(new Action(() => { if (!ui.IsDisposed) done(bmp); }));
                }
                catch (InvalidOperationException) { /* kontrol sudah ditutup */ }
            });
        }

        /// <summary>Render pratinjau (dipanggil di latar). Null bila jenis berkas tidak didukung atau isinya tidak boleh ditampilkan.</summary>
        internal static Bitmap? Render(string path)
        {
            string ext = Path.GetExtension(path).ToLowerInvariant();
            switch (ext)
            {
                case ".pdf":
                    if (ProtectedDoc.IsProtected(path) || PdfRenderer.IsEncrypted(path)) return null;
                    if (PdfRenderer.TryRenderRange(path, (int)(RenderWidth * 1.42f), 0, 1, out var pages) != PdfOpenStatus.Ok || pages.Count == 0)
                        return null;
                    for (int i = 1; i < pages.Count; i++) pages[i].Dispose();
                    return pages[0];
                case ".png": case ".jpg": case ".jpeg": case ".bmp": case ".gif": case ".webp":
                    return Picture(path);
                case ".pptx":
                    using (var r = new PptxRenderer(path))
                        return r.SlideCount > 0 ? r.RenderSlide(0, RenderWidth) : null;
                case ".docx":
                    return TextPage(OfficeReader.ReadDocx(path));
                case ".txt":
                    return TextPage(File.ReadLines(path).Take(60).Select(l => new OfficeReader.Paragraph(l)).ToList());
                case ".xlsx":
                    return SheetPage(OfficeReader.ReadXlsx(path));
                case ".csv":
                    return SheetPage(OfficeReader.ReadCsv(path));
            }
            return null;
        }

        private static Bitmap? Picture(string path)
        {
            using var fs = File.OpenRead(path);
            using var src = Image.FromStream(fs, false, false);
            float k = Math.Min(1f, RenderWidth / (float)Math.Max(src.Width, src.Height) * 1.4f);
            int w = Math.Max(1, (int)(src.Width * k)), h = Math.Max(1, (int)(src.Height * k));
            var bmp = new Bitmap(w, h);
            using var g = Graphics.FromImage(bmp);
            g.InterpolationMode = InterpolationMode.HighQualityBicubic;
            g.DrawImage(src, 0, 0, w, h);
            return bmp;
        }

        /// <summary>Halaman A4 mini berisi paragraf awal dokumen (teks sungguhan, sangat kecil seperti pratinjau Explorer).</summary>
        private static Bitmap TextPage(IReadOnlyList<OfficeReader.Paragraph> paras)
        {
            const int W = 600, H = 848, M = 62;
            var bmp = new Bitmap(W, H);
            using var g = Graphics.FromImage(bmp);
            g.Clear(Color.White);
            g.TextRenderingHint = TextRenderingHint.AntiAliasGridFit;
            using var ink = new SolidBrush(Color.FromArgb(0x26, 0x26, 0x26));
            float y = M;
            bool first = true;
            foreach (var p in paras)
            {
                if (y > H - M) break;
                string text = p.Text.Trim();
                if (text.Length == 0) { y += 10; continue; }
                bool title = first && (p.Bold || text.Length < 60);
                first = false;
                using var font = new Font("Segoe UI", title ? 22f : 12.5f, title || p.Bold ? FontStyle.Bold : FontStyle.Regular, GraphicsUnit.Pixel);
                using var sf = new StringFormat { Alignment = p.Align switch { 1 => StringAlignment.Center, 2 => StringAlignment.Far, _ => StringAlignment.Near }, Trimming = StringTrimming.Word };
                var size = g.MeasureString(text, font, W - 2 * M, sf);
                float h = Math.Min(size.Height, H - M - y);
                g.DrawString(text, font, ink, new RectangleF(M, y, W - 2 * M, h), sf);
                y += size.Height + (title ? 14 : 7);
            }
            return bmp;
        }

        /// <summary>Potongan lembar kerja: kepala kolom abu, garis kisi, angka rata kanan, baris tebal sesuai berkas.</summary>
        private static Bitmap? SheetPage(OfficeReader.Sheet? sheet)
        {
            if (sheet == null || sheet.Rows.Count == 0) return null;
            const int W = 680, H = 420, RowH = 26, HeadW = 34;
            var bmp = new Bitmap(W, H);
            using var g = Graphics.FromImage(bmp);
            g.Clear(Color.White);
            g.TextRenderingHint = TextRenderingHint.AntiAliasGridFit;
            using var font = new Font("Segoe UI", 12.5f, GraphicsUnit.Pixel);
            using var bold = new Font("Segoe UI", 12.5f, FontStyle.Bold, GraphicsUnit.Pixel);
            using var headFont = new Font("Segoe UI", 11.5f, GraphicsUnit.Pixel);
            using var ink = new SolidBrush(Color.FromArgb(0x26, 0x26, 0x26));
            using var muted = new SolidBrush(Color.FromArgb(0x70, 0x70, 0x70));
            using var head = new SolidBrush(Color.FromArgb(0xF1, 0xF0, 0xEC));
            using var grid = new Pen(Color.FromArgb(0xDD, 0xDB, 0xD6));

            int rows = Math.Min(sheet.Rows.Count, (H - RowH) / RowH);
            int colCount = Math.Min(8, sheet.Rows.Take(rows).Max(r => r.Count));
            var widths = new List<int>();
            int x0 = HeadW;
            for (int c = 0; c < colCount && x0 < W; c++)
            {
                int longest = sheet.Rows.Take(rows).Select(r => c < r.Count ? r[c].Length : 0).DefaultIfEmpty(0).Max();
                int w = Math.Clamp(longest * 8 + 18, 64, 210);
                widths.Add(w);
                x0 += w;
            }
            int gridW = Math.Min(W, x0);
            g.FillRectangle(head, 0, 0, W, RowH);
            g.FillRectangle(head, 0, 0, HeadW, H);
            using var center = new StringFormat { Alignment = StringAlignment.Center, LineAlignment = StringAlignment.Center };
            using var left = new StringFormat { LineAlignment = StringAlignment.Center, Trimming = StringTrimming.EllipsisCharacter, FormatFlags = StringFormatFlags.NoWrap };
            using var right = new StringFormat { Alignment = StringAlignment.Far, LineAlignment = StringAlignment.Center, Trimming = StringTrimming.EllipsisCharacter, FormatFlags = StringFormatFlags.NoWrap };
            int x = HeadW;
            for (int c = 0; c < widths.Count; c++)
            {
                g.DrawString(((char)('A' + c)).ToString(), headFont, muted, new RectangleF(x, 0, widths[c], RowH), center);
                x += widths[c];
            }
            for (int r = 0; r < rows; r++)
            {
                int y = RowH * (r + 1);
                g.DrawString((r + 1).ToString(CultureInfo.InvariantCulture), headFont, muted, new RectangleF(0, y, HeadW, RowH), center);
                x = HeadW;
                var row = sheet.Rows[r];
                bool isBold = sheet.BoldRows.Contains(r);
                for (int c = 0; c < widths.Count; c++)
                {
                    string v = c < row.Count ? row[c] : "";
                    if (v.Length > 0)
                    {
                        bool number = double.TryParse(v.Replace(".", "").Replace(",", "."), NumberStyles.Float, CultureInfo.InvariantCulture, out _);
                        g.DrawString(v, isBold ? bold : font, ink, new RectangleF(x + 6, y, widths[c] - 12, RowH), number ? right : left);
                    }
                    x += widths[c];
                }
            }
            for (int r = 0; r <= rows + 1; r++) g.DrawLine(grid, 0, r * RowH, gridW, r * RowH);
            x = HeadW;
            g.DrawLine(grid, HeadW, 0, HeadW, H);
            foreach (int w in widths) { x += w; g.DrawLine(grid, x, 0, x, H); }
            return bmp;
        }
    }
}
