using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Drawing.Text;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using System.Windows.Forms;
using DepupOfficeDesktop.Controls;
using DepupOfficeDesktop.Core;

namespace DepupOfficeDesktop.Forms
{
    // Editor PDF: menyimpan PDF hasil suntingan. Bagian lain kelas ini ada di PdfEditorForm*.cs.
    public sealed partial class PdfEditorForm
    {
        // ---------- simpan ----------
        private Bitmap Flatten(int i)
        {
            var src = _pages[i];
            var bmp = new Bitmap(src.Width, src.Height, PixelFormat.Format24bppRgb);
            using var g = Graphics.FromImage(bmp);
            g.Clear(Color.White);
            g.InterpolationMode = InterpolationMode.HighQualityBicubic;
            g.DrawImage(src, 0, 0, src.Width, src.Height);
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.TextRenderingHint = TextRenderingHint.AntiAlias;
            foreach (var o in _objs[i]) o.Draw(g);
            return bmp;
        }

        /// <summary>
        /// Cetak isi editor apa adanya, juga perubahan yang belum disimpan. Tanpa objek edit: PDF-nya sendiri (teks tetap tajam);
        /// dengan objek edit: tiap halaman dirender bersama objeknya, jadi yang tercetak sama dengan yang terlihat.
        /// </summary>
        private void PrintDocument()
        {
            if (_exporting || _pages.Count == 0) return;
            _canvas.EndEdit(true);
            string name = Path.GetFileNameWithoutExtension(_savePath ?? _origin);
            bool edited = _objs.Any(o => o.Count > 0);
            string? pdf = !edited && string.Equals(Path.GetExtension(_src), ".pdf", StringComparison.OrdinalIgnoreCase) ? _src
                : edited && !_dirty && _savePath != null && File.Exists(_savePath) ? _savePath : null;
            if (pdf != null) { PrintHelper.PrintPdf(this, pdf, name); return; }
            var pages = new List<Bitmap>(_pages.Count);
            try
            {
                for (int i = 0; i < _pages.Count; i++) pages.Add(Flatten(i));
                PrintHelper.PrintPages(this, pages, name);
            }
            finally { foreach (var b in pages) b.Dispose(); }
        }

        private static (float W, float H) PageSizePt(Bitmap b)
        {
            float ratio = (float)b.Height / Math.Max(1, b.Width);
            if (Math.Abs(ratio - 1.4142f) < 0.06f) return (595f, 842f);
            if (ratio > 0f && Math.Abs(1f / ratio - 1.4142f) < 0.06f) return (842f, 595f);
            const float max = 842f;
            return b.Width >= b.Height ? (max, max * b.Height / b.Width) : (max * b.Width / b.Height, max);
        }

        private bool AskExportOptions(string message, out bool ocr, out int quality)
        {
            ocr = true; quality = 90;
            bool ok = false;
            bool ocrVal = true; int qVal = 90;
            using var dlg = new Form
            {
                Text = "Opsi simpan PDF",
                ClientSize = new Size(S(470), S(286)),
                StartPosition = FormStartPosition.CenterParent,
                FormBorderStyle = FormBorderStyle.FixedDialog,
                MaximizeBox = false,
                MinimizeBox = false,
                BackColor = Theme.SURFACE
            };
            var chk = new CheckBox
            {
                Text = "Buat teks bisa dicari & disalin (OCR, lebih lama)", Checked = true,
                Location = new Point(S(22), S(20)), AutoSize = true, Font = Theme.FontLabel(10f)
            };
            var lbl = new Label { Text = "Kualitas gambar:", Location = new Point(S(22), S(62)), AutoSize = true, Font = Theme.FontLabel(10f) };
            var cmb = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Location = new Point(S(150), S(58)), Width = S(180) };
            cmb.Items.AddRange(new object[] { "Tinggi (file lebih besar)", "Sedang", "Hemat ukuran" });
            cmb.SelectedIndex = 0;
            var info = new Label
            {
                Text = message,
                Location = new Point(S(22), S(100)), Size = new Size(S(426), S(100)), ForeColor = Theme.MUTED, Font = Theme.FontBody(9.5f)
            };
            var btnSave = Theme.CreateButton("Simpan", true, Theme.ACCENT, S(38), S(160));
            btnSave.Location = new Point(S(288), S(216));
            btnSave.Click += (s, e) =>
            {
                ocrVal = chk.Checked;
                qVal = cmb.SelectedIndex == 0 ? 90 : cmb.SelectedIndex == 1 ? 80 : 65;
                ok = true;
                dlg.DialogResult = DialogResult.OK;
            };
            var btnCancel = Theme.CreateButton("Batal", false, Theme.TEXT, S(38), S(120));
            btnCancel.Location = new Point(S(150), S(216));
            btnCancel.Click += (s, e) => dlg.DialogResult = DialogResult.Cancel;
            dlg.Controls.AddRange(new Control[] { chk, lbl, cmb, info, btnSave, btnCancel });
            dlg.ShowDialog(this);
            ocr = ocrVal; quality = qVal;
            return ok;
        }

        /// <summary>Ctrl+S: simpan ke berkas yang sedang disunting. Sumber gambar atau PDF berpassword: pilih lokasi dulu.</summary>
        private Task<bool> SaveAsync() => _savePath == null ? SaveAsAsync() : SaveToAsync(_savePath);

        /// <summary>Ctrl+Shift+S: simpan ke berkas baru.</summary>
        private async Task<bool> SaveAsAsync()
        {
            if (_exporting || _pages.Count == 0) return false;
            _canvas.EndEdit(true);
            bool isPdf = string.Equals(Path.GetExtension(_src), ".pdf", StringComparison.OrdinalIgnoreCase);
            string folder = _savePath != null ? Path.GetDirectoryName(_savePath) ?? AppStorage.OutDir
                : isPdf ? Path.GetDirectoryName(_origin) ?? AppStorage.OutDir : AppStorage.OutDir;
            if (!Directory.Exists(folder)) folder = AppStorage.OutDir;
            string name = _savePath != null ? Path.GetFileName(_savePath)
                : Path.GetFileNameWithoutExtension(_origin) + (isPdf ? " (edit)" : "") + ".pdf";
            using var sfd = new SaveFileDialog
            {
                Title = "Simpan PDF sebagai", Filter = Ui.FilterPdf, DefaultExt = "pdf", AddExtension = true, OverwritePrompt = true,
                InitialDirectory = folder, FileName = name
            };
            if (sfd.ShowDialog(this) != DialogResult.OK) return false;
            return await SaveToAsync(sfd.FileName);
        }

        /// <summary>
        /// Simpan hasil edit ke <paramref name="outPath"/>. Edit selalu diterapkan ke isi PDF asli saat dibuka, bukan ke berkas
        /// yang sudah pernah disimpan, jadi menyimpan berulang ke berkas yang sama tidak menumpuk objek. PDF: halaman asli
        /// dipertahankan dan perubahan ditulis di atasnya; hanya halaman dengan area ditutup yang menjadi gambar.
        /// true = tersimpan (dipakai juga oleh dialog tutup).
        /// </summary>
        private async Task<bool> SaveToAsync(string outPath)
        {
            if (_exporting || _pages.Count == 0) return false;
            _canvas.EndEdit(true);
            bool inPlace = string.Equals(Path.GetFullPath(outPath), Path.GetFullPath(_origin), StringComparison.OrdinalIgnoreCase);
            var pdf = OpenForLossless();
            if (pdf == null && inPlace)
            {
                // menimpa PDF asli dengan halaman-gambar membuat teksnya tidak bisa dicari lagi: simpan sebagai berkas baru
                if (Msg.Show(this, "PDF ini tidak bisa disimpan tanpa mengubah setiap halaman menjadi gambar. Agar berkas asli tetap utuh, simpan hasilnya sebagai berkas baru.",
                        "Simpan PDF", MessageBoxButtons.OKCancel, MessageBoxIcon.Information) != DialogResult.OK) return false;
                _savePath = null;
                return await SaveAsAsync();
            }
            var flat = pdf == null ? Enumerable.Range(0, _pages.Count).ToList() : CoveredPages();
            bool wantOcr = false;
            int quality = 90;
            if (flat.Count > 0)
            {
                // opsi ditanyakan sekali untuk kumpulan halaman yang sama; Ctrl+S berikutnya memakai pilihan tadi
                string key = string.Join(",", flat) + (pdf == null ? "|img" : "");
                if (key == _lastFlatKey) { wantOcr = _lastOcr; quality = _lastQuality; }
                else
                {
                    string message = pdf == null
                        ? "Setiap halaman disimpan sebagai gambar. Pilih apakah teksnya perlu bisa dicari dan disalin."
                        : $"{PageList(flat)} berisi area yang ditutup. Agar isi di bawahnya benar-benar terhapus (tidak bisa disalin atau dicari), " +
                          "halaman itu disimpan sebagai gambar. Halaman lain tetap asli: teks tajam dan bisa dicari.";
                    if (!AskExportOptions(message, out wantOcr, out quality)) return false;
                    _lastFlatKey = key; _lastOcr = wantOcr; _lastQuality = quality;
                }
            }

            string oldTitle = Text;
            _exporting = true;
            Enabled = false;
            try
            {
                await WriteEditedAsync(pdf, flat.ToHashSet(), outPath, wantOcr, quality);
            }
            catch (Exception ex)
            {
                string why = ex is IOException or UnauthorizedAccessException
                    ? ex.Message + "\n\nTutup berkas ini di aplikasi lain, atau pilih Simpan sebagai untuk menyimpan ke berkas baru."
                    : ex.Message;
                Msg.Show(this, "Gagal menyimpan PDF: " + why, "Simpan PDF", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return false;
            }
            finally
            {
                _exporting = false;
                Enabled = true;
                Text = oldTitle;
            }

            bool newTarget = !string.Equals(_savePath, outPath, StringComparison.OrdinalIgnoreCase);
            _savePath = outPath;
            SavedPath = outPath;
            _dirty = false;
            _savedAt = DateTime.Now;
            _recover?.Saved();
            if (_recoveredNotice != null) _recoveredNotice.Visible = false;
            AppStorage.AddRecent(outPath);
            AppStorage.SetLastJob("Edit PDF", outPath);
            _documentSaved?.Invoke(outPath);
            UpdateStatus();

            var notes = new List<string>();
            if (pdf != null)
            {
                if (flat.Count > 0) notes.Add($"{PageList(flat)} disimpan sebagai gambar karena ada area yang ditutup.");
                if (pdf.Encrypted) notes.Add("PDF asli berpassword; hasil edit tidak memakai password. Kunci lagi lewat Password PDF bila perlu.");
            }
            else if (string.Equals(Path.GetExtension(_src), ".pdf", StringComparison.OrdinalIgnoreCase))
                notes.Add("PDF ini tidak bisa disimpan tanpa render ulang, jadi setiap halaman disimpan sebagai gambar.");
            if (wantOcr && !string.IsNullOrEmpty(PdfEngine.LastOcrError))
                notes.Add("Teks halaman bergambar tidak bisa dicari karena OCR Windows tidak tersedia: " + PdfEngine.LastOcrError);
            string noteKey = string.Join("\n", notes);
            bool newNotes = notes.Count > 0 && noteKey != _lastNoteKey;
            _lastNoteKey = noteKey;

            var fi = new FileInfo(outPath);
            // Berkas baru, atau ada catatan yang belum pernah dilihat: dialog dengan Buka & Tampilkan di folder.
            // Menyimpan ulang ke berkas yang sama (seperti Word/Excel): cukup notifikasi singkat.
            if ((newTarget && !inPlace) || newNotes)
                Msg.Saved(this, "PDF tersimpan", $"{AppStorage.FmtSize(fi.Length)} · {outPath}" + (notes.Count > 0 ? "\n\n" + noteKey : ""), outPath);
            else
                Theme.Toast(this, $"Tersimpan · {Path.GetFileName(outPath)} · {AppStorage.FmtSize(fi.Length)}");
            return true;
        }

        /// <summary>"Halaman 2", "Halaman 2 dan 5", "Halaman 2, 3 dan 5", atau "9 halaman" bila banyak.</summary>
        private static string PageList(IReadOnlyList<int> pages)
        {
            var n = pages.Select(p => (p + 1).ToString(System.Globalization.CultureInfo.InvariantCulture)).ToList();
            if (n.Count > 6) return $"{n.Count} halaman";
            return "Halaman " + (n.Count == 1 ? n[0] : string.Join(", ", n.Take(n.Count - 1)) + " dan " + n[^1]);
        }

        /// <summary>PDF asli untuk disimpan tanpa render ulang; null bila sumbernya gambar atau PDF tidak bisa diurai.</summary>
        internal PdfFile? OpenForLossless()
        {
            if (!string.Equals(Path.GetExtension(_src), ".pdf", StringComparison.OrdinalIgnoreCase) || _pristine == null) return null;
            try
            {
                // salinan isi asli: simpan berikutnya harus mulai lagi dari PDF yang sama persis seperti saat dibuka
                var f = PdfFile.Open((byte[])_pristine.Clone(), PdfRenderer.GetCachedPassword(_src) ?? "");
                return f.Pages().Count == _pages.Count ? f : null;
            }
            catch (Exception ex) when (ex is not OutOfMemoryException)
            {
                return null;   // PDF rusak/format yang tidak dikenal pengurai: simpan sebagai gambar seperti dulu
            }
        }

        /// <summary>Halaman dengan kotak Tutup/Hapus (juga dari Edit Teks Asli): diratakan agar isi di bawahnya hilang dari berkas.</summary>
        internal List<int> CoveredPages() =>
            Enumerable.Range(0, _objs.Length).Where(i => _objs[i].Any(o => o is RectObj { Kind: 1 })).ToList();

        /// <summary>
        /// Tulis PDF hasil edit ke <paramref name="outPath"/>. <paramref name="pdf"/> null = semua halaman jadi gambar.
        /// Halaman di <paramref name="flat"/> diratakan; halaman lain yang berobjek menjadi lapisan di atas isi aslinya.
        /// </summary>
        internal async Task WriteEditedAsync(PdfFile? pdf, ISet<int> flat, string outPath, bool ocr, int quality)
        {
            int n = _pages.Count;
            if (pdf == null)
            {
                string temp = outPath + "." + Guid.NewGuid().ToString("N") + ".tmp";
                try
                {
                    using (var w = new PdfWriter(temp, n))
                    {
                        for (int i = 0; i < n; i++)
                        {
                            Text = $"Menyimpan halaman {i + 1} dari {n}…";
                            var bmp = Flatten(i);
                            var (pw, ph) = PageSizePt(bmp);
                            await Task.Run(() =>
                            {
                                using (bmp)
                                {
                                    byte[] jp = PdfEngine.EncodeJpeg(bmp, quality);
                                    OcrPage? o = ocr ? PdfEngine.RunOcr(bmp) : null;
                                    w.AddPage(jp, bmp.Width, bmp.Height, pw, ph, 0f, 0f, pw, ph, o);
                                }
                            });
                        }
                        w.Finish();
                    }
                    File.Move(temp, outPath, overwrite: true);
                }
                finally
                {
                    try { if (File.Exists(temp)) File.Delete(temp); }
                    catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { }
                }
                return;
            }

            var edits = new PdfEditSave.PageEdit?[n];
            try
            {
                for (int i = 0; i < n; i++)
                {
                    if (_objs[i].Count == 0) continue;   // halaman tanpa perubahan: disalin apa adanya
                    Text = $"Menyiapkan halaman {i + 1} dari {n}…";
                    if (flat.Contains(i))
                    {
                        var bmp = Flatten(i);
                        edits[i] = await Task.Run(() =>
                        {
                            using (bmp)
                                return new PdfEditSave.Flat(PdfEngine.EncodeJpeg(bmp, quality), bmp.Width, bmp.Height, ocr ? PdfEngine.RunOcr(bmp) : null);
                        });
                    }
                    else edits[i] = BuildLayer(i);
                }
                Text = "Menyimpan PDF…";
                await Task.Run(() => PdfEditSave.Save(pdf, outPath, edits));
            }
            finally
            {
                foreach (var e in edits) e?.Dispose();
            }
        }

        /// <summary>Objek edit halaman <paramref name="i"/> sebagai lapisan di atas isi asli PDF (koordinat piksel bitmap halaman).</summary>
        internal PdfEditSave.Layer BuildLayer(int i)
        {
            var pg = _pages[i];
            var layer = new PdfEditSave.Layer(pg.Width, pg.Height);
            try
            {
                foreach (var o in _objs[i])
                {
                    switch (o)
                    {
                        case RectObj { Kind: 2 } box: layer.Stroke(box.Bounds, box.Line, box.LineW); break;
                        // sorot (warna beralfa); kotak Tutup tidak sampai sini karena halamannya diratakan
                        case RectObj fill: layer.Fill(fill.Bounds, fill.Fill); break;
                        case StrokeObj stroke: layer.Polyline(stroke.Points(), stroke.Ink, stroke.Width); break;
                        case ImageObj image: layer.Image(image.Img, image.Bounds); break;
                        case TextObj text: AddText(layer, text); break;
                        default: RenderArea(layer, RectangleF.Inflate(o.Bounds, 8f, 8f), o.Draw); break;
                    }
                }
                return layer;
            }
            catch
            {
                layer.Dispose();
                throw;
            }
        }

        /// <summary>
        /// Teks baru digambar persis seperti di editor (huruf, ukuran, gaya, perataan) sebagai gambar transparan beresolusi
        /// 2× halaman, ditambah teks tak terlihat per baris agar tetap bisa dicari dan disalin.
        /// </summary>
        private static void AddText(PdfEditSave.Layer layer, TextObj t)
        {
            if (string.IsNullOrWhiteSpace(t.Text)) return;
            using var font = t.MakeFont();
            using var probe = new Bitmap(1, 1);
            using var g = Graphics.FromImage(probe);
            g.TextRenderingHint = TextRenderingHint.AntiAlias;
            float width = Math.Max(1f, t.Bounds.Width);
            using var sf = new StringFormat(StringFormatFlags.NoClip) { Alignment = t.Align };
            var need = g.MeasureString(t.Text, font, new SizeF(width, 100_000f), sf);
            // NoClip: teks yang lebih tinggi dari kotaknya tetap tergambar di bawahnya; huruf miring bisa melewati tepi
            float pad = Math.Max(4f, t.SizePx * 0.5f);
            var area = new RectangleF(t.Bounds.Left - pad, t.Bounds.Top - pad, t.Bounds.Width + 2 * pad, Math.Max(t.Bounds.Height, need.Height) + 2 * pad);
            RenderArea(layer, area, t.Draw);

            float lineH = font.GetHeight(g);
            var lines = WrapLines(g, t.Text, font, width);
            for (int li = 0; li < lines.Count; li++)
            {
                var (line, w) = lines[li];
                float x = t.Align switch
                {
                    StringAlignment.Center => t.Bounds.Left + (width - w) / 2f,
                    StringAlignment.Far => t.Bounds.Right - w,
                    _ => t.Bounds.Left
                };
                layer.HiddenText(line, new RectangleF(x, t.Bounds.Top + li * lineH, Math.Max(1f, w), lineH));
            }
        }

        /// <summary>Gambar <paramref name="draw"/> (koordinat halaman) ke bitmap transparan 2× seluas <paramref name="area"/>, lalu ke lapisan.</summary>
        private static void RenderArea(PdfEditSave.Layer layer, RectangleF area, Action<Graphics> draw)
        {
            if (area.Width <= 0 || area.Height <= 0) return;
            float k = 2f;
            double pixels = (double)area.Width * area.Height;
            if (pixels * k * k > 40_000_000) k = (float)Math.Max(0.5, Math.Sqrt(40_000_000 / pixels));   // maks. ±40 MP per objek
            int w = Math.Max(1, (int)Math.Ceiling(area.Width * k)), h = Math.Max(1, (int)Math.Ceiling(area.Height * k));
            using var bmp = new Bitmap(w, h, PixelFormat.Format32bppArgb);
            using (var g = Graphics.FromImage(bmp))
            {
                g.Clear(Color.Transparent);
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.TextRenderingHint = TextRenderingHint.AntiAlias;
                g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                g.ScaleTransform(k, k);
                g.TranslateTransform(-area.X, -area.Y);
                draw(g);
            }
            layer.Image(bmp, new RectangleF(area.X, area.Y, w / k, h / k));
        }

        /// <summary>Baris teks kira-kira seperti pemenggalan kata GDI+ di kotak selebar <paramref name="maxW"/> (untuk lapisan teks).</summary>
        private static List<(string Text, float Width)> WrapLines(Graphics g, string text, Font font, float maxW)
        {
            var lines = new List<(string, float)>();
            float W(string s) => s.Length == 0 ? 0f : g.MeasureString(s, font).Width;
            foreach (var hard in text.Replace("\r\n", "\n").Replace('\r', '\n').Split('\n'))
            {
                string cur = "";
                foreach (var word in hard.Split(' '))
                {
                    string next = cur.Length == 0 ? word : cur + " " + word;
                    if (cur.Length > 0 && W(next) > maxW)
                    {
                        lines.Add((cur, Math.Min(maxW, W(cur))));
                        cur = word;
                    }
                    else cur = next;
                }
                lines.Add((cur, Math.Min(maxW, W(cur))));
            }
            return lines;
        }
    }
}
