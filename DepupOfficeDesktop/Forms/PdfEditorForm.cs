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
    // =====================================================================
    //  FORM EDITOR PDF
    // =====================================================================

    /// <summary>
    /// Editor PDF bergaya Word: klik teks asli untuk mengubahnya (OCR offline), tambah kotak teks, gambar,
    /// tanda tangan, sorot, tutup bagian, kotak garis; geser/ubah ukuran objek; undo/redo; simpan sebagai PDF baru.
    /// Penyimpanan (<see cref="PdfEditSave"/>): isi halaman asli tetap utuh dan perubahan ditulis di atasnya, seperti watermark,
    /// sehingga teks tetap tajam &amp; bisa dicari dan ukuran berkas hampir tidak bertambah. Hanya halaman dengan area ditutup
    /// (Tutup/Hapus, Edit Teks Asli) yang menjadi gambar agar isi di bawahnya benar-benar terhapus; opsi OCR menambahkan
    /// lapisan teks tak terlihat di halaman itu. Sumber gambar atau PDF yang tidak bisa diurai: semua halaman menjadi gambar.
    /// </summary>
    public sealed partial class PdfEditorForm : Form, IEditorWindow
    {
        public string? SavedPath { get; private set; }
        public bool Ready => _pages.Count > 0;

        private readonly string _src;
        /// <summary>
        /// Berkas yang dibuka pengguna. Sama dengan <see cref="_src"/>, kecuali saat dipulihkan: sumbernya salinan sementara,
        /// tetapi nama, folder saran Simpan sebagai, dan "menimpa berkas asli" tetap mengacu ke berkas ini.
        /// </summary>
        private readonly string _origin;
        private AutoRecover? _recover;
        private Recovery.Entry? _recovered;
        private NoticeBar? _recoveredNotice;
        /// <summary>Simpan lalu tutup sedang berjalan (dipilih di dialog "Simpan perubahan?").</summary>
        private bool _closeAfterSave;

        // ================================================================ jendela editor (EditorWindows)
        private Action<string>? _documentSaved;
        string? IEditorWindow.DocumentPath => _savePath ?? _origin;
        event Action<string>? IEditorWindow.DocumentSaved { add => _documentSaved += value; remove => _documentSaved -= value; }
        void IEditorWindow.FlushRecovery() => _recover?.Flush();
        bool IEditorWindow.ClosingInProgress => _closeAfterSave;
        private readonly List<Bitmap> _pages = new();
        private readonly List<Bitmap> _ownedBitmaps = new();
        private List<EditObj>[] _objs = Array.Empty<List<EditObj>>();
        private OcrPage?[] _ocr = Array.Empty<OcrPage?>();
        private int _cur = -1;

        private readonly Stack<(int Page, List<EditObj> State)> _undo = new();
        private readonly Stack<(int Page, List<EditObj> State)> _redo = new();
        private bool _dirty, _exporting, _syncing;

        private EditCanvas _canvas = null!;
        private Panel _host = null!;
        private PageThumbList _thumbs = null!;
        private readonly List<Bitmap> _thumbBitmaps = new();
        private Label _status = null!;
        private Label _pageLabel = null!, _zoomLabel = null!, _docName = null!, _docState = null!;
        private ToolbarStrip _bar = null!;
        private Panel _toolRow = null!;
        private FlowLayoutPanel _toolFlow = null!, _textGroup = null!;
        private bool _textGroupWanted;
        private IconButton _btnUndo = null!, _btnRedo = null!, _pagePrev = null!, _pageNext = null!;
        private Button _btnSave = null!;
        private OfficeButton _btnDelete = null!;
        private readonly Dictionary<EditTool, OfficeButton> _toolButtons = new();
        private readonly List<OfficeButton> _allToolButtons = new();
        private readonly ToolTip _tips = new() { ShowAlways = true };

        private ComboBox _cmbFont = null!;
        private NumericUpDown _numSize = null!;
        private OfficeButton _chkB = null!, _chkI = null!, _chkU = null!, _btnColor = null!, _btnInk = null!;
        private readonly OfficeButton?[] _alignButtons = new OfficeButton?[3];
        private int _align;
        private Color _ink = Color.Black;

        /// <summary>Isi PDF asli saat dibuka. Setiap simpan menerapkan edit ke salinan ini, jadi simpan berulang tidak menumpuk.</summary>
        private byte[]? _pristine;
        /// <summary>Tujuan Ctrl+S (null = pilih lokasi dulu: sumber gambar, PDF berpassword, atau PDF yang tidak bisa diurai).</summary>
        private string? _savePath;
        private DateTime? _savedAt;
        private string? _lastFlatKey, _lastNoteKey;
        private bool _lastOcr;
        private int _lastQuality = 90;

        private static int S(int px) => Theme.S(px);

        public PdfEditorForm(string path, IWin32Window? owner = null, bool annotate = false) : this(path, owner, annotate, null, null) { }

        private PdfEditorForm(string path, IWin32Window? owner, bool annotate, Recovery.Entry? recovered, PdfEditRecovery.State? restore)
        {
            _src = path;
            _origin = recovered?.OriginalPath is { Length: > 0 } original ? original : path;
            Text = $"{Path.GetFileName(_origin)} — Editor PDF — {Theme.AppName}";
            Size = new Size(S(1240), S(860));
            MinimumSize = new Size(S(900), S(600));
            StartPosition = FormStartPosition.CenterParent;
            BackColor = Theme.BG;
            KeyPreview = true;

            LoadSource(owner);
            if (_pages.Count == 0) return;
            // Ctrl+S langsung menimpa PDF yang dibuka, kecuali PDF berpassword (hasil edit tanpa password) atau sumber gambar.
            bool encrypted = false;
            try { encrypted = _pristine != null && PdfRenderer.IsEncrypted(_src); } catch (Exception ex) when (ex is not OutOfMemoryException) { }
            _savePath = _pristine != null && !encrypted && OpenForLossless() != null ? _src : null;

            _objs = new List<EditObj>[_pages.Count];
            for (int i = 0; i < _objs.Length; i++) _objs[i] = new List<EditObj>();
            _ocr = new OcrPage?[_pages.Count];
            if (recovered != null && restore != null) ApplyRestore(recovered, restore);

            BuildUi();
            // salinan otomatis butuh salinan sumber; PDF di atas 400 MB tidak dibaca ke memori, jadi tidak ikut dipulihkan
            if (_pristine != null || !string.Equals(Path.GetExtension(_src), ".pdf", StringComparison.OrdinalIgnoreCase))
                _recover = new AutoRecover(this, "pdf", () => _dirty, WriteRecovery, DescribeRecovery, recovered);
            Shown += (s, e) => { FitWidth(atMostTrueSize: true); GoTo(0); if (annotate) SetTool(EditTool.Pen); };
        }

        // ---------- salinan otomatis & pemulihan ----------
        /// <summary>
        /// Buka salinan otomatis Editor PDF (<see cref="Recovery"/>): sumber didekripsi ke folder kerja sementara, objek edit
        /// dikembalikan apa adanya sehingga masih bisa disunting. null = salinan rusak atau sumbernya tidak bisa dibuka.
        /// </summary>
        internal static PdfEditorForm? Restore(Recovery.Entry entry, IWin32Window? owner)
        {
            var state = Recovery.ReadPayload(entry) is { } payload ? PdfEditRecovery.Read(payload) : null;
            if (state == null) return null;
            var source = Recovery.ReadAttachment(entry.Id, PdfEditRecovery.SourceAttachment);
            if (source == null) { foreach (var b in state.Bitmaps) b.Dispose(); return null; }
            string path;
            try
            {
                path = Path.Combine(Recovery.WorkDir(entry.Id), Recovery.FileNameFor(entry.DisplayName, state.SourceExt.TrimStart('.')));
                File.WriteAllBytes(path, source);
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
            {
                foreach (var b in state.Bitmaps) b.Dispose();
                return null;
            }
            var editor = new PdfEditorForm(path, owner, false, entry, state);
            if (editor.Ready) return editor;
            foreach (var b in state.Bitmaps) b.Dispose();
            editor.Dispose();
            return null;
        }

        private void ApplyRestore(Recovery.Entry entry, PdfEditRecovery.State state)
        {
            _recovered = entry;
            // tujuan Simpan seperti sebelum aplikasi tertutup; foldernya sudah tidak ada: pilih lokasi saat menyimpan
            _savePath = state.SavePath is { } target && Directory.Exists(Path.GetDirectoryName(target)) ? target : null;
            for (int i = 0; i < Math.Min(_pages.Count, state.Objects.Count); i++)
            {
                var was = i < state.Pages.Count ? state.Pages[i] : _pages[i].Size;
                float sx = _pages[i].Width / (float)Math.Max(1, was.Width), sy = _pages[i].Height / (float)Math.Max(1, was.Height);
                bool same = Math.Abs(sx - 1f) < 0.001f && Math.Abs(sy - 1f) < 0.001f;
                foreach (var o in state.Objects[i]) _objs[i].Add(same ? o : PdfEditRecovery.Scale(o, sx, sy));
            }
            _ownedBitmaps.AddRange(state.Bitmaps);
            _dirty = true;
        }

        /// <summary>Tulis salinan otomatis: sumber sekali sebagai lampiran, lalu objek edit semua halaman.</summary>
        private void WriteRecovery(string path)
        {
            string id = _recover?.Id ?? throw new InvalidOperationException("Salinan otomatis belum siap.");
            if (!Recovery.HasAttachment(id, PdfEditRecovery.SourceAttachment))
                Recovery.WriteAttachment(id, PdfEditRecovery.SourceAttachment, _pristine ?? File.ReadAllBytes(_src));
            PdfEditRecovery.Write(path, new PdfEditRecovery.State
            {
                SavePath = _savePath,
                SourceExt = Path.GetExtension(_src),
                Pages = _pages.Select(p => p.Size).ToList(),
                Objects = _objs.ToList()
            });
        }

        private void DescribeRecovery(Recovery.Entry e)
        {
            e.OriginalPath = _origin;
            e.DisplayName = Path.GetFileName(_origin);
        }

        // ---------- muat berkas ----------
        private void LoadSource(IWin32Window? owner)
        {
            try
            {
                string ext = Path.GetExtension(_src).ToLowerInvariant();
                if (ext == ".pdf")
                {
                    if (!PdfEngine.EnsureUnlocked(owner, _src)) return;
                    var (read, count) = Ui.Busy(owner, "Memeriksa halaman PDF…", _ => PdfRenderer.PageCount(_src));
                    if (!read) return;
                    if (count > 80 &&
                        Msg.Show(owner, $"PDF ini memiliki {count} halaman. Lanjutkan membuka seluruh halaman di editor?",
                            "Editor PDF", MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes)
                        return;
                    int maxDim = count > 40 ? 1600 : 2000;
                    var (loaded, result) = Ui.Busy(owner, "Menyiapkan halaman editor PDF…", _ =>
                        (Pages: PdfEngine.RenderAllPages(_src, PdfEngine.BudgetDim(_src, maxDim, 480, 512L << 20)), Sizes: PdfRenderer.PageSizes(_src)));
                    if (!loaded) return;
                    _pages.AddRange(result.Pages);
                    // ukuran asli halaman (pt) untuk zoom 100% dan ukuran huruf; jalur cadangan tanpa ukuran: perkiraan dari bitmap
                    if (result.Sizes is { } dip && dip.Length == _pages.Count) _pagePt.AddRange(dip.Select(s => new SizeF(s.Width * 0.75f, s.Height * 0.75f)));
                    try { if (new FileInfo(_src).Length <= 400L << 20) _pristine = File.ReadAllBytes(_src); }
                    catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { _pristine = null; }
                }
                else
                {
                    _pages.Add(PdfEngine.Decode(_src, 2000));
                }
                if (_pagePt.Count != _pages.Count)
                {
                    _pagePt.Clear();
                    foreach (var pg in _pages) { var (w, h) = PageSizePt(pg); _pagePt.Add(new SizeF(w, h)); }
                }
                if (_pages.Count == 0)
                    Msg.Show(owner, "Tidak ada halaman yang bisa dimuat dari berkas ini.", "Editor PDF", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
            catch (Exception ex)
            {
                Msg.Show(owner, "Gagal membuka berkas: " + ex.Message, "Editor PDF", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        // ---------- navigasi & zoom ----------
        private void GoTo(int idx)
        {
            if (idx < 0 || idx >= _pages.Count) return;
            _canvas.EndEdit(true);
            _cur = idx;
            _canvas.Page = _pages[idx];
            _canvas.Objects = _objs[idx];
            _canvas.Selected = null;
            ApplyZoom();
            _pageLabel.Text = $"{idx + 1} / {_pages.Count}";
            _pagePrev.Enabled = idx > 0;
            _pageNext.Enabled = idx < _pages.Count - 1;
            _thumbs.Selected = idx;
            SyncFromSelection();
            UpdateStatus();
        }

        // ---- zoom: 1 = ukuran asli halaman di layar (sama dengan 100% di editor Word dan Pembaca), bukan ukuran bitmap render
        private float _zoom = 1f;
        private const float MinZoom = 0.25f, MaxZoom = 4f;
        /// <summary>Ukuran asli tiap halaman dalam poin: ukuran halaman PDF, atau ukuran gambar saat disimpan sebagai PDF.</summary>
        private readonly List<SizeF> _pagePt = new();

        /// <summary>Piksel layar per piksel bitmap halaman <paramref name="i"/> pada zoom 100%.</summary>
        private float TrueScale(int i)
        {
            if (i < 0 || i >= _pages.Count) return 1f;
            float widthPt = i < _pagePt.Count ? _pagePt[i].Width : PageSizePt(_pages[i]).W;
            return widthPt / 72f * DeviceDpi / Math.Max(1, _pages[i].Width);
        }

        /// <summary>Pas lebar area kerja. <paramref name="atMostTrueSize"/>: tidak melebihi 100% (saat dokumen dibuka).</summary>
        private void FitWidth(bool atMostTrueSize)
        {
            if (_pages.Count == 0) return;
            int idx = Math.Max(0, _cur);
            var pg = _pages[idx];
            // halaman lebih tinggi dari layar: sisakan tempat bilah gulir tegak agar tidak muncul bilah gulir mendatar
            int avail = _host.ClientSize.Width - S(40);
            if (!_host.VerticalScroll.Visible) avail -= SystemInformation.VerticalScrollBarWidth;
            float z = avail / (pg.Width * TrueScale(idx));
            _zoom = Math.Clamp(atMostTrueSize ? Math.Min(1f, z) : z, MinZoom, MaxZoom);
            if (_cur >= 0) ApplyZoom();
        }

        private void ZoomBy(float f)
        {
            _zoom = Math.Clamp(_zoom * f, MinZoom, MaxZoom);
            ApplyZoom();
        }

        private void ZoomTrueSize()
        {
            _zoom = 1f;
            ApplyZoom();
        }

        private void ApplyZoom()
        {
            if (_canvas.Page == null) return;
            _canvas.EndEdit(true);
            _canvas.Zoom = _zoom * TrueScale(_cur);
            _canvas.Size = new Size((int)(_canvas.Page.Width * _canvas.Zoom), (int)(_canvas.Page.Height * _canvas.Zoom));
            _host.AutoScrollMinSize = new Size(_canvas.Width + S(24), _canvas.Height + S(24));
            CenterCanvas();
            _canvas.Invalidate();
            UpdateStatus();
        }

        private void CenterCanvas()
        {
            if (_canvas == null || _host == null) return;
            int x = Math.Max(S(12), (_host.ClientSize.Width - _canvas.Width) / 2);
            _canvas.Location = new Point(x + _host.AutoScrollPosition.X, S(12) + _host.AutoScrollPosition.Y);
        }

        private void OnHostWheel(object? sender, MouseEventArgs e)
        {
            if ((ModifierKeys & Keys.Control) == Keys.Control)
            {
                ZoomBy(e.Delta > 0 ? 1.1f : 1f / 1.1f);
                if (e is HandledMouseEventArgs h) h.Handled = true;
            }
        }

        private void UpdateStatus()
        {
            _zoomLabel.Text = $"{(int)Math.Round(_zoom * 100)}%";
            _status.Text = SaveHint();
            UpdateDocState();
        }

        private string SaveHint() => _canvas.Tool switch
        {
            EditTool.EditText => "Klik baris teks asli di halaman untuk mengubahnya. Esc untuk selesai.",
            EditTool.Text => "Klik di halaman lalu ketik. Klik dua kali teks untuk menyuntingnya lagi.",
            EditTool.Highlight => "Seret di atas teks untuk menyorot.",
            EditTool.Pen => "Tahan dan seret untuk mencoret. Ganti warnanya dengan tombol warna di sebelah Kotak.",
            EditTool.Whiteout => "Seret kotak di atas bagian rahasia. Isi di bawahnya dihapus permanen saat disimpan.",
            EditTool.Box => "Seret untuk menggambar kotak. Ganti warnanya dengan tombol warna di sebelah Kotak.",
            _ => !_dirty ? "Pilih alat di atas. Klik objek untuk memilih, seret untuk memindahkan, Delete untuk menghapus."
                : _savePath != null ? $"Ctrl+S menyimpan ke {Path.GetFileName(_savePath)} · Ctrl+Shift+S menyimpan sebagai berkas baru."
                : "Ctrl+S untuk memilih lokasi dan menyimpan PDF hasil edit."
        };

        // ---------- alat ----------
        private void SetTool(EditTool t)
        {
            _canvas.EndEdit(true);
            _canvas.Tool = t;
            _canvas.PenColor = _ink;
            if (t == EditTool.Pen)
            {
                _canvas.SelectObject(null);
                _canvas.PenWidth = Math.Max(2f, _pages[Math.Max(0, _cur)].Width / 350f);
            }
            foreach (var kv in _toolButtons) kv.Value.Checked = kv.Key == t;
            UpdateContextGroup();
            if (_status != null) UpdateStatus();
            _canvas.Cursor = t == EditTool.Select ? Cursors.Default : (t == EditTool.Text || t == EditTool.EditText ? Cursors.IBeam : Cursors.Cross);
        }

        /// <summary>Piksel bitmap per poin halaman ini (ukuran huruf teks baru dalam pt, seperti hasil simpan).</summary>
        private float PxPerPt()
        {
            int i = Math.Max(0, _cur);
            var pg = _pages[i];
            float widthPt = i < _pagePt.Count ? _pagePt[i].Width : PageSizePt(pg).W;
            return pg.Width / Math.Max(1f, widthPt);
        }

        private TextObj NewTextFromControls(RectangleF bounds, string text)
        {
            return new TextObj
            {
                Bounds = bounds,
                Text = text,
                FontName = _cmbFont.SelectedItem as string ?? "Segoe UI",
                SizePx = (float)_numSize.Value * PxPerPt(),
                Bold = _chkB.Checked,
                Italic = _chkI.Checked,
                Underline = _chkU.Checked,
                Ink = _ink,
                Align = AlignValue
            };
        }

        private void ApplyTextProps()
        {
            if (_syncing || _cur < 0) return;
            if (_canvas.Selected is TextObj t)
            {
                PushUndo();
                t.FontName = _cmbFont.SelectedItem as string ?? t.FontName;
                t.SizePx = (float)_numSize.Value * PxPerPt();
                t.Bold = _chkB.Checked;
                t.Italic = _chkI.Checked;
                t.Underline = _chkU.Checked;
                t.Ink = _ink;
                t.Align = AlignValue;
                _canvas.AutoHeight(t);
                OnObjectsChanged();
                _canvas.Invalidate();
            }
        }

        private void SyncFromSelection()
        {
            _btnDelete.Enabled = _canvas.Selected != null;
            UpdateContextGroup();
            if (_canvas.Selected is not TextObj t) return;
            _syncing = true;
            try
            {
                int fi = _cmbFont.Items.IndexOf(t.FontName);
                if (fi >= 0) _cmbFont.SelectedIndex = fi;
                decimal pt = (decimal)Math.Round(t.SizePx / PxPerPt());
                _numSize.Value = Math.Clamp(pt, _numSize.Minimum, _numSize.Maximum);
                _chkB.Checked = t.Bold;
                _chkI.Checked = t.Italic;
                _chkU.Checked = t.Underline;
                _ink = t.Ink;
                _btnColor.Swatch = _btnInk.Swatch = _ink;
                SetAlignUi(t.Align == StringAlignment.Center ? 1 : t.Align == StringAlignment.Far ? 2 : 0);
            }
            finally { _syncing = false; }
        }

        // ---------- aksi di kanvas ----------
        private async void OnCanvasPointClicked(PointF pt)
        {
            if (_cur < 0) return;
            var pg = _pages[_cur];

            if (_canvas.Tool == EditTool.Text)
            {
                float w = Math.Min(pg.Width * 0.4f, Math.Max(80f, pg.Width - pt.X - 10f));
                var t = NewTextFromControls(new RectangleF(pt.X, pt.Y, w, 10f), "Ketik di sini");
                _canvas.AutoHeight(t);
                PushUndo();
                _objs[_cur].Add(t);
                SetTool(EditTool.Select);
                _canvas.SelectObject(t);
                OnObjectsChanged();
                _canvas.BeginEdit(t);
                return;
            }

            // --- Edit Teks Asli (OCR offline) ---
            int idx = _cur;
            if (_ocr[idx] == null)
            {
                Theme.Toast(this, "Membaca teks halaman ini (OCR offline)…");
                Cursor = Cursors.WaitCursor;
                var copy = new Bitmap(pg);
                try
                {
                    _ocr[idx] = await Task.Run(() => { using (copy) return PdfEngine.RunOcr(copy); });
                }
                catch (Exception ex)
                {
                    Msg.Show(this, "OCR gagal: " + ex.Message, "OCR tidak tersedia", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }
                finally { Cursor = Cursors.Default; }
                if (!string.IsNullOrEmpty(PdfEngine.LastOcrError))
                {
                    Msg.Show(this, PdfEngine.LastOcrError, "OCR tidak tersedia", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }
                if (idx != _cur) return;
            }

            var ocr = _ocr[idx];
            if (ocr == null || ocr.Lines.Count == 0)
            {
                Theme.Toast(this, "Tidak ada teks terbaca di halaman ini. Pakai “Teks Baru” + “Tutup/Hapus”.");
                return;
            }

            float sx = ocr.Width > 0 ? pg.Width / (float)ocr.Width : 1f;
            float sy = ocr.Height > 0 ? pg.Height / (float)ocr.Height : 1f;
            OcrLine? found = null;
            RectangleF box = RectangleF.Empty;
            foreach (var ln in ocr.Lines)
            {
                var r = new RectangleF(ln.Box.X * sx, ln.Box.Y * sy, ln.Box.Width * sx, ln.Box.Height * sy);
                var hit = r;
                hit.Inflate(6f, 6f);
                if (hit.Contains(pt)) { found = ln; box = r; break; }
            }
            if (found == null)
            {
                Theme.Toast(this, "Tidak ada baris teks di titik itu. Klik tepat pada teks.");
                return;
            }

            var bg = SampleBackground(pg, box);
            var ink = SampleInk(pg, box, bg);

            PushUndo();
            var cover = new RectObj { Kind = 1, Fill = bg, Bounds = RectangleF.Inflate(box, 3f, 2f) };
            var text = NewTextFromControls(new RectangleF(box.X, box.Y, Math.Max(box.Width * 1.15f, 60f), box.Height), found.Text);
            text.SizePx = Math.Max(8f, box.Height / 1.25f);
            text.Ink = ink;
            text.Align = StringAlignment.Near;
            _objs[_cur].Add(cover);
            _objs[_cur].Add(text);
            _canvas.AutoHeight(text);
            SetTool(EditTool.Select);
            _canvas.SelectObject(text);
            OnObjectsChanged();
            _canvas.BeginEdit(text);
        }

        private void OnRectDrawn(RectangleF r)
        {
            if (_cur < 0) return;
            PushUndo();
            var ro = new RectObj { Bounds = r };
            switch (_canvas.Tool)
            {
                case EditTool.Highlight:
                    ro.Kind = 0;
                    ro.Fill = Color.FromArgb(105, 255, 230, 0);
                    break;
                case EditTool.Whiteout:
                    ro.Kind = 1;
                    ro.Fill = SampleBackground(_pages[_cur], r);
                    break;
                default:
                    ro.Kind = 2;
                    ro.Line = _ink;
                    ro.LineW = Math.Max(2f, _pages[_cur].Width / 450f);
                    break;
            }
            _objs[_cur].Add(ro);
            _canvas.SelectObject(ro);
            OnObjectsChanged();
        }

        private void OnStrokeDrawn(PointF[] points)
        {
            if (_cur < 0 || points.Length == 0) return;
            float left = points.Min(point => point.X), top = points.Min(point => point.Y);
            float width = Math.Max(1, points.Max(point => point.X) - left);
            float height = Math.Max(1, points.Max(point => point.Y) - top);
            for (int index = 0; index < points.Length; index++)
                points[index] = new PointF((points[index].X - left) / width, (points[index].Y - top) / height);
            PushUndo();
            _objs[_cur].Add(new StrokeObj(points, _canvas.PenColor, _canvas.PenWidth)
            {
                Bounds = new RectangleF(left, top, width, height)
            });
            OnObjectsChanged();
        }

        private static Color SampleBackground(Bitmap bmp, RectangleF r)
        {
            int x0 = Math.Max(0, (int)r.Left - 3), x1 = Math.Min(bmp.Width - 1, (int)r.Right + 3);
            int y0 = Math.Max(0, (int)r.Top - 3), y1 = Math.Min(bmp.Height - 1, (int)r.Bottom + 3);
            long sr = 0, sg = 0, sb = 0; int n = 0;
            void Take(int x, int y)
            {
                var c = bmp.GetPixel(x, y);
                sr += c.R; sg += c.G; sb += c.B; n++;
            }
            for (int x = x0; x <= x1; x += 2) { Take(x, y0); Take(x, y1); }
            for (int y = y0; y <= y1; y += 2) { Take(x0, y); Take(x1, y); }
            if (n == 0) return Color.White;
            return Color.FromArgb((int)(sr / n), (int)(sg / n), (int)(sb / n));
        }

        private static Color SampleInk(Bitmap bmp, RectangleF r, Color bg)
        {
            int x0 = Math.Max(0, (int)r.Left), x1 = Math.Min(bmp.Width - 1, (int)r.Right);
            int y0 = Math.Max(0, (int)r.Top), y1 = Math.Min(bmp.Height - 1, (int)r.Bottom);
            double bgL = 0.299 * bg.R + 0.587 * bg.G + 0.114 * bg.B;
            double minL = 999; Color best = Color.Black;
            for (int y = y0; y <= y1; y += 2)
                for (int x = x0; x <= x1; x += 2)
                {
                    var c = bmp.GetPixel(x, y);
                    double l = 0.299 * c.R + 0.587 * c.G + 0.114 * c.B;
                    if (l < minL) { minL = l; best = c; }
                }
            return Math.Abs(bgL - minL) > 70 ? best : Color.Black;
        }

        // ---------- sisip gambar & tanda tangan ----------
        private void AddImageObject(Bitmap bmp, float widthFraction)
        {
            if (_cur < 0) { bmp.Dispose(); return; }
            _ownedBitmaps.Add(bmp);
            var pg = _pages[_cur];
            float w = Math.Min(pg.Width * widthFraction, bmp.Width);
            float h = w * bmp.Height / Math.Max(1, bmp.Width);
            if (h > pg.Height * 0.6f) { h = pg.Height * 0.6f; w = h * bmp.Width / Math.Max(1, bmp.Height); }
            PushUndo();
            var o = new ImageObj(bmp) { Bounds = new RectangleF((pg.Width - w) / 2f, (pg.Height - h) / 2f, w, h) };
            _objs[_cur].Add(o);
            SetTool(EditTool.Select);
            _canvas.SelectObject(o);
            OnObjectsChanged();
        }

        private void InsertImage()
        {
            using var ofd = new OpenFileDialog { Title = "Pilih gambar untuk disisipkan", Filter = "Gambar (*.jpg;*.jpeg;*.png;*.bmp)|*.jpg;*.jpeg;*.png;*.bmp" };
            if (ofd.ShowDialog(this) != DialogResult.OK) return;
            try
            {
                using var fs = new FileStream(ofd.FileName, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
                using var tmp = new Bitmap(fs);
                AddImageObject(new Bitmap(tmp), 0.4f);
            }
            catch (Exception ex)
            {
                Msg.Show(this, "Gambar tidak bisa dibuka: " + ex.Message, "Sisipkan gambar", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        private void InsertSignature()
        {
            Bitmap? sig = null;
            using var dlg = new Form
            {
                Text = "Tanda tangan",
                ClientSize = new Size(S(460), S(300)),
                StartPosition = FormStartPosition.CenterParent,
                FormBorderStyle = FormBorderStyle.FixedDialog,
                MaximizeBox = false,
                MinimizeBox = false,
                BackColor = Theme.SURFACE
            };
            dlg.Controls.Add(new Label { Text = "Goreskan tanda tangan di kotak putih", Location = new Point(S(20), S(14)), AutoSize = true, Font = Theme.FontLabel(9.5f) });
            var pad = new SignaturePadControl { Location = new Point(S(20), S(40)), Size = new Size(S(420), S(170)) };
            var btnClear = Theme.CreateButton("Bersihkan", false, Theme.TEXT, S(34), S(110));
            btnClear.Location = new Point(S(20), S(222));
            btnClear.Click += (s, e) => pad.Clear();
            var btnOk = Theme.CreateButton("Sisipkan", true, Theme.TEAL, S(34), S(150));
            btnOk.Location = new Point(S(290), S(222));
            btnOk.Click += (s, e) =>
            {
                sig = pad.ToBitmap();
                if (sig == null) { Theme.Toast(dlg, "Tanda tangan masih kosong"); return; }
                dlg.DialogResult = DialogResult.OK;
            };
            // tanda tangan / stempel tersimpan, sama dengan dialog tanda tangan di Pembaca dan jendela utama
            var btnLib = Theme.CreateButton("Dari pustaka…", false, Theme.ACCENT, S(34), S(140));
            btnLib.Location = new Point(S(140), S(222));
            btnLib.Click += (s, e) =>
            {
                var picked = Ui.PickStamp(dlg, "Pilih tanda tangan / stempel");
                if (picked == null) return;
                sig = picked;
                dlg.DialogResult = DialogResult.OK;
            };
            dlg.Controls.AddRange(new Control[] { pad, btnClear, btnLib, btnOk });
            Theme.EscapeCloses(dlg);
            if (dlg.ShowDialog(this) == DialogResult.OK && sig != null)
                AddImageObject(sig, 0.25f);
        }

        // ---------- undo / redo ----------
        private static List<EditObj> CloneList(List<EditObj> src) => src.Select(o => o.Clone()).ToList();

        private void PushUndo()
        {
            if (_cur < 0) return;
            _undo.Push((_cur, CloneList(_objs[_cur])));
            _redo.Clear();
            if (_undo.Count > 100)
            {
                var keep = _undo.ToArray().Take(100).ToArray();   // urutan: teratas dulu
                Array.Reverse(keep);                              // jadi: terbawah dulu
                _undo.Clear();
                foreach (var k in keep) _undo.Push(k);
            }
            UpdateUndoButtons();
        }

        private void Undo()
        {
            _canvas.EndEdit(true);
            if (_undo.Count == 0) return;
            var (p, state) = _undo.Pop();
            _redo.Push((p, CloneList(_objs[p])));
            _objs[p] = state;
            AfterHistoryStep(p);
        }

        private void Redo()
        {
            _canvas.EndEdit(true);
            if (_redo.Count == 0) return;
            var (p, state) = _redo.Pop();
            _undo.Push((p, CloneList(_objs[p])));
            _objs[p] = state;
            AfterHistoryStep(p);
        }

        private void AfterHistoryStep(int p)
        {
            _dirty = true;
            _recover?.Changed();
            if (p != _cur) GoTo(p);
            _canvas.Objects = _objs[_cur];
            _canvas.Selected = null;
            SyncFromSelection();
            RefreshThumb(p);
            UpdateUndoButtons();
            UpdateStatus();
            _canvas.Invalidate();
        }

        private void UpdateUndoButtons()
        {
            if (_btnUndo != null) _btnUndo.Enabled = _undo.Count > 0;
            if (_btnRedo != null) _btnRedo.Enabled = _redo.Count > 0;
        }

        private void OnObjectsChanged()
        {
            _dirty = true;
            _recover?.Changed();
            RefreshThumb(_cur);
            UpdateUndoButtons();
            UpdateStatus();
            _canvas.Invalidate();
        }

        // ---------- keyboard ----------
        protected override void OnKeyDown(KeyEventArgs e)
        {
            base.OnKeyDown(e);
            if (_canvas == null || _canvas.IsEditing) return;
            if (e.Control && e.KeyCode == Keys.Z) { Undo(); e.Handled = true; }
            else if (e.Control && e.KeyCode == Keys.Y) { Redo(); e.Handled = true; }
            else if (e.Control && e.Shift && e.KeyCode == Keys.S) { _ = SaveAsAsync(); e.Handled = true; }
            else if (e.Control && e.KeyCode == Keys.S) { _ = SaveAsync(); e.Handled = true; }
            else if (e.Control && e.KeyCode == Keys.P) { PrintDocument(); e.Handled = true; }
            else if (e.Control && e.KeyCode is Keys.Oemplus or Keys.Add) { ZoomBy(1.15f); e.Handled = true; }
            else if (e.Control && e.KeyCode is Keys.OemMinus or Keys.Subtract) { ZoomBy(1f / 1.15f); e.Handled = true; }
            else if (e.Control && e.KeyCode is Keys.D0 or Keys.NumPad0) { ZoomTrueSize(); e.Handled = true; }
            else if (e.KeyCode == Keys.Delete && ActiveControl is not ComboBox && ActiveControl is not NumericUpDown)
            {
                _canvas.DeleteSelected();
                e.Handled = true;
            }
            else if (e.KeyCode == Keys.Escape) { SetTool(EditTool.Select); e.Handled = true; }
        }

        // ---------- tutup ----------
        protected override void OnFormClosing(FormClosingEventArgs e)
        {
            if (_exporting) { e.Cancel = true; return; }
            _recover?.Closing(e);
            if (_dirty && Ui.ShouldAskToSave(e))
            {
                var choice = Ui.AskSaveChanges(this, Path.GetFileName(_savePath ?? _origin),
                    _savePath != null ? $"Perubahan disimpan ke {Path.GetFileName(_savePath)}." : "Anda akan memilih lokasi untuk PDF hasil edit.", "Simpan");
                if (choice == SaveChoice.Cancel) { e.Cancel = true; return; }
                if (choice == SaveChoice.Save)
                {
                    // penyimpanan berjalan asinkron: batalkan penutupan ini, lalu tutup sendiri setelah PDF benar-benar tersimpan
                    e.Cancel = true;
                    _closeAfterSave = true;
                    BeginInvoke(new Action(async () =>
                    {
                        try
                        {
                            if (await SaveAsync() && !IsDisposed) Close();
                        }
                        finally { _closeAfterSave = false; }
                    }));
                    return;
                }
            }
            base.OnFormClosing(e);
        }

        protected override void OnFormClosed(FormClosedEventArgs e)
        {
            base.OnFormClosed(e);
            _recover?.Closed();
            _recover?.Dispose();
            foreach (var b in _pages) b.Dispose();
            foreach (var b in _ownedBitmaps) b.Dispose();
            _pages.Clear();
            _ownedBitmaps.Clear();
            foreach (var b in _thumbBitmaps) b.Dispose();
            _thumbBitmaps.Clear();
            _tips.Dispose();
        }
    }
}
