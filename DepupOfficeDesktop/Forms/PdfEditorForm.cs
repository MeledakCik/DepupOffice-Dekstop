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
    //  MODEL OBJEK EDIT (semua koordinat dalam piksel bitmap halaman)
    // =====================================================================

    internal enum EditTool { Select, Text, EditText, Highlight, Whiteout, Box, Pen }

    internal abstract class EditObj
    {
        public RectangleF Bounds;
        public abstract void Draw(Graphics g);
        public EditObj Clone() => (EditObj)MemberwiseClone();
    }

    internal sealed class TextObj : EditObj
    {
        public string Text = "Teks";
        public string FontName = "Segoe UI";
        public float SizePx = 28f;
        public bool Bold, Italic, Underline;
        public Color Ink = Color.Black;
        public StringAlignment Align = StringAlignment.Near;

        public FontStyle Style
        {
            get
            {
                var s = FontStyle.Regular;
                if (Bold) s |= FontStyle.Bold;
                if (Italic) s |= FontStyle.Italic;
                if (Underline) s |= FontStyle.Underline;
                return s;
            }
        }

        public Font MakeFont(float scale = 1f)
        {
            try { return new Font(FontName, Math.Max(1f, SizePx * scale), Style, GraphicsUnit.Pixel); }
            catch { return new Font("Segoe UI", Math.Max(1f, SizePx * scale), FontStyle.Regular, GraphicsUnit.Pixel); }
        }

        public override void Draw(Graphics g)
        {
            using var f = MakeFont();
            using var b = new SolidBrush(Ink);
            using var sf = new StringFormat(StringFormatFlags.NoClip) { Alignment = Align };
            g.DrawString(Text, f, b, Bounds, sf);
        }
    }

    internal sealed class RectObj : EditObj
    {
        public int Kind;                       // 0 = sorot, 1 = tutup/hapus, 2 = kotak garis
        public Color Fill = Color.White;
        public Color Line = Color.Black;
        public float LineW = 3f;

        public override void Draw(Graphics g)
        {
            if (Kind == 2)
            {
                using var p = new Pen(Line, LineW);
                g.DrawRectangle(p, Bounds.X, Bounds.Y, Bounds.Width, Bounds.Height);
            }
            else
            {
                using var b = new SolidBrush(Fill);
                g.FillRectangle(b, Bounds);
            }
        }
    }

    internal sealed class ImageObj : EditObj
    {
        public Bitmap Img;
        public ImageObj(Bitmap img) { Img = img; }

        public override void Draw(Graphics g)
        {
            g.InterpolationMode = InterpolationMode.HighQualityBicubic;
            g.DrawImage(Img, Bounds);
        }
    }

    internal sealed class StrokeObj(PointF[] normalized, Color ink, float width) : EditObj
    {
        public Color Ink => ink;
        public float Width => width;
        /// <summary>Titik goresan relatif terhadap Bounds (0..1), untuk salinan otomatis.</summary>
        public PointF[] Normalized => normalized;

        /// <summary>Titik goresan dalam piksel halaman, mengikuti Bounds setelah objek digeser atau diubah ukurannya.</summary>
        public PointF[] Points()
        {
            var points = new PointF[normalized.Length];
            for (int i = 0; i < points.Length; i++)
                points[i] = new PointF(Bounds.Left + normalized[i].X * Bounds.Width, Bounds.Top + normalized[i].Y * Bounds.Height);
            return points;
        }

        public override void Draw(Graphics g) => DrawPoints(g, Points(), ink, width);

        public static void DrawPoints(Graphics graphics, PointF[] points, Color ink, float width)
        {
            if (points.Length == 1)
            {
                using var fill = new SolidBrush(ink);
                graphics.FillEllipse(fill, points[0].X - width / 2, points[0].Y - width / 2, width, width);
                return;
            }
            using var pen = new Pen(ink, width) { StartCap = LineCap.Round, EndCap = LineCap.Round, LineJoin = LineJoin.Round };
            graphics.DrawLines(pen, points);
        }
    }

    // =====================================================================
    //  KANVAS HALAMAN
    // =====================================================================

    internal sealed class EditCanvas : Control
    {
        public Bitmap? Page;
        public List<EditObj> Objects = new();
        public float Zoom = 1f;
        public EditTool Tool = EditTool.Select;
        public EditObj? Selected;

        public event Action? SelectionChanged;
        public event Action? Changing;                 // dipanggil SEBELUM objek diubah (untuk undo)
        public event Action? Changed;                  // dipanggil SESUDAH objek berubah
        public event Action<PointF>? PointClicked;     // alat Teks / Edit Teks Asli
        public event Action<RectangleF>? RectDrawn;    // alat Sorot / Tutup / Kotak
        public event Action<PointF[]>? StrokeDrawn;
        public Color PenColor = Color.Black;
        public float PenWidth = 4f;

        private bool _moving, _resizing, _drawing, _undoPushed;
        private PointF _dragStart, _dragCur;
        private RectangleF _origBounds;
        private TextBox? _editor;
        private TextObj? _editing;
        private List<PointF>? _stroke;

        public bool IsEditing => _editor != null;

        public EditCanvas()
        {
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint |
                     ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw | ControlStyles.Selectable, true);
            TabStop = true;
            BackColor = Color.White;
        }

        // ---------- util ----------
        private RectangleF Scaled(RectangleF r) => new RectangleF(r.X * Zoom, r.Y * Zoom, r.Width * Zoom, r.Height * Zoom);

        private Rectangle HandleRect(EditObj o)
        {
            var r = Scaled(o.Bounds);
            int hs = Theme.S(12);
            return new Rectangle((int)r.Right - hs / 2, (int)r.Bottom - hs / 2, hs, hs);
        }

        private EditObj? HitTest(PointF pt)
        {
            for (int i = Objects.Count - 1; i >= 0; i--)
            {
                var b = Objects[i].Bounds;
                b.Inflate(4f, 4f);
                if (b.Contains(pt)) return Objects[i];
            }
            return null;
        }

        public void AutoHeight(TextObj t)
        {
            using var g = CreateGraphics();
            using var f = t.MakeFont();
            using var sf = new StringFormat(StringFormatFlags.NoClip) { Alignment = t.Align };
            var sz = g.MeasureString(string.IsNullOrEmpty(t.Text) ? " " : t.Text, f, (int)Math.Max(20f, t.Bounds.Width), sf);
            t.Bounds = new RectangleF(t.Bounds.X, t.Bounds.Y, t.Bounds.Width, Math.Max(sz.Height + 4f, t.SizePx * 1.3f));
        }

        public void SelectObject(EditObj? o)
        {
            Selected = o;
            SelectionChanged?.Invoke();
            Invalidate();
        }

        public void DeleteSelected()
        {
            if (Selected == null || _editor != null) return;
            Changing?.Invoke();
            Objects.Remove(Selected);
            Selected = null;
            SelectionChanged?.Invoke();
            Changed?.Invoke();
            Invalidate();
        }

        // ---------- edit teks langsung di halaman ----------
        public void BeginEdit(TextObj t)
        {
            EndEdit(true);
            _editing = t;
            Selected = t;
            var r = Scaled(t.Bounds);
            var tb = new TextBox
            {
                Multiline = true,
                AcceptsReturn = true,
                BorderStyle = BorderStyle.FixedSingle,
                Text = t.Text,
                ForeColor = t.Ink,
                BackColor = Color.FromArgb(255, 255, 251, 230),
                Font = t.MakeFont(Zoom),
                Location = new Point((int)r.X, (int)r.Y),
                Size = new Size((int)Math.Max(60f, r.Width), (int)Math.Max(24f, r.Height))
            };
            tb.KeyDown += (s, e) =>
            {
                if (e.KeyCode == Keys.Escape) { e.SuppressKeyPress = true; EndEdit(false); }
                else if (e.KeyCode == Keys.Enter && e.Control) { e.SuppressKeyPress = true; EndEdit(true); }
            };
            tb.Leave += (s, e) => { if (IsHandleCreated) BeginInvoke(new Action(() => EndEdit(true))); };
            Controls.Add(tb);
            _editor = tb;
            tb.Focus();
            tb.SelectAll();
            Invalidate();
        }

        public void EndEdit(bool commit)
        {
            if (_editor == null) return;
            var tb = _editor;
            var t = _editing;
            _editor = null;
            _editing = null;
            if (commit && t != null && tb.Text != t.Text)
            {
                Changing?.Invoke();
                t.Text = tb.Text;
                AutoHeight(t);
                Changed?.Invoke();
            }
            Controls.Remove(tb);
            tb.Dispose();
            Invalidate();
        }

        // ---------- gambar ----------
        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            g.Clear(Color.White);
            if (Page == null) return;

            g.InterpolationMode = InterpolationMode.HighQualityBicubic;
            g.DrawImage(Page, 0, 0, Width, Height);

            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.TextRenderingHint = TextRenderingHint.AntiAlias;
            var state = g.Save();
            g.ScaleTransform(Zoom, Zoom);
            foreach (var o in Objects)
            {
                if (ReferenceEquals(o, _editing)) continue;
                o.Draw(g);
            }
            if (_stroke is { Count: > 0 }) StrokeObj.DrawPoints(g, _stroke.ToArray(), PenColor, PenWidth);
            g.Restore(state);

            if (Selected != null && Objects.Contains(Selected))
            {
                var r = Scaled(Selected.Bounds);
                using var pen = new Pen(Theme.ACCENT, 1.5f) { DashStyle = DashStyle.Dash };
                g.DrawRectangle(pen, r.X, r.Y, r.Width, r.Height);
                var h = HandleRect(Selected);
                g.FillRectangle(Brushes.White, h);
                using var hp = new Pen(Theme.ACCENT, 2f);
                g.DrawRectangle(hp, h);
            }

            if (_drawing)
            {
                var rr = Norm(_dragStart, _dragCur);
                var sr = Scaled(rr);
                using var pen = new Pen(Theme.ACCENT, 1.5f) { DashStyle = DashStyle.Dash };
                g.DrawRectangle(pen, sr.X, sr.Y, sr.Width, sr.Height);
            }
        }

        private static RectangleF Norm(PointF a, PointF b)
            => new RectangleF(Math.Min(a.X, b.X), Math.Min(a.Y, b.Y), Math.Abs(a.X - b.X), Math.Abs(a.Y - b.Y));

        // ---------- mouse ----------
        protected override void OnMouseDown(MouseEventArgs e)
        {
            base.OnMouseDown(e);
            if (e.Button != MouseButtons.Left || Page == null) return;
            Focus();
            var pt = new PointF(e.X / Zoom, e.Y / Zoom);

            switch (Tool)
            {
                case EditTool.Select:
                    if (Selected != null && HandleRect(Selected).Contains(e.Location))
                    {
                        _resizing = true; _undoPushed = false; _dragStart = pt; _origBounds = Selected.Bounds;
                        return;
                    }
                    var hit = HitTest(pt);
                    if (!ReferenceEquals(hit, Selected)) { Selected = hit; SelectionChanged?.Invoke(); Invalidate(); }
                    if (hit != null)
                    {
                        _moving = true; _undoPushed = false; _dragStart = pt; _origBounds = hit.Bounds;
                    }
                    break;

                case EditTool.Text:
                case EditTool.EditText:
                    PointClicked?.Invoke(pt);
                    break;

                case EditTool.Pen:
                    _stroke = new List<PointF> { pt };
                    Capture = true;
                    Invalidate();
                    break;

                default:
                    _drawing = true;
                    _dragStart = pt;
                    _dragCur = pt;
                    break;
            }
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);
            if (Page == null) return;
            var pt = new PointF(e.X / Zoom, e.Y / Zoom);

            if (_stroke != null)
            {
                var last = _stroke[^1];
                if (_stroke.Count < 16000 && (Math.Abs(last.X - pt.X) >= 0.8f || Math.Abs(last.Y - pt.Y) >= 0.8f))
                {
                    _stroke.Add(new PointF(Math.Clamp(pt.X, 0, Page.Width), Math.Clamp(pt.Y, 0, Page.Height)));
                    Invalidate();
                }
                return;
            }
            if ((_moving || _resizing) && Selected != null)
            {
                float dx = pt.X - _dragStart.X, dy = pt.Y - _dragStart.Y;
                if (!_undoPushed)
                {
                    if (Math.Abs(dx) < 2f && Math.Abs(dy) < 2f) return;
                    Changing?.Invoke();
                    _undoPushed = true;
                }
                if (_moving)
                {
                    Selected.Bounds = new RectangleF(_origBounds.X + dx, _origBounds.Y + dy, _origBounds.Width, _origBounds.Height);
                }
                else
                {
                    float w = Math.Max(12f, _origBounds.Width + dx);
                    float h = Math.Max(12f, _origBounds.Height + dy);
                    if (Selected is ImageObj && _origBounds.Width > 0)
                        h = w * _origBounds.Height / _origBounds.Width;
                    Selected.Bounds = new RectangleF(_origBounds.X, _origBounds.Y, w, h);
                }
                Invalidate();
                return;
            }

            if (_drawing)
            {
                _dragCur = pt;
                Invalidate();
                return;
            }

            // kursor
            if (Tool == EditTool.Select)
            {
                if (Selected != null && HandleRect(Selected).Contains(e.Location)) Cursor = Cursors.SizeNWSE;
                else if (HitTest(pt) != null) Cursor = Cursors.SizeAll;
                else Cursor = Cursors.Default;
            }
            else if (Tool == EditTool.Text || Tool == EditTool.EditText) Cursor = Cursors.IBeam;
            else Cursor = Cursors.Cross;
        }

        protected override void OnMouseUp(MouseEventArgs e)
        {
            base.OnMouseUp(e);
            if (_stroke != null)
            {
                var points = _stroke.ToArray();
                _stroke = null;
                Capture = false;
                StrokeDrawn?.Invoke(points);
                Invalidate();
                return;
            }
            if (_drawing)
            {
                _drawing = false;
                var r = Norm(_dragStart, _dragCur);
                Invalidate();
                if (r.Width > 4f && r.Height > 4f) RectDrawn?.Invoke(r);
                return;
            }
            if (_moving || _resizing)
            {
                bool changed = _undoPushed;
                _moving = false;
                _resizing = false;
                _undoPushed = false;
                if (changed)
                {
                    if (Selected is TextObj t && Math.Abs(t.Bounds.Width - _origBounds.Width) > 0.5f) AutoHeight(t);
                    Changed?.Invoke();
                    Invalidate();
                }
            }
        }

        protected override void OnMouseDoubleClick(MouseEventArgs e)
        {
            base.OnMouseDoubleClick(e);
            if (Tool != EditTool.Select || Page == null) return;
            var hit = HitTest(new PointF(e.X / Zoom, e.Y / Zoom));
            if (hit is TextObj t)
            {
                _moving = false; _resizing = false;
                BeginEdit(t);
            }
        }
    }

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
    public sealed class PdfEditorForm : Form, IEditorWindow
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
        private OfficeButton _chkB = null!, _chkI = null!, _chkU = null!, _btnColor = null!;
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
            Shown += (s, e) => { FitWidth(); GoTo(0); if (annotate) SetTool(EditTool.Pen); };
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
                    var (loaded, pages) = Ui.Busy(owner, "Menyiapkan halaman editor PDF…", _ =>
                        PdfEngine.RenderAllPages(_src, PdfEngine.BudgetDim(_src, maxDim, 480, 512L << 20)));
                    if (!loaded) return;
                    _pages.AddRange(pages!);
                    try { if (new FileInfo(_src).Length <= 400L << 20) _pristine = File.ReadAllBytes(_src); }
                    catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { _pristine = null; }
                }
                else
                {
                    _pages.Add(PdfEngine.Decode(_src, 2000));
                }
                if (_pages.Count == 0)
                    Msg.Show(owner, "Tidak ada halaman yang bisa dimuat dari berkas ini.", "Editor PDF", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
            catch (Exception ex)
            {
                Msg.Show(owner, "Gagal membuka berkas: " + ex.Message, "Editor PDF", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        // ---------- bangun UI ----------
        /// <summary>Tombol ikon bilah atas; label = tooltip dan nama untuk pembaca layar.</summary>
        private IconButton Tool(string icon, string label, Action click)
        {
            var b = new IconButton(icon, Theme.TEXT, label, 20) { Size = new Size(S(38), S(38)) };
            b.Click += (s, e) => { if (b.Enabled) click(); };
            _tips.SetToolTip(b, label);
            return b;
        }

        private void BuildUi()
        {
            // ---- Bilah atas: nama & status simpan | urungkan · ulangi | zoom | halaman | Lainnya · Simpan ----
            _bar = new ToolbarStrip { TitleMinWidth = S(170) };
            var title = new Panel { Height = S(44), BackColor = Color.Transparent };
            bool isPdf = string.Equals(Path.GetExtension(_src), ".pdf", StringComparison.OrdinalIgnoreCase);
            var chip = new IconChip
            {
                Size = new Size(S(36), S(36)), Radius = S(10), Location = new Point(0, S(4)),
                Bg = isPdf ? Theme.RED_BG : Theme.INDIGO_BG, Fg = isPdf ? Theme.RED : Theme.INDIGO, Icon = isPdf ? CardIcon.Pdf : CardIcon.Image
            };
            _docName = new Label
            {
                Text = Path.GetFileName(_origin), Font = Theme.FontHead(11.5f), ForeColor = Theme.TEXT, AutoEllipsis = true, UseMnemonic = false,
                Location = new Point(S(46), S(1)), Height = S(24)
            };
            _docState = new Label
            {
                Font = Theme.FontBody(9f), ForeColor = Theme.MUTED, AutoEllipsis = true, UseMnemonic = false,
                Location = new Point(S(46), S(25)), Height = S(19)
            };
            title.Controls.AddRange(new Control[] { chip, _docName, _docState });
            title.Resize += (s, e) => _docName.Width = _docState.Width = Math.Max(S(20), title.ClientSize.Width - S(46));
            _tips.SetToolTip(_docName, _origin);
            _bar.Title = title;

            _btnUndo = Tool("undo", "Urungkan (Ctrl+Z)", Undo);
            _btnRedo = Tool("redo", "Ulangi (Ctrl+Y)", Redo);
            _bar.Add(ToolbarStrip.Group(_btnUndo, _btnRedo), 80);

            var zoomOut = Tool("zoom_out", "Perkecil (Ctrl −)", () => ZoomBy(1f / 1.15f));
            var zoomIn = Tool("zoom_in", "Perbesar (Ctrl +)", () => ZoomBy(1.15f));
            _zoomLabel = new Label
            {
                AutoSize = false, Size = new Size(S(54), S(32)), TextAlign = ContentAlignment.MiddleCenter, Font = Theme.FontLabel(10f),
                ForeColor = Theme.TEXT, UseMnemonic = false, Cursor = Cursors.Hand, Text = "100%"
            };
            _zoomLabel.Click += (s, e) => { _canvas.Zoom = 1f; ApplyZoom(); };
            _tips.SetToolTip(_zoomLabel, "Klik untuk ukuran asli (100%)");
            _bar.Add(ToolbarStrip.Group(zoomOut, _zoomLabel, zoomIn), 60, separatorBefore: true);
            _bar.Add(Tool("fit_width", "Pas lebar", FitWidth), 40, menuText: "Pas lebar", menuIcon: "fit_width", menuAction: FitWidth);

            _pagePrev = Tool("up", "Halaman sebelumnya (Page Up)", () => { if (_cur > 0) GoTo(_cur - 1); });
            _pageNext = Tool("down", "Halaman berikutnya (Page Down)", () => { if (_cur < _pages.Count - 1) GoTo(_cur + 1); });
            _pageLabel = new Label
            {
                AutoSize = false, Size = new Size(S(74), S(32)), TextAlign = ContentAlignment.MiddleCenter, Font = Theme.FontLabel(10f),
                ForeColor = Theme.TEXT, UseMnemonic = false
            };
            _bar.Add(ToolbarStrip.Group(_pagePrev, _pageLabel, _pageNext), 50, separatorBefore: true).Shown = _pages.Count > 1;

            IconButton? more = null;
            more = Tool("more", "Lainnya", () => ShowMoreMenu(more!));
            _bar.Add(more, ToolbarStrip.Pinned, separatorBefore: true);
            var save = Theme.CreateButton("Simpan", true, Theme.ACCENT, S(38));
            save.Margin = Padding.Empty;
            save.Width = TextRenderer.MeasureText("Simpan", save.Font).Width + S(40);
            save.Click += async (s, e) => await SaveAsync();
            _btnSave = save;
            _bar.Add(save, ToolbarStrip.Pinned);

            // ---- Baris alat: alat berikon + label (ringkas jadi ikon saja bila sempit) | properti teks kontekstual ----
            _toolRow = new Panel { Dock = DockStyle.Top, Height = S(46), BackColor = Theme.SURFACE };
            _toolRow.Paint += (s, e) => { using var p = new Pen(Theme.LINE); e.Graphics.DrawLine(p, 0, _toolRow.Height - 1, _toolRow.Width, _toolRow.Height - 1); };
            _toolFlow = new FlowLayoutPanel { AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, WrapContents = false, BackColor = Color.Transparent, Margin = Padding.Empty };
            Control Sep() => new Panel { Width = Math.Max(1, S(1)), Height = S(22), BackColor = Theme.LINE, Margin = new Padding(S(6), S(2), S(6), S(2)) };
            OfficeButton ToolBtn(string glyph, string label, string tip, Action click)
            {
                var b = new OfficeButton(glyph, label, tip) { Accent = Theme.ACCENT, Margin = new Padding(S(1), 0, S(1), 0) };
                b.Click += (s, e) => click();
                _tips.SetToolTip(b, tip);
                _allToolButtons.Add(b);
                _toolFlow.Controls.Add(b);
                return b;
            }
            void AddTool(EditTool tool, string glyph, string label, string tip) => _toolButtons[tool] = ToolBtn(glyph, label, tip, () => SetTool(tool));
            AddTool(EditTool.Select, "cursor", "Pilih", "Pilih, geser, dan ubah ukuran objek (Esc)");
            _toolFlow.Controls.Add(Sep());
            AddTool(EditTool.EditText, "text_edit", "Edit teks", "Klik baris teks asli di halaman untuk mengubahnya");
            AddTool(EditTool.Text, "text", "Teks", "Klik di halaman untuk menambah teks baru");
            ToolBtn("image", "Gambar", "Sisipkan gambar atau foto", InsertImage);
            ToolBtn("sign", "Tanda tangan", "Gambar tanda tangan, atau ambil dari pustaka TTD & stempel", InsertSignature);
            _toolFlow.Controls.Add(Sep());
            AddTool(EditTool.Highlight, "highlight", "Sorot", "Seret di atas teks untuk menandai dengan stabilo");
            AddTool(EditTool.Pen, "edit", "Pena", "Coretan tangan bebas");
            AddTool(EditTool.Whiteout, "redact", "Tutup", "Tutup bagian rahasia; isi di bawahnya benar-benar dihapus saat disimpan");
            AddTool(EditTool.Box, "rect", "Kotak", "Gambar bingkai kotak");
            _toolFlow.Controls.Add(Sep());
            _btnDelete = ToolBtn("trash", "Hapus", "Hapus objek terpilih (Delete)", () => _canvas.DeleteSelected());

            _textGroup = new FlowLayoutPanel { AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, WrapContents = false, BackColor = Color.Transparent, Margin = Padding.Empty };
            _cmbFont = new ComboBox
            {
                DropDownStyle = ComboBoxStyle.DropDownList, Width = S(150), FlatStyle = FlatStyle.Flat, Font = Theme.FontBody(9.5f),
                BackColor = Theme.SURFACE, ForeColor = Theme.TEXT, Margin = new Padding(S(2), S(2), S(4), 0), AccessibleName = "Jenis huruf"
            };
            var wanted = new[] { "Segoe UI", "Arial", "Calibri", "Cambria", "Times New Roman", "Georgia", "Verdana", "Tahoma", "Trebuchet MS", "Courier New", "Consolas" };
            var installed = new HashSet<string>(FontFamily.Families.Select(f => f.Name));
            foreach (var n in wanted) if (installed.Contains(n)) _cmbFont.Items.Add(n);
            if (_cmbFont.Items.Count == 0) _cmbFont.Items.Add("Segoe UI");
            _cmbFont.SelectedIndex = 0;
            _cmbFont.SelectedIndexChanged += (s, e) => ApplyTextProps();
            _tips.SetToolTip(_cmbFont, "Jenis huruf");

            _numSize = new NumericUpDown
            {
                Minimum = 6, Maximum = 200, Value = 14, Width = S(58), Font = Theme.FontBody(9.5f), BorderStyle = BorderStyle.FixedSingle,
                BackColor = Theme.SURFACE, ForeColor = Theme.TEXT, Margin = new Padding(S(2), S(2), S(6), 0), AccessibleName = "Ukuran huruf (pt)"
            };
            _numSize.ValueChanged += (s, e) => ApplyTextProps();
            _tips.SetToolTip(_numSize, "Ukuran huruf (pt)");

            OfficeButton Toggle(string glyph, string tip, Action click)
            {
                var b = new OfficeButton(glyph, "", tip, OfficeButtonKind.Icon) { Accent = Theme.ACCENT, Margin = new Padding(S(1), 0, S(1), 0) };
                b.Click += (s, e) => click();
                _tips.SetToolTip(b, tip);
                return b;
            }
            _chkB = Toggle("bold", "Tebal", () => { _chkB.Checked = !_chkB.Checked; ApplyTextProps(); });
            _chkI = Toggle("italic", "Miring", () => { _chkI.Checked = !_chkI.Checked; ApplyTextProps(); });
            _chkU = Toggle("underline", "Garis bawah", () => { _chkU.Checked = !_chkU.Checked; ApplyTextProps(); });
            _btnColor = Toggle("font_color", "Warna teks, pena, dan kotak", PickInkColor);
            _btnColor.Swatch = _ink;
            for (int a = 0; a < 3; a++)
            {
                int align = a;
                _alignButtons[a] = Toggle(a switch { 1 => "align_center", 2 => "align_right", _ => "align_left" },
                    a switch { 1 => "Rata tengah", 2 => "Rata kanan", _ => "Rata kiri" }, () => { SetAlignUi(align); ApplyTextProps(); });
            }
            SetAlignUi(0);
            _textGroup.Controls.AddRange(new Control[] { _cmbFont, _numSize, _chkB, _chkI, _chkU, Sep(), _alignButtons[0]!, _alignButtons[1]!, _alignButtons[2]!, Sep(), _btnColor });

            _toolRow.Controls.Add(_toolFlow);
            _toolRow.Controls.Add(_textGroup);
            _toolRow.Resize += (s, e) => LayoutToolRow();

            // --- Gambar mini halaman ---
            for (int i = 0; i < _pages.Count; i++) _thumbBitmaps.Add(MakeThumb(i));
            _thumbs = new PageThumbList(_thumbBitmaps) { Dock = DockStyle.Left, Width = S(150), BackColor = Theme.SURFACE };
            _thumbs.Reset();
            _thumbs.PageSelected += idx => { if (idx != _cur) GoTo(idx); };
            _thumbs.Visible = _pages.Count > 1;
            var thumbEdge = new Panel { Dock = DockStyle.Left, Width = Math.Max(1, S(1)), BackColor = Theme.LINE, Visible = _pages.Count > 1 };

            // --- Area halaman ---
            _host = new Panel { Dock = DockStyle.Fill, AutoScroll = true, BackColor = Theme.CANVAS };
            Theme.DarkScrollbars(_host);
            _canvas = new EditCanvas();
            _host.Controls.Add(_canvas);
            _host.Resize += (s, e) => CenterCanvas();
            _host.MouseWheel += OnHostWheel;
            _canvas.MouseWheel += OnHostWheel;

            _canvas.SelectionChanged += SyncFromSelection;
            _canvas.Changing += PushUndo;
            _canvas.Changed += OnObjectsChanged;
            _canvas.PointClicked += OnCanvasPointClicked;
            _canvas.RectDrawn += OnRectDrawn;
            _canvas.StrokeDrawn += OnStrokeDrawn;

            _status = new Label
            {
                Dock = DockStyle.Bottom, Height = S(28), TextAlign = ContentAlignment.MiddleLeft, BackColor = Theme.SURFACE,
                ForeColor = Theme.MUTED, Font = Theme.FontBody(9f), Padding = new Padding(S(12), 0, 0, 0), AutoEllipsis = true, UseMnemonic = false
            };

            Controls.Add(_host);
            Controls.Add(thumbEdge);
            Controls.Add(_thumbs);
            Controls.Add(_status);
            if (_recovered != null)
            {
                _recoveredNotice = AutoRecover.RecoveredNotice(_recovered, _savePath,
                    "Periksa isinya, lalu pilih Simpan untuk menyimpan hasil edit sebagai PDF baru.");
                Controls.Add(_recoveredNotice);
            }
            Controls.Add(_toolRow);
            Controls.Add(_bar);

            SetTool(EditTool.Select);
            UpdateUndoButtons();
            UpdateDocState();
            LayoutToolRow();
        }

        /// <summary>Alat di kiri, properti teks di kanan. Bila tidak muat, label alat disembunyikan (ikon + tooltip).</summary>
        private void LayoutToolRow()
        {
            if (_toolRow == null || _toolRow.ClientSize.Width <= 0) return;
            int pad = S(10), h = _toolRow.ClientSize.Height - 1;
            foreach (var b in _allToolButtons) b.Compact = false;
            _textGroup.Visible = _textGroupWanted;
            int textW = _textGroupWanted ? _textGroup.PreferredSize.Width + pad : 0;
            if (_toolFlow.PreferredSize.Width + textW + pad * 2 > _toolRow.ClientSize.Width)
                foreach (var b in _allToolButtons) b.Compact = true;
            _toolFlow.Size = _toolFlow.PreferredSize;
            _toolFlow.Location = new Point(pad, (h - _toolFlow.Height) / 2);
            _textGroup.Size = _textGroup.PreferredSize;
            _textGroup.Location = new Point(Math.Max(_toolFlow.Right + pad, _toolRow.ClientSize.Width - pad - _textGroup.Width), (h - _textGroup.Height) / 2);
        }

        /// <summary>Properti teks hanya tampil saat berguna: alat Teks / Edit teks, atau teks terpilih. Warna juga untuk Pena & Kotak.</summary>
        private void UpdateContextGroup()
        {
            if (_textGroup == null) return;
            bool text = _canvas.Tool is EditTool.Text or EditTool.EditText || _canvas.Selected is TextObj;
            bool ink = text || _canvas.Tool is EditTool.Pen or EditTool.Box;
            foreach (Control c in _textGroup.Controls) c.Visible = text || ReferenceEquals(c, _btnColor);
            _textGroupWanted = ink;
            LayoutToolRow();
        }

        private void SetAlignUi(int align)
        {
            _align = Math.Clamp(align, 0, 2);
            for (int a = 0; a < 3; a++) if (_alignButtons[a] is { } b) b.Checked = a == _align;
        }

        private StringAlignment AlignValue => _align == 1 ? StringAlignment.Center : _align == 2 ? StringAlignment.Far : StringAlignment.Near;

        private void PickInkColor()
        {
            using var cd = new ColorDialog { Color = _ink, FullOpen = true };
            if (cd.ShowDialog(this) != DialogResult.OK) return;
            _ink = cd.Color;
            _btnColor.Swatch = _ink;
            _canvas.PenColor = _ink;
            if (_canvas.Tool != EditTool.Pen) ApplyTextProps();
        }

        private void ShowMoreMenu(Control anchor)
        {
            var menu = new ContextMenuStrip { Font = Theme.FontBody(10f) };
            var owned = new List<Image>();
            Image? Ico(string? name)
            {
                if (name == null || !DepupIcons.Has(name)) return null;
                var b = DepupIcons.Render(name, S(18), Theme.TEXT);
                owned.Add(b);
                return b;
            }
            foreach (var it in _bar.Overflow)
            {
                var act = it.MenuAction!;
                menu.Items.Add(it.MenuText!, Ico(it.MenuIcon), (s, e) => act());
            }
            if (menu.Items.Count > 0) menu.Items.Add(new ToolStripSeparator());
            menu.Items.Add(new ToolStripMenuItem("Simpan", Ico("save"), async (s, e) => await SaveAsync()) { ShortcutKeyDisplayString = "Ctrl+S" });
            menu.Items.Add(new ToolStripMenuItem("Simpan sebagai…", null, async (s, e) => await SaveAsAsync()) { ShortcutKeyDisplayString = "Ctrl+Shift+S" });
            string? shown = _savePath ?? (File.Exists(_origin) ? _origin : null);
            if (shown != null)
            {
                menu.Items.Add(new ToolStripSeparator());
                menu.Items.Add("Tampilkan di folder", Ico("folder"), (s, e) => ShellOpen.Reveal(shown));
            }
            menu.Closed += (s, e) => BeginInvoke(new Action(() => { menu.Dispose(); foreach (var i in owned) i.Dispose(); }));
            menu.Show(anchor, new Point(anchor.Width, anchor.Height + S(2)), ToolStripDropDownDirection.BelowLeft);
        }

        /// <summary>Nama berkas + status simpan di bilah atas, dan judul jendela (tanda • = ada perubahan).</summary>
        private void UpdateDocState()
        {
            if (_docState == null) return;
            string target = _savePath != null ? Path.GetFileName(_savePath) : "";
            _docName.Text = _savePath != null ? Path.GetFileName(_savePath) : Path.GetFileName(_origin);
            _docState.Text = _dirty
                ? (_savePath != null ? "Perubahan belum disimpan" : "Perubahan belum disimpan · pilih lokasi saat menyimpan")
                : _savedAt is { } at ? $"Tersimpan pukul {at:HH.mm}" : "Belum ada perubahan";
            _docState.ForeColor = _dirty ? Theme.AMBER : Theme.MUTED;
            _tips.SetToolTip(_btnSave, _savePath != null ? $"Simpan ke {target} (Ctrl+S)" : "Simpan sebagai PDF baru (Ctrl+S)");
            string name = _docName.Text;
            Text = $"{(_dirty ? "• " : "")}{name} — Editor PDF — {Theme.AppName}";
        }

        private Bitmap MakeThumb(int i)
        {
            var bmp = new Bitmap(S(96), S(128), PixelFormat.Format32bppArgb);
            using var g = Graphics.FromImage(bmp);
            g.Clear(Color.White);
            g.InterpolationMode = InterpolationMode.HighQualityBicubic;
            var pg = _pages[i];
            float sc = Math.Min((bmp.Width - 4f) / pg.Width, (bmp.Height - 4f) / pg.Height);
            float w = pg.Width * sc, h = pg.Height * sc;
            float ox = (bmp.Width - w) / 2f, oy = (bmp.Height - h) / 2f;
            g.DrawImage(pg, ox, oy, w, h);
            if (_objs.Length > i)
            {
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.TextRenderingHint = TextRenderingHint.AntiAlias;
                g.TranslateTransform(ox, oy);
                g.ScaleTransform(sc, sc);
                foreach (var o in _objs[i]) o.Draw(g);
            }
            using var pen = new Pen(Theme.LINE);
            g.ResetTransform();
            g.DrawRectangle(pen, 0, 0, bmp.Width - 1, bmp.Height - 1);
            return bmp;
        }

        private void RefreshThumb(int i)
        {
            if (i < 0 || i >= _thumbBitmaps.Count) return;
            var old = _thumbBitmaps[i];
            _thumbBitmaps[i] = MakeThumb(i);
            old.Dispose();
            _thumbs.InvalidatePage(i);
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

        private void FitWidth()
        {
            if (_pages.Count == 0) return;
            var pg = _pages[Math.Max(0, _cur)];
            // halaman lebih tinggi dari layar: sisakan tempat bilah gulir tegak agar tidak muncul bilah gulir mendatar
            int avail = _host.ClientSize.Width - S(40);
            if (!_host.VerticalScroll.Visible) avail -= SystemInformation.VerticalScrollBarWidth;
            float z = avail / (float)pg.Width;
            _canvas.Zoom = Math.Clamp(z, 0.2f, 3f);
            if (_cur >= 0) ApplyZoom();
        }

        private void ZoomBy(float f)
        {
            _canvas.Zoom = Math.Clamp(_canvas.Zoom * f, 0.2f, 4f);
            ApplyZoom();
        }

        private void ApplyZoom()
        {
            if (_canvas.Page == null) return;
            _canvas.EndEdit(true);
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
            _zoomLabel.Text = $"{(int)Math.Round(_canvas.Zoom * 100)}%";
            _status.Text = SaveHint();
            UpdateDocState();
        }

        private string SaveHint() => _canvas.Tool switch
        {
            EditTool.EditText => "Klik baris teks asli di halaman untuk mengubahnya. Esc untuk selesai.",
            EditTool.Text => "Klik di halaman lalu ketik. Klik dua kali teks untuk menyuntingnya lagi.",
            EditTool.Highlight => "Seret di atas teks untuk menyorot.",
            EditTool.Pen => "Tahan dan seret untuk mencoret. Warna pena ada di kanan baris alat.",
            EditTool.Whiteout => "Seret untuk menutup bagian rahasia. Isi di bawahnya dihapus permanen saat disimpan.",
            EditTool.Box => "Seret untuk menggambar kotak.",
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

        private float PxPerPt()
        {
            var pg = _pages[Math.Max(0, _cur)];
            float widthPt = pg.Width >= pg.Height ? 842f : 595f;
            return pg.Width / widthPt;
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
                _btnColor.Swatch = _ink;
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
                Msg.Show(this, "Gambar tidak bisa dibuka: " + ex.Message, "Sisipkan Gambar", MessageBoxButtons.OK, MessageBoxIcon.Warning);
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
            dlg.Controls.Add(new Label { Text = "Goreskan tanda tangan di kotak putih:", Location = new Point(S(20), S(14)), AutoSize = true, Font = Theme.FontLabel(9.5f) });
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
            dlg.Controls.AddRange(new Control[] { pad, btnClear, btnOk });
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
            else if (e.Control && e.KeyCode is Keys.Oemplus or Keys.Add) { ZoomBy(1.15f); e.Handled = true; }
            else if (e.Control && e.KeyCode is Keys.OemMinus or Keys.Subtract) { ZoomBy(1f / 1.15f); e.Handled = true; }
            else if (e.Control && e.KeyCode is Keys.D0 or Keys.NumPad0) { _canvas.Zoom = 1f; ApplyZoom(); e.Handled = true; }
            else if (e.KeyCode == Keys.Delete && ActiveControl is not ComboBox && ActiveControl is not NumericUpDown)
            {
                _canvas.DeleteSelected();
                e.Handled = true;
            }
            else if (e.KeyCode == Keys.Escape) { SetTool(EditTool.Select); e.Handled = true; }
        }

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
