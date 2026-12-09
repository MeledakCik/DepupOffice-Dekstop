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
}
