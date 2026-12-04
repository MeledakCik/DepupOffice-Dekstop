using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;
using DepupOfficeDesktop.Core;

namespace DepupOfficeDesktop.Controls
{
    /// <summary>
    /// "Mode Dokumen" editor Sheet (Android SheetDocView): lembar kerja tampil sebagai halaman A4 bertumpuk, persis
    /// seperti hasil cetak/PDF karena memakai <see cref="SheetLayout.Doc"/> yang sama. Gulir dengan roda/seret,
    /// Ctrl+roda atau Ctrl +/− untuk memperbesar (1×–4×), klik dua kali untuk memperbesar/kembali, PageUp/PageDown,
    /// Home/End. Hanya halaman yang tampak yang digambar.
    /// </summary>
    public sealed class SheetDocView : Control
    {
        private SheetLayout.Doc? _doc;
        private float _zoom = 1f, _offX, _offY;
        private Point? _drag;
        private float _dragX, _dragY;

        public SheetDocView()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer
                     | ControlStyles.ResizeRedraw | ControlStyles.Selectable, true);
            TabStop = true;
            Cursor = Cursors.SizeAll;
            AccessibleRole = AccessibleRole.Document;
            AccessibleName = "Pratinjau dokumen";
        }

        /// <summary>Dokumen yang ditampilkan; kepemilikan tetap pada pemanggil (tidak di-Dispose di sini).</summary>
        public SheetLayout.Doc? Doc
        {
            get => _doc;
            set
            {
                _doc = value; _zoom = 1f; _offX = _offY = 0;
                AccessibleName = value == null ? "Pratinjau dokumen" : $"Pratinjau dokumen, {value.Count} halaman";
                Invalidate();
            }
        }

        public float Zoom => _zoom;
        private float Pad => Theme.S(16);
        private float Gap => Theme.S(14);

        /// <summary>Skala pt → px pada zoom 1: halaman terlebar memenuhi lebar (dibatasi agar tidak raksasa di layar lebar).</summary>
        private float Fit()
        {
            if (_doc == null) return 1f;
            float maxW = 1f;
            for (int i = 0; i < _doc.Count; i++) maxW = Math.Max(maxW, _doc.PageSize(i).Width);
            float fit = (Width - 2 * Pad) / maxW;
            return Math.Clamp(fit, 0.05f, 1.6f * Theme.Scale);   // ±A4 seukuran kertas asli, tidak melebar penuh di monitor besar
        }

        private float Scale_ => Fit() * _zoom;

        private float ContentH()
        {
            if (_doc == null) return 0;
            float s = Scale_, h = Pad;
            for (int i = 0; i < _doc.Count; i++) h += _doc.PageSize(i).Height * s + Gap;
            return h + Pad;
        }

        private float ContentW()
        {
            if (_doc == null) return 0;
            float w = 0;
            for (int i = 0; i < _doc.Count; i++) w = Math.Max(w, _doc.PageSize(i).Width);
            return w * Scale_ + 2 * Pad;
        }

        private float MaxPageW()
        {
            float w = 1f;
            if (_doc != null) for (int i = 0; i < _doc.Count; i++) w = Math.Max(w, _doc.PageSize(i).Width);
            return w;
        }

        /// <summary>X layar (sebelum geser) tepi kiri halaman terlebar: di tengah bila muat, else selebar Pad.</summary>
        private float LeftEdge(float s) => (Math.Max(MaxPageW() * s + 2 * Pad, Width) - MaxPageW() * s) / 2f;

        private void Clamp()
        {
            _offX = Math.Clamp(_offX, 0, Math.Max(0, ContentW() - Width));
            _offY = Math.Clamp(_offY, 0, Math.Max(0, ContentH() - Height));
        }

        protected override void OnResize(EventArgs e) { base.OnResize(e); Clamp(); }

        /// <summary>Halaman pertama yang (sebagian) tampak.</summary>
        public int PageAtTop()
        {
            if (_doc == null) return 0;
            float s = Scale_, y = Pad;
            for (int i = 0; i < _doc.Count; i++) { y += _doc.PageSize(i).Height * s + Gap; if (y > _offY) return i; }
            return Math.Max(0, _doc.Count - 1);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            g.Clear(Theme.SURFACE2);
            if (_doc == null) return;
            float s = Scale_, cw = ContentW();
            float y = Pad - _offY;
            int first = -1;
            using var shadow = new SolidBrush(Color.FromArgb(0x22, 0, 0, 0));
            for (int i = 0; i < _doc.Count; i++)
            {
                var size = _doc.PageSize(i);
                float pw = size.Width * s, ph = size.Height * s;
                if (y > Height) break;
                if (y + ph >= 0)
                {
                    if (first < 0) first = i;
                    float x = (Math.Max(cw, Width) - pw) / 2f - _offX;
                    g.FillRectangle(shadow, x + Theme.S(2), y + Theme.S(3), pw, ph);
                    g.FillRectangle(Brushes.White, x, y, pw, ph);
                    var st = g.Save();
                    g.SetClip(new RectangleF(x, y, pw, ph));
                    g.TranslateTransform(x, y);
                    g.ScaleTransform(s, s);
                    _doc.Draw(g, i);
                    g.Restore(st);
                }
                y += ph + Gap;
            }
            if (first >= 0)
            {
                // penunjuk halaman (pil gelap di bawah)
                string label = $"Halaman {first + 1} dari {_doc.Count}" + (_zoom > 1.01f ? $" · {(int)Math.Round(_zoom * 100)}%" : "");
                var f = Theme.FontHead(9f);   // dari tembolok Theme: jangan di-Dispose
                var ts = TextRenderer.MeasureText(label, f);
                int tw = ts.Width + Theme.S(24), th = Theme.S(28);
                var r = new Rectangle((Width - tw) / 2, Height - th - Theme.S(12), tw, th);
                g.SmoothingMode = SmoothingMode.AntiAlias;
                using (var gp = Theme.RoundedRect(r, th / 2))
                using (var pb = new SolidBrush(Color.FromArgb(0xCC, 0x1A, 0x1A, 0x1A))) g.FillPath(pb, gp);
                TextRenderer.DrawText(g, label, f, r, Color.White, TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding);
            }
            if (Focused && ShowFocusCues)
                using (var fp = new Pen(Theme.ACCENT, 2f)) g.DrawRectangle(fp, 1, 1, Width - 3, Height - 3);
        }

        // ---------- masukan ----------

        public void ZoomAt(float newZoom, float fx, float fy)
        {
            float z = Math.Clamp(newZoom, 1f, 4f);
            if (Math.Abs(z - _zoom) < 0.0001f) return;
            // titik halaman (pt) di bawah kursor tetap di tempatnya
            float s0 = Scale_;
            float docX = (fx + _offX - LeftEdge(s0)) / s0, docY = (fy + _offY - Pad) / s0;
            _zoom = z;
            float s1 = Scale_;
            _offX = LeftEdge(s1) + docX * s1 - fx; _offY = Pad + docY * s1 - fy;
            Clamp(); Invalidate();
        }

        private void ScrollBy(float dx, float dy) { _offX += dx; _offY += dy; Clamp(); Invalidate(); }

        protected override void OnMouseWheel(MouseEventArgs e)
        {
            if ((ModifierKeys & Keys.Control) != 0) ZoomAt(_zoom * (e.Delta > 0 ? 1.15f : 1 / 1.15f), e.X, e.Y);
            else if ((ModifierKeys & Keys.Shift) != 0) ScrollBy(-e.Delta * Theme.S(60) / 120f, 0);
            else ScrollBy(0, -e.Delta * Theme.S(60) / 120f);
            if (e is HandledMouseEventArgs h) h.Handled = true;
            base.OnMouseWheel(e);
        }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            Focus();
            if (e.Button == MouseButtons.Left) { _drag = e.Location; _dragX = _offX; _dragY = _offY; }
            base.OnMouseDown(e);
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            if (_drag is { } d) { _offX = _dragX - (e.X - d.X); _offY = _dragY - (e.Y - d.Y); Clamp(); Invalidate(); }
            base.OnMouseMove(e);
        }

        protected override void OnMouseUp(MouseEventArgs e) { _drag = null; base.OnMouseUp(e); }

        protected override void OnMouseDoubleClick(MouseEventArgs e)
        {
            ZoomAt(_zoom > 1.2f ? 1f : 2.5f, e.X, e.Y);
            base.OnMouseDoubleClick(e);
        }

        protected override bool IsInputKey(Keys k) =>
            (k & Keys.KeyCode) is Keys.Up or Keys.Down or Keys.Left or Keys.Right or Keys.PageUp or Keys.PageDown or Keys.Home or Keys.End
            || base.IsInputKey(k);

        protected override void OnKeyDown(KeyEventArgs e)
        {
            float line = Theme.S(48);
            switch (e.KeyCode)
            {
                case Keys.Down: ScrollBy(0, line); break;
                case Keys.Up: ScrollBy(0, -line); break;
                case Keys.Right: ScrollBy(line, 0); break;
                case Keys.Left: ScrollBy(-line, 0); break;
                case Keys.PageDown: case Keys.Space: ScrollBy(0, Height * 0.9f); break;
                case Keys.PageUp: ScrollBy(0, -Height * 0.9f); break;
                case Keys.Home: _offY = 0; Invalidate(); break;
                case Keys.End: _offY = float.MaxValue; Clamp(); Invalidate(); break;
                case Keys.Oemplus or Keys.Add when e.Control: ZoomAt(_zoom * 1.25f, Width / 2f, Height / 2f); break;
                case Keys.OemMinus or Keys.Subtract when e.Control: ZoomAt(_zoom / 1.25f, Width / 2f, Height / 2f); break;
                case Keys.D0 or Keys.NumPad0 when e.Control: ZoomAt(1f, Width / 2f, Height / 2f); break;
                default: base.OnKeyDown(e); return;
            }
            e.Handled = true;
        }

        protected override void OnGotFocus(EventArgs e) { Invalidate(); base.OnGotFocus(e); }
        protected override void OnLostFocus(EventArgs e) { Invalidate(); base.OnLostFocus(e); }
    }
}
