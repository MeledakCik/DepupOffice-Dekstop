using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;
using DepupOfficeDesktop.Core;

namespace DepupOfficeDesktop.Controls
{
    /// <summary>
    /// Daftar gambar mini halaman (Editor PDF), dilukis sendiri agar terbaca di mode terang dan gelap: halaman terpilih
    /// berbingkai warna aksen, nomor halaman di bawahnya. Klik, panah atas/bawah, Home/End, dan Page Up/Down memilih halaman.
    /// Gambar mini milik pemanggil (tidak dibuang oleh kontrol ini).
    /// </summary>
    public sealed class PageThumbList : ScrollableControl
    {
        private static int S(int v) => Theme.S(v);
        private readonly IReadOnlyList<Bitmap> _thumbs;
        private int _selected = -1, _hot = -1;

        public event Action<int>? PageSelected;

        public PageThumbList(IReadOnlyList<Bitmap> thumbs)
        {
            _thumbs = thumbs;
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer
                     | ControlStyles.ResizeRedraw | ControlStyles.Selectable, true);
            AutoScroll = true;
            BackColor = Theme.SURFACE;
            TabStop = true;
            AccessibleRole = AccessibleRole.List;
            AccessibleName = "Daftar halaman";
        }

        private int ThumbH => _thumbs.Count > 0 ? _thumbs[0].Height : S(128);
        private int CellH => ThumbH + S(42);
        private int Top0 => S(8);

        public int Selected
        {
            get => _selected;
            set
            {
                if (value == _selected) return;
                _selected = value;
                AccessibilityNotifyClients(AccessibleEvents.Selection, value);
                EnsureVisible(value);
                Invalidate();
            }
        }

        /// <summary>Hitung ulang tinggi gulir (panggil setelah daftar gambar mini diisi atau berubah jumlahnya).</summary>
        public void Reset()
        {
            AutoScrollMinSize = new Size(0, Top0 * 2 + _thumbs.Count * CellH);
            Invalidate();
        }

        public void InvalidatePage(int i) { if (i >= 0 && i < _thumbs.Count) Invalidate(CellRect(i)); }

        private Rectangle CellRect(int i) => new(0, Top0 + i * CellH + AutoScrollPosition.Y, ClientSize.Width, CellH);

        private void EnsureVisible(int i)
        {
            if (i < 0 || i >= _thumbs.Count) return;
            int top = Top0 + i * CellH, scroll = -AutoScrollPosition.Y;
            if (top < scroll) AutoScrollPosition = new Point(0, Math.Max(0, top - Top0));
            else if (top + CellH > scroll + ClientSize.Height) AutoScrollPosition = new Point(0, top + CellH - ClientSize.Height + Top0);
        }

        private int IndexAt(Point p)
        {
            int i = (p.Y - AutoScrollPosition.Y - Top0) / CellH;
            return p.Y - AutoScrollPosition.Y - Top0 >= 0 && i >= 0 && i < _thumbs.Count ? i : -1;
        }

        private void Choose(int i)
        {
            if (i < 0 || i >= _thumbs.Count) return;
            Selected = i;
            PageSelected?.Invoke(i);
        }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            base.OnMouseDown(e);
            Focus();
            if (e.Button == MouseButtons.Left) Choose(IndexAt(e.Location));
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);
            int i = IndexAt(e.Location);
            if (i == _hot) return;
            int old = _hot;
            _hot = i;
            InvalidatePage(old);
            InvalidatePage(i);
            Cursor = i >= 0 ? Cursors.Hand : Cursors.Default;
        }

        protected override void OnMouseLeave(EventArgs e)
        {
            base.OnMouseLeave(e);
            int old = _hot;
            _hot = -1;
            InvalidatePage(old);
        }

        protected override void OnMouseWheel(MouseEventArgs e)
        {
            base.OnMouseWheel(e);
            Invalidate();
        }

        protected override void OnScroll(ScrollEventArgs se)
        {
            base.OnScroll(se);
            Invalidate();
        }

        protected override bool IsInputKey(Keys keyData) =>
            keyData is Keys.Up or Keys.Down or Keys.Home or Keys.End or Keys.PageUp or Keys.PageDown || base.IsInputKey(keyData);

        protected override void OnKeyDown(KeyEventArgs e)
        {
            int perPage = Math.Max(1, ClientSize.Height / CellH);
            int target = e.KeyCode switch
            {
                Keys.Up => _selected - 1,
                Keys.Down => _selected + 1,
                Keys.Home => 0,
                Keys.End => _thumbs.Count - 1,
                Keys.PageUp => _selected - perPage,
                Keys.PageDown => _selected + perPage,
                _ => int.MinValue
            };
            if (target != int.MinValue)
            {
                e.Handled = true;
                Choose(Math.Clamp(target, 0, Math.Max(0, _thumbs.Count - 1)));
                return;
            }
            base.OnKeyDown(e);
        }

        protected override void OnGotFocus(EventArgs e) { base.OnGotFocus(e); InvalidatePage(_selected); }
        protected override void OnLostFocus(EventArgs e) { base.OnLostFocus(e); InvalidatePage(_selected); }

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.InterpolationMode = InterpolationMode.HighQualityBicubic;
            if (_thumbs.Count == 0) return;
            int scroll = -AutoScrollPosition.Y;
            int first = Math.Max(0, (scroll - Top0) / CellH);
            int last = Math.Min(_thumbs.Count - 1, (scroll + ClientSize.Height) / CellH + 1);
            for (int i = first; i <= last; i++)
            {
                var cell = CellRect(i);
                if (!cell.IntersectsWith(e.ClipRectangle)) continue;
                var img = _thumbs[i];
                int x = (cell.Width - img.Width) / 2, y = cell.Y + S(6);
                bool sel = i == _selected, hot = i == _hot;
                if (sel || hot)
                {
                    var ring = new Rectangle(x - S(5), y - S(5), img.Width + S(10), img.Height + S(10));
                    using var path = Theme.RoundedRect(ring, S(8));
                    using (var fill = new SolidBrush(sel ? Theme.BLUE_BG : Theme.SURFACE2)) g.FillPath(fill, path);
                    if (sel) using (var pen = new Pen(Theme.ACCENT, Math.Max(2f, 2f * Theme.Scale))) g.DrawPath(pen, path);
                }
                using (var shadow = new SolidBrush(Color.FromArgb(Theme.Dark ? 80 : 24, 0, 0, 0)))
                    g.FillRectangle(shadow, x + 1, y + 2, img.Width, img.Height);
                g.DrawImage(img, x, y, img.Width, img.Height);
                var label = new Rectangle(cell.X, y + img.Height + S(8), cell.Width, S(20));
                TextRenderer.DrawText(g, (i + 1).ToString(System.Globalization.CultureInfo.InvariantCulture),
                    sel ? Theme.FontLabel(9.5f, FontStyle.Bold) : Theme.FontBody(9.5f), label,
                    sel ? Theme.ACCENT_LIGHT : Theme.MUTED, TextFormatFlags.HorizontalCenter | TextFormatFlags.Top | TextFormatFlags.NoPrefix);
                if (sel && Focused && ShowFocusCues)
                    using (var fp = new Pen(Theme.ACCENT_LIGHT) { DashStyle = DashStyle.Dot })
                        g.DrawRectangle(fp, Rectangle.Inflate(new Rectangle(x, y, img.Width, img.Height), S(8), S(8)));
            }
        }
    }
}
