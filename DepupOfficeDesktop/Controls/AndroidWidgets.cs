using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;
using DepupOfficeDesktop.Core;

namespace DepupOfficeDesktop.Controls
{
    /// <summary>Dasar kontrol gambar-sendiri yang transparan (latar induk tampak di sudut).</summary>
    public abstract class PaintedControl : Control
    {
        protected static int S(int v) => Theme.S(v);
        protected bool Hot, Down;

        protected PaintedControl()
        {
            SetStyle(ControlStyles.SupportsTransparentBackColor | ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint
                     | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            BackColor = Color.Transparent;
        }

        protected override void OnMouseEnter(EventArgs e) { Hot = true; Invalidate(); base.OnMouseEnter(e); }
        protected override void OnMouseLeave(EventArgs e) { Hot = Down = false; Invalidate(); base.OnMouseLeave(e); }
        protected override void OnMouseDown(MouseEventArgs e) { Down = true; Invalidate(); base.OnMouseDown(e); }
        protected override void OnMouseUp(MouseEventArgs e) { Down = false; Invalidate(); base.OnMouseUp(e); }
    }

    /// <summary>Satu ikon Android tanpa wadah.</summary>
    public sealed class IconGlyph : PaintedControl
    {
        private readonly string _icon;
        private readonly Color _color;
        public IconGlyph(string icon, Color color) { _icon = icon; _color = color; TabStop = false; }
        protected override void OnPaint(PaintEventArgs e) => DepupIcons.Draw(e.Graphics, _icon, ClientRectangle, _color);
    }

    /// <summary>Titik warna legenda (bulat penuh, bukan karakter "●" yang bergantung font).</summary>
    public sealed class DotMark : PaintedControl
    {
        private readonly Color _color;
        public DotMark(Color color) { _color = color; TabStop = false; }
        protected override void OnPaint(PaintEventArgs e)
        {
            e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
            using var b = new SolidBrush(_color);
            e.Graphics.FillEllipse(b, 0, 0, Width - 1, Height - 1);
        }
    }

    /// <summary>
    /// Tombol ikon bulat (Android iconBtn): hanya ikon, lingkaran lembut saat disorot/ditekan, cincin fokus keyboard.
    /// Label wajib lewat <see cref="Control.AccessibleName"/> (dibacakan pembaca layar &amp; dipakai sebagai tooltip).
    /// </summary>
    public sealed class IconButton : PaintedControl
    {
        private string _icon;
        private Color _color;
        private readonly int _glyph;

        public IconButton(string icon, Color color, string label, int glyph = 20)
        {
            _icon = icon; _color = color; _glyph = glyph;
            AccessibleName = label; AccessibleRole = AccessibleRole.PushButton;
            Cursor = Cursors.Hand; TabStop = true;
            Size = new Size(S(40), S(40));
        }

        /// <summary>Lingkaran isian tetap (mis. status aktif: catatan disematkan = PRIMARY_C). Null = hanya saat disorot.</summary>
        public Color? Fill { get => _fill; set { _fill = value; Invalidate(); } }
        private Color? _fill;

        public void SetIcon(string icon, Color color, string label)
        {
            _icon = icon; _color = color; AccessibleName = label;
            Invalidate();
        }

        protected override bool IsInputKey(Keys k) => k is Keys.Enter or Keys.Space || base.IsInputKey(k);
        protected override void OnKeyDown(KeyEventArgs e)
        {
            if (e.KeyCode is Keys.Enter or Keys.Space) { e.SuppressKeyPress = true; OnClick(EventArgs.Empty); return; }
            base.OnKeyDown(e);
        }
        protected override void OnGotFocus(EventArgs e) { Invalidate(); base.OnGotFocus(e); }
        protected override void OnLostFocus(EventArgs e) { Invalidate(); base.OnLostFocus(e); }

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            var r = new Rectangle(0, 0, Width - 1, Height - 1);
            if (_fill is { } fill && !Down)
                using (var b = new SolidBrush(fill)) g.FillEllipse(b, r);
            else if (Hot || Down)
                using (var b = new SolidBrush(Down ? Theme.SURFACE3 : Theme.SURFACE2)) g.FillEllipse(b, r);
            if (Focused && ShowFocusCues)
                using (var p = new Pen(Theme.ACCENT, Math.Max(1.5f, 2f * Theme.Scale))) g.DrawEllipse(p, Rectangle.Inflate(r, -1, -1));
            int ic = S(_glyph);
            DepupIcons.Draw(g, _icon, new RectangleF((Width - ic) / 2f, (Height - ic) / 2f, ic, ic), Enabled ? _color : Theme.LINE_STRONG);
        }
    }

    /// <summary>Tombol pil putih di atas panel biru (Android heroBtn): ikon + label berwarna biru.</summary>
    public sealed class HeroButton : PaintedControl
    {
        private readonly string _icon;
        public HeroButton(string text, string icon)
        {
            Text = text; _icon = icon;
            Cursor = Cursors.Hand; TabStop = true;
            AccessibleName = text; AccessibleRole = AccessibleRole.PushButton;
            var f = Theme.FontLabel(10.5f, FontStyle.Bold);
            Size = new Size(TextRenderer.MeasureText(text, f).Width + S(18 + 18 + 8 + 20), S(44));
        }

        protected override bool IsInputKey(Keys k) => k is Keys.Enter or Keys.Space || base.IsInputKey(k);
        protected override void OnKeyDown(KeyEventArgs e)
        {
            if (e.KeyCode is Keys.Enter or Keys.Space) { e.SuppressKeyPress = true; OnClick(EventArgs.Empty); return; }
            base.OnKeyDown(e);
        }
        protected override void OnGotFocus(EventArgs e) { Invalidate(); base.OnGotFocus(e); }
        protected override void OnLostFocus(EventArgs e) { Invalidate(); base.OnLostFocus(e); }

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            var r = new Rectangle(0, 0, Width - 1, Height - 1);
            using (var path = Theme.RoundedRect(r, Height / 2))
            using (var b = new SolidBrush(Down ? Color.FromArgb(0xE6, 0xEC, 0xFF) : Hot ? Color.FromArgb(0xF3, 0xF6, 0xFF) : Color.White))
                g.FillPath(b, path);
            int ic = S(18);
            DepupIcons.Draw(g, _icon, new RectangleF(S(18), (Height - ic) / 2f, ic, ic), Theme.ACCENT);
            TextRenderer.DrawText(g, Text, Theme.FontLabel(10.5f, FontStyle.Bold), new Rectangle(S(18) + ic + S(8), 0, Width - S(18) - ic - S(8), Height),
                Theme.ACCENT, TextFormatFlags.VerticalCenter | TextFormatFlags.Left | TextFormatFlags.NoPrefix);
            if (Focused && ShowFocusCues) using (var fp = new Pen(Color.White, 2)) using (var p2 = Theme.RoundedRect(Rectangle.Inflate(r, 2, 2), Height / 2 + 2)) g.DrawPath(fp, p2);
        }
    }

    /// <summary>Ilustrasi bingkai pindai di kartu Scan (Android ScanFrameView): kertas + sudut putih.</summary>
    public sealed class ScanFrameArt : PaintedControl
    {
        public ScanFrameArt() { TabStop = false; }

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            float w = Width, h = Height;
            float pw = w * 0.34f, ph = h * 0.74f, pl = (w - pw) / 2f, pt = (h - ph) / 2f;
            using (var paper = new SolidBrush(Theme.Dark ? Color.FromArgb(0xE8, 0xE6, 0xE1) : Color.White))
            using (var pp = Theme.RoundedRect(Rectangle.Round(new RectangleF(pl, pt, pw, ph)), S(4)))
                g.FillPath(paper, pp);
            using (var ink = new SolidBrush(Color.FromArgb(0x55, 0x15, 0x18, 0x23)))
                for (int i = 0; i <= 4; i++)
                {
                    float y = pt + ph * (0.16f + i * 0.16f);
                    g.FillRectangle(ink, pl + pw * 0.12f, y, pw * ((i % 2 == 0 ? 0.88f : 0.62f) - 0.12f), S(3));
                }
            float m = S(10), L = S(20);
            float x1 = pl - m, y1 = pt - m, x2 = pl + pw + m, y2 = pt + ph + m;
            using var pen = new Pen(Color.White, S(3)) { StartCap = LineCap.Round, EndCap = LineCap.Round, LineJoin = LineJoin.Round };
            g.DrawLines(pen, new[] { new PointF(x1, y1 + L), new PointF(x1, y1), new PointF(x1 + L, y1) });
            g.DrawLines(pen, new[] { new PointF(x2 - L, y1), new PointF(x2, y1), new PointF(x2, y1 + L) });
            g.DrawLines(pen, new[] { new PointF(x1, y2 - L), new PointF(x1, y2), new PointF(x1 + L, y2) });
            g.DrawLines(pen, new[] { new PointF(x2 - L, y2), new PointF(x2, y2), new PointF(x2, y2 - L) });
        }
    }

    /// <summary>Pintasan "Buka berkas" (Android quick): wadah 56 dp putih bersudut 16, ikon 24 dp, label di bawah.</summary>
    public sealed class QuickOpen : PaintedControl
    {
        private readonly string _icon;
        private readonly Color _fg;
        public QuickOpen(string icon, Color fg, string label)
        {
            _icon = icon; _fg = fg; Text = label;
            Cursor = Cursors.Hand; TabStop = true;
            AccessibleName = "Buka berkas " + label; AccessibleRole = AccessibleRole.PushButton;
        }
        protected override bool IsInputKey(Keys k) => k is Keys.Enter or Keys.Space || base.IsInputKey(k);
        protected override void OnKeyDown(KeyEventArgs e)
        {
            if (e.KeyCode is Keys.Enter or Keys.Space) { e.SuppressKeyPress = true; OnClick(EventArgs.Empty); return; }
            base.OnKeyDown(e);
        }
        protected override void OnGotFocus(EventArgs e) { Invalidate(); base.OnGotFocus(e); }
        protected override void OnLostFocus(EventArgs e) { Invalidate(); base.OnLostFocus(e); }

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            if (Hot || Focused)
                using (var hp = Theme.RoundedRect(new Rectangle(S(4), 0, Width - S(9), Height - 1), S(14)))
                using (var hb = new SolidBrush(Theme.Mix(Theme.BG, Theme.TEXT, 0.05)))
                    g.FillPath(hb, hp);
            int box = S(56);
            var r = new Rectangle((Width - box) / 2, S(8), box, box);
            using (var path = Theme.RoundedRect(r, S(16)))
            using (var b = new SolidBrush(Theme.SURFACE))
                g.FillPath(b, path);
            int ic = S(24);
            DepupIcons.Draw(g, _icon, new RectangleF(r.X + (box - ic) / 2f, r.Y + (box - ic) / 2f, ic, ic), _fg);
            TextRenderer.DrawText(g, Text, Theme.FontLabel(9.75f, FontStyle.Bold), new Rectangle(0, r.Bottom + S(6), Width, S(20)),
                Theme.TEXT, TextFormatFlags.HorizontalCenter | TextFormatFlags.NoPrefix);
        }
    }

    /// <summary>
    /// Sampul kartu korsel (Android cover): wadah lembut SOFT dengan label pil di kiri atas. Tanpa pratinjau: ikon kategori
    /// di tengah. Dengan <see cref="Thumbnail"/>: halaman portrait tampil sebagai kertas yang muncul dari bawah wadah,
    /// halaman landscape (slide, lembar kerja, foto) dipaskan utuh.
    /// </summary>
    public sealed class CoverArt : PaintedControl
    {
        private readonly string _icon;
        private readonly Color _fg;
        private readonly string? _badge;
        private Image? _thumb;
        public CoverArt(string icon, Color fg, string? badge) { _icon = icon; _fg = fg; _badge = badge; TabStop = false; }

        /// <summary>Pratinjau halaman pertama (milik cache; tidak dibuang oleh kontrol ini).</summary>
        public Image? Thumbnail { get => _thumb; set { _thumb = value; Invalidate(); } }

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            var outer = new Rectangle(0, 0, Width - 1, Height - 1);
            using (var path = Theme.RoundedRect(outer, S(14)))
            {
                using (var b = new SolidBrush(Theme.SOFT))
                    g.FillPath(b, path);
                if (_thumb != null)
                {
                    var state = g.Save();
                    g.SetClip(path);
                    g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                    g.PixelOffsetMode = PixelOffsetMode.HighQuality;
                    RectangleF page;
                    if (_thumb.Height > _thumb.Width)
                    {
                        float pw = Width - S(36);
                        page = new RectangleF((Width - pw) / 2f, S(16), pw, pw * _thumb.Height / _thumb.Width);
                    }
                    else
                    {
                        float k = Math.Min((Width - S(24)) / (float)_thumb.Width, (Height - S(24)) / (float)_thumb.Height);
                        float pw = _thumb.Width * k, ph = _thumb.Height * k;
                        page = new RectangleF((Width - pw) / 2f, (Height - ph) / 2f + S(4), pw, ph);
                    }
                    using (var shadow = new SolidBrush(Color.FromArgb(Theme.Dark ? 70 : 22, 0, 0, 0)))
                        g.FillRectangle(shadow, page.X - 1, page.Y + 1, page.Width + 2, page.Height + 1);
                    g.DrawImage(_thumb, page);
                    using (var edge = new Pen(Color.FromArgb(Theme.Dark ? 60 : 40, 0, 0, 0)))
                        g.DrawRectangle(edge, page.X, page.Y, page.Width, page.Height);
                    g.Restore(state);
                }
            }
            if (_thumb == null)
            {
                int ic = S(28);
                DepupIcons.Draw(g, _icon, new RectangleF((Width - ic) / 2f, (Height - ic) / 2f, ic, ic), _fg);
            }
            if (!string.IsNullOrEmpty(_badge))
            {
                var f = Theme.FontLabel(8.5f, FontStyle.Bold);
                var sz = TextRenderer.MeasureText(_badge, f);
                var pr = new Rectangle(S(10), S(10), sz.Width + S(10), sz.Height + S(4));
                using (var pp = Theme.RoundedRect(pr, pr.Height / 2))
                using (var pb = new SolidBrush(Theme.SURFACE))
                    g.FillPath(pb, pp);
                TextRenderer.DrawText(g, _badge, f, pr, _fg, TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPrefix);
            }
        }
    }
}
