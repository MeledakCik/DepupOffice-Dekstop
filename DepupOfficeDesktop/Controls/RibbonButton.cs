using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;
using DepupOfficeDesktop.Core;

namespace DepupOfficeDesktop.Controls
{
    /// <summary>
    /// Alat pita editor Sheet (Android SheetEditorActivity.tool): ikon dan/atau label pendek. Di dalam
    /// <see cref="RibbonGroup"/> tampil polos (pil saat disorot); berdiri sendiri tampil sebagai kapsul SURFACE bergaris LINE.
    /// Alat bertanda (<see cref="Checked"/>) memakai pil TEAL_SOFT/TEAL_BG dengan ikon &amp; teks TEAL. Nama alat selalu
    /// ada untuk pembaca layar dan tooltip.
    /// </summary>
    public sealed class RibbonButton : Control
    {
        private readonly string? _icon;
        private bool _checked, _hover, _down;
        private Color? _swatch;
        private readonly FontStyle _labelStyle;

        public RibbonButton(string? icon, string label, string description, FontStyle labelStyle = FontStyle.Bold)
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer
                     | ControlStyles.ResizeRedraw | ControlStyles.SupportsTransparentBackColor | ControlStyles.Selectable, true);
            BackColor = Color.Transparent;
            _icon = icon;
            _labelStyle = labelStyle;
            Text = label;
            Cursor = Cursors.Hand;
            TabStop = true;
            AccessibleName = description;
            AccessibleRole = AccessibleRole.PushButton;
            Margin = Padding.Empty;
            Font = Theme.FontLabel(9.5f, labelStyle);
            Size = GetPreferredSize(Size.Empty);
        }

        /// <summary>Di dalam kapsul kelompok (latar polos) atau kapsul sendiri.</summary>
        public bool Grouped { get; set; }

        public bool Checked
        {
            get => _checked;
            set { if (_checked == value) return; _checked = value; AccessibleRole = AccessibleRole.CheckButton; Invalidate(); }
        }

        /// <summary>Garis warna membulat di bawah label (tombol warna isi, seperti Excel). null = tidak ada.</summary>
        public Color? Swatch { get => _swatch; set { _swatch = value; Invalidate(); } }

        public override Size GetPreferredSize(Size proposedSize)
        {
            int h = Grouped ? Theme.S(34) : Theme.S(38);
            int w = 0;
            bool hasText = !string.IsNullOrEmpty(Text);
            if (_icon != null) w += Theme.S(20);
            if (hasText) w += TextRenderer.MeasureText(Text, Font, Size.Empty, TextFormatFlags.NoPadding | TextFormatFlags.NoPrefix).Width;
            if (_icon != null && hasText) w += Theme.S(6);
            w += Grouped ? Theme.S(16) : Theme.S(26);
            return new Size(Math.Max(w, Grouped ? Theme.S(38) : Theme.S(40)), h);
        }

        protected override void OnTextChanged(EventArgs e) { base.OnTextChanged(e); Size = GetPreferredSize(Size.Empty); Invalidate(); }

        protected override void OnMouseEnter(EventArgs e) { _hover = true; Invalidate(); base.OnMouseEnter(e); }
        protected override void OnMouseLeave(EventArgs e) { _hover = _down = false; Invalidate(); base.OnMouseLeave(e); }
        protected override void OnMouseDown(MouseEventArgs e) { if (e.Button == MouseButtons.Left) { _down = true; Invalidate(); } base.OnMouseDown(e); }
        protected override void OnMouseUp(MouseEventArgs e) { _down = false; Invalidate(); base.OnMouseUp(e); }
        protected override void OnGotFocus(EventArgs e) { Invalidate(); base.OnGotFocus(e); }
        protected override void OnLostFocus(EventArgs e) { Invalidate(); base.OnLostFocus(e); }
        protected override void OnEnabledChanged(EventArgs e) { Invalidate(); base.OnEnabledChanged(e); }

        protected override bool IsInputKey(Keys k) => k is Keys.Enter or Keys.Space || base.IsInputKey(k);
        protected override void OnKeyDown(KeyEventArgs e)
        {
            if (e.KeyCode is Keys.Enter or Keys.Space) { OnClick(EventArgs.Empty); e.Handled = true; }
            base.OnKeyDown(e);
        }

        public void PerformClick() => OnClick(EventArgs.Empty);

        /// <summary>Ikon perataan: empat garis membulat, panjang berselang, rata kiri/tengah/kanan (seperti format_align_*).</summary>
        private static void DrawAlign(Graphics g, string icon, RectangleF box, Color ink)
        {
            float w = box.Width, lw = Math.Max(1.6f, w / 11f);
            using var p = new Pen(ink, lw) { StartCap = LineCap.Round, EndCap = LineCap.Round };
            float[] lens = { 0.8f, 0.5f, 0.8f, 0.5f };
            for (int i = 0; i < 4; i++)
            {
                float y = box.Y + w * (0.22f + i * 0.19f);
                float len = w * lens[i];
                float x0 = icon switch
                {
                    "align_right" => box.X + w * 0.9f - len,
                    "align_center" => box.X + (w - len) / 2f,
                    _ => box.X + w * 0.1f
                };
                g.DrawLine(p, x0, y, x0 + len, y);
            }
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            var r = new Rectangle(0, 0, Width - 1, Height - 1);
            using var path = Theme.RoundedRect(r, r.Height / 2);
            if (Grouped)
            {
                Color? fill = _checked ? Theme.TEAL_BG : _down ? Theme.LINE : _hover ? Theme.SURFACE2 : null;
                if (fill is { } f) using (var b = new SolidBrush(f)) g.FillPath(b, path);
            }
            else
            {
                Color fill = _checked ? Theme.TEAL_BG : _down ? Theme.LINE : _hover ? Theme.SURFACE2 : Theme.SURFACE;
                using (var b = new SolidBrush(fill)) g.FillPath(b, path);
                using (var p = new Pen(_checked ? Theme.TEAL : Theme.LINE)) g.DrawPath(p, path);
            }
            if (Focused && ShowFocusCues)
                using (var fp = new Pen(Theme.ACCENT, 2f)) g.DrawPath(fp, path);

            Color ink = !Enabled ? Theme.MUTED : _checked ? Theme.TEAL : Theme.TEXT;
            bool hasText = !string.IsNullOrEmpty(Text);
            int icon = _icon != null ? Theme.S(20) : 0;
            int tw = hasText ? TextRenderer.MeasureText(Text, Font, Size.Empty, TextFormatFlags.NoPadding | TextFormatFlags.NoPrefix).Width : 0;
            int gap = icon > 0 && hasText ? Theme.S(6) : 0;
            int x = (Width - icon - gap - tw) / 2;
            int barH = _swatch.HasValue ? Theme.S(8) : 0;   // ruang garis warna di bawah label
            if (_icon != null && _icon.StartsWith("align_", StringComparison.Ordinal))
                DrawAlign(g, _icon, new RectangleF(x, (Height - icon - barH) / 2f, icon, icon), ink);
            else if (_icon != null)
                DepupIcons.Draw(g, _icon, new RectangleF(x, (Height - icon - barH) / 2f, icon, icon), ink);
            if (hasText)
            {
                var tr = new Rectangle(x + icon + gap, 0, tw + 2, Height - barH);
                TextRenderer.DrawText(g, Text, Font, tr, ink, TextFormatFlags.VerticalCenter | TextFormatFlags.Left | TextFormatFlags.NoPadding | TextFormatFlags.NoPrefix | TextFormatFlags.SingleLine);
            }
            if (_swatch is { } sw)
            {
                int bw = Theme.S(18), bh = Theme.S(4);
                var br = new Rectangle((Width - bw) / 2, Height - Theme.S(9), bw, bh);
                using var bp = Theme.RoundedRect(br, bh / 2);
                using (var b = new SolidBrush(sw)) g.FillPath(b, bp);
                using (var p = new Pen(Theme.LINE)) g.DrawPath(p, bp);
            }
        }
    }

    /// <summary>Kapsul kelompok alat pita (Android group()): SURFACE bergaris LINE, isi berjajar mendatar.</summary>
    public sealed class RibbonGroup : Control
    {
        public RibbonGroup()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer
                     | ControlStyles.ResizeRedraw | ControlStyles.SupportsTransparentBackColor, true);
            BackColor = Color.Transparent;
            AccessibleRole = AccessibleRole.Grouping;
            Height = Theme.S(40);
        }

        public RibbonButton Add(RibbonButton b)
        {
            b.Grouped = true;
            b.Size = b.GetPreferredSize(Size.Empty);
            Controls.Add(b);
            Relayout();
            b.Resize += (s, e) => Relayout();
            return b;
        }

        private void Relayout()
        {
            int x = Theme.S(3);
            foreach (Control c in Controls)
            {
                c.Location = new Point(x, (Height - c.Height) / 2);
                x += c.Width;
            }
            Width = x + Theme.S(3);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            var r = new Rectangle(0, 0, Width - 1, Height - 1);
            using var path = Theme.RoundedRect(r, r.Height / 2);
            using (var b = new SolidBrush(Theme.SURFACE)) g.FillPath(b, path);
            using (var p = new Pen(Theme.LINE)) g.DrawPath(p, path);
        }
    }
}
