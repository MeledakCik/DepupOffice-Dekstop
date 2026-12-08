using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;
using DepupOfficeDesktop.Core;

namespace DepupOfficeDesktop.Controls
{
    /// <summary>
    /// Kapsul tombol ikon di bilah atas editor (Android navCapsule + capsuleBtn): pil SURFACE2 berisi ikon berlabel,
    /// mis. Urungkan · Ulangi · Opsi lain. Tombol yang tidak aktif meredup, bukan hilang (Android paintUndo).
    /// </summary>
    public sealed class NavCapsule : Control
    {
        private int S(int v) => Theme.S(v);

        public NavCapsule()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer
                     | ControlStyles.ResizeRedraw | ControlStyles.SupportsTransparentBackColor, true);
            BackColor = Color.Transparent;
            Height = S(42);
            Width = S(6);
            AccessibleRole = AccessibleRole.ToolBar;
        }

        /// <summary>Tambah tombol ikon; label dipakai pembaca layar dan tooltip.</summary>
        public IconButton Add(string icon, string label, Action<Control> onClick)
        {
            var b = new IconButton(icon, Theme.TEXT, label, 24) { Size = new Size(S(38), S(38)) };
            b.Click += (s, e) => { if (b.Enabled) onClick(b); };
            new ToolTip().SetToolTip(b, label);
            Controls.Add(b);
            Relayout();
            return b;
        }

        private void Relayout()
        {
            int x = S(3);
            foreach (Control c in Controls)
            {
                c.Location = new Point(x, (Height - c.Height) / 2);
                x += c.Width;
            }
            Width = x + S(3);
        }

        protected override void OnResize(EventArgs e) { base.OnResize(e); if (Controls.Count > 0) Relayout(); }

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            var r = new Rectangle(0, 0, Width - 1, Height - 1);
            using var path = Theme.RoundedRect(r, r.Height / 2);
            using (var b = new SolidBrush(Theme.SURFACE2)) g.FillPath(b, path);
            using (var p = new Pen(Theme.LINE)) g.DrawPath(p, path);
        }
    }

    /// <summary>
    /// Wadah kapsul berbingkai untuk kolom isian (Android: bilah rumus Sheet). Bingkai LINE 1px; cincin 2px berwarna
    /// <see cref="FocusColor"/> saat salah satu isinya fokus.
    /// </summary>
    public sealed class FieldCapsule : Panel
    {
        public Color FocusColor { get; set; } = Theme.ACCENT_LIGHT;
        public Color Fill { get; set; } = Theme.SURFACE;

        public FieldCapsule()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer
                     | ControlStyles.ResizeRedraw, true);
        }

        protected override void OnControlAdded(ControlEventArgs e)
        {
            base.OnControlAdded(e);
            e.Control!.Enter += (s, a) => Invalidate();
            e.Control.Leave += (s, a) => Invalidate();
        }

        protected override void OnPaintBackground(PaintEventArgs e)
        {
            // induk transparan (mis. grup di bilah alat): pakai warna latar pertama yang benar-benar terisi
            Color c = Theme.SURFACE;
            for (var p = Parent; p != null; p = p.Parent)
                if (p.BackColor.A == 255) { c = p.BackColor; break; }
            using (var bg = new SolidBrush(c)) e.Graphics.FillRectangle(bg, ClientRectangle);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            bool focus = ContainsFocus;
            var r = new Rectangle(1, 1, Width - 3, Height - 3);
            using var path = Theme.RoundedRect(r, r.Height / 2);
            using (var b = new SolidBrush(Fill)) g.FillPath(b, path);
            using (var p = new Pen(focus ? FocusColor : Theme.LINE, focus ? Math.Max(2f, 2f * Theme.Scale) : 1f)) g.DrawPath(p, path);
        }
    }
}
