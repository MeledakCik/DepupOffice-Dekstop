using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Linq;
using System.Windows.Forms;
using DepupOfficeDesktop.Core;

namespace DepupOfficeDesktop.Controls
{
    /// <summary>Aplikasi editor: menentukan warna aksen pita (sama dengan warna jenis berkas di Android & beranda).</summary>
    public enum OfficeApp { Word, Excel, PowerPoint }

    /// <summary>Warna tiap editor: Word = biru batu (DOC), Excel = hijau sage (XLS), PowerPoint = amber (tile beranda).</summary>
    public static class OfficeColors
    {
        public static Color Accent(OfficeApp a) => a switch { OfficeApp.Excel => Theme.TEAL, OfficeApp.PowerPoint => Theme.AMBER, _ => Theme.SKY };
        public static Color AccentBg(OfficeApp a) => a switch { OfficeApp.Excel => Theme.TEAL_BG, OfficeApp.PowerPoint => Theme.AMBER_BG, _ => Theme.SKY_BG };
        public static string Letter(OfficeApp a) => a switch { OfficeApp.Excel => "X", OfficeApp.PowerPoint => "P", _ => "W" };
    }

    public enum OfficeButtonKind { Large, Small, Icon }

    /// <summary>
    /// Tombol pita gaya Microsoft Office: <see cref="OfficeButtonKind.Large"/> (ikon 32 di atas label),
    /// <see cref="OfficeButtonKind.Small"/> (ikon 16 + label satu baris), <see cref="OfficeButtonKind.Icon"/> (ikon saja).
    /// Status tertekan (<see cref="Checked"/>) memakai wadah lembut warna aksen editor. Nama aksesibel = tooltip.
    /// </summary>
    public sealed class OfficeButton : Control
    {
        private string? _glyph;
        private bool _checked, _hover, _down, _compact;
        private Color? _swatch;

        public OfficeButton(string? glyph, string label, string description, OfficeButtonKind kind = OfficeButtonKind.Small)
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer
                     | ControlStyles.ResizeRedraw | ControlStyles.SupportsTransparentBackColor, true);
            // seperti Office: mengeklik pita tidak memindahkan fokus/pilihan dari dokumen
            SetStyle(ControlStyles.Selectable, false);
            BackColor = Color.Transparent;
            _glyph = string.IsNullOrEmpty(glyph) ? null : glyph;
            Kind = kind;
            Text = label;
            Cursor = Cursors.Hand;
            TabStop = false;
            AccessibleName = description;
            AccessibleRole = AccessibleRole.PushButton;
            Margin = Padding.Empty;
            Font = Theme.FontBody(kind == OfficeButtonKind.Large ? 8.75f : 9f);
            Size = GetPreferredSize(Size.Empty);
        }

        public OfficeButtonKind Kind { get; }
        /// <summary>Ikon tombol; bisa diganti (mis. tombol warna mengikuti alat yang sedang dipakai). Lebar tombol tidak berubah.</summary>
        public string? Glyph
        {
            get => _glyph;
            set { var g = string.IsNullOrEmpty(value) ? null : value; if (g == _glyph) return; _glyph = g; Invalidate(); }
        }

        /// <summary>Warna aksen untuk status tertekan (diisi oleh pita).</summary>
        public Color Accent { get; set; } = Theme.ACCENT;

        /// <summary>Tampilkan panah kecil ▾ (tombol membuka menu).</summary>
        public bool DropDown { get; set; }

        /// <summary>Gaya huruf label (B/I/U/S digambar sebagai huruf dengan gaya ini).</summary>
        public FontStyle GlyphStyle { get; set; } = FontStyle.Bold;

        public bool Checked
        {
            get => _checked;
            set { if (_checked == value) return; _checked = value; AccessibleRole = AccessibleRole.CheckButton; Invalidate(); }
        }

        /// <summary>Garis warna di bawah ikon (Warna teks, Stabilo, Warna isi) seperti di Office. null = tidak ada.</summary>
        public Color? Swatch { get => _swatch; set { _swatch = value; Invalidate(); } }

        /// <summary>Mode ringkas (jendela sempit): tombol kecil menyembunyikan labelnya.</summary>
        public bool Compact
        {
            get => _compact;
            set { if (_compact == value) return; _compact = value; Size = GetPreferredSize(Size.Empty); Invalidate(); }
        }

        private bool ShowsLabel => !string.IsNullOrEmpty(Text) && Kind != OfficeButtonKind.Icon && !(_compact && Kind == OfficeButtonKind.Small && _glyph != null);

        private static readonly TextFormatFlags TF = TextFormatFlags.NoPadding | TextFormatFlags.NoPrefix;

        public override Size GetPreferredSize(Size proposedSize)
        {
            int S(int v) => Theme.S(v);
            int arrow = DropDown ? S(11) : 0;
            if (Kind == OfficeButtonKind.Large)
            {
                int tw = 0;
                foreach (var line in (Text ?? "").Split('\n'))
                    tw = Math.Max(tw, TextRenderer.MeasureText(line, Font, Size.Empty, TF).Width);
                if (_compact) tw = 0;
                return new Size(Math.Max(S(46), tw + S(14)), S(68));
            }
            int h = S(26);
            int w = S(5) + (_glyph != null ? S(18) : 0);
            if (ShowsLabel) w += (_glyph != null ? S(5) : 0) + TextRenderer.MeasureText(Text, Font, Size.Empty, TF).Width;
            w += S(5) + arrow;
            return new Size(Math.Max(w, S(28)), h);
        }

        protected override void OnTextChanged(EventArgs e) { base.OnTextChanged(e); Size = GetPreferredSize(Size.Empty); Invalidate(); }
        protected override void OnMouseEnter(EventArgs e) { _hover = true; Invalidate(); base.OnMouseEnter(e); }
        protected override void OnMouseLeave(EventArgs e) { _hover = _down = false; Invalidate(); base.OnMouseLeave(e); }
        protected override void OnMouseDown(MouseEventArgs e) { if (e.Button == MouseButtons.Left) { _down = true; Invalidate(); } base.OnMouseDown(e); }
        protected override void OnMouseUp(MouseEventArgs e) { _down = false; Invalidate(); base.OnMouseUp(e); }
        protected override void OnEnabledChanged(EventArgs e) { Invalidate(); base.OnEnabledChanged(e); }
        protected override void OnGotFocus(EventArgs e) { Invalidate(); base.OnGotFocus(e); }
        protected override void OnLostFocus(EventArgs e) { Invalidate(); base.OnLostFocus(e); }
        protected override bool IsInputKey(Keys k) => k is Keys.Enter or Keys.Space || base.IsInputKey(k);
        protected override void OnKeyDown(KeyEventArgs e)
        {
            if (e.KeyCode is Keys.Enter or Keys.Space) { OnClick(EventArgs.Empty); e.Handled = true; }
            base.OnKeyDown(e);
        }

        public void PerformClick() { if (Enabled) OnClick(EventArgs.Empty); }

        protected override void OnPaint(PaintEventArgs e)
        {
            int S(int v) => Theme.S(v);
            var g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            var r = new Rectangle(0, 0, Width - 1, Height - 1);
            using (var path = Theme.RoundedRect(r, S(5)))
            {
                Color? fill = !Enabled ? null : _checked ? Theme.Tint(Accent) : _down ? Theme.SURFACE3 : _hover ? Theme.SURFACE2 : null;
                if (fill is { } f) using (var b = new SolidBrush(f)) g.FillPath(b, path);
                if (_checked && Enabled) using (var p = new Pen(Theme.Mix(Theme.Tint(Accent), Accent, 0.45))) g.DrawPath(p, path);
                if (Focused && ShowFocusCues) using (var fp = new Pen(Accent, 2f)) g.DrawPath(fp, path);
            }

            Color ink = !Enabled ? Theme.Mix(Theme.MUTED, Theme.SURFACE, 0.35) : _checked ? Theme.OnDark(Accent) : Theme.TEXT;
            Color glyphInk = !Enabled ? ink : _checked ? ink : Theme.TEXT;
            int swatchH = _swatch.HasValue ? S(4) : 0;

            if (Kind == OfficeButtonKind.Large)
            {
                int icon = S(30);
                var ib = new RectangleF((Width - icon) / 2f, S(5), icon, icon - swatchH);
                OfficeGlyphs.Draw(g, _glyph, ib, glyphInk, Accent, GlyphStyle, Enabled);
                DrawSwatch(g, new Rectangle((Width - icon) / 2, S(5) + icon - swatchH + S(1), icon, swatchH));
                if (!_compact)
                {
                    var lines = (Text ?? "").Split('\n');
                    int y = S(39);
                    for (int i = 0; i < lines.Length; i++)
                    {
                        string t = lines[i] + (DropDown && i == lines.Length - 1 ? " ▾" : "");
                        TextRenderer.DrawText(g, t, Font, new Rectangle(0, y, Width, S(15)), ink, TF | TextFormatFlags.HorizontalCenter | TextFormatFlags.SingleLine);
                        y += S(14);
                    }
                }
                return;
            }

            int x = S(5);
            if (_glyph != null)
            {
                int ic = S(18);
                var ib = new RectangleF(x, (Height - ic) / 2f - (swatchH > 0 ? S(2) : 0), ic, ic - (swatchH > 0 ? S(2) : 0));
                OfficeGlyphs.Draw(g, _glyph, ib, glyphInk, Accent, GlyphStyle, Enabled);
                DrawSwatch(g, new Rectangle(x, (int)ib.Bottom + S(1), ic, swatchH));
                x += ic + S(5);
            }
            if (ShowsLabel)
            {
                var tr = new Rectangle(x, 0, Width - x, Height);
                TextRenderer.DrawText(g, Text, Font, tr, ink, TF | TextFormatFlags.VerticalCenter | TextFormatFlags.Left | TextFormatFlags.SingleLine);
            }
            if (DropDown)
            {
                int ax = Width - S(10), ay = Height / 2;
                using var p = new Pen(ink, Math.Max(1.2f, S(1) * 1.3f)) { StartCap = LineCap.Round, EndCap = LineCap.Round, LineJoin = LineJoin.Round };
                g.DrawLines(p, new[] { new PointF(ax - S(3), ay - S(1)), new PointF(ax, ay + S(2)), new PointF(ax + S(3), ay - S(1)) });
            }
        }

        private void DrawSwatch(Graphics g, Rectangle r)
        {
            if (_swatch is not { } sw || r.Height <= 0) return;
            using (var b = new SolidBrush(sw)) g.FillRectangle(b, r);
            if (sw.GetBrightness() > 0.92f) using (var p = new Pen(Theme.LINE_STRONG)) g.DrawRectangle(p, r);
        }
    }

    /// <summary>
    /// Ikon pita: memakai ikon DepUp (sama dengan Android) bila tersedia, selain itu glif Office yang digambar vektor
    /// (huruf B/I/U/S, perataan, daftar, indentasi, tabel, bentuk, kotak teks, dst.).
    /// </summary>
    public static class OfficeGlyphs
    {
        /// <summary>Glif pita sebagai gambar (ikon menu).</summary>
        public static Bitmap Render(string name, int size, Color ink, Color accent)
        {
            var bmp = new Bitmap(Math.Max(1, size), Math.Max(1, size), System.Drawing.Imaging.PixelFormat.Format32bppArgb);
            using var g = Graphics.FromImage(bmp);
            g.Clear(Color.Transparent);
            g.SmoothingMode = SmoothingMode.AntiAlias;
            Draw(g, name, new RectangleF(1, 1, size - 2, size - 2), ink, accent);
            return bmp;
        }

        public static void Draw(Graphics g, string? name, RectangleF box, Color ink, Color accent, FontStyle letterStyle = FontStyle.Bold, bool enabled = true)
        {
            if (string.IsNullOrEmpty(name) || box.Width <= 0 || box.Height <= 0) return;
            float s = Math.Min(box.Width, box.Height);
            var b = new RectangleF(box.X + (box.Width - s) / 2f, box.Y + (box.Height - s) / 2f, s, s);
            float lw = Math.Max(1.25f, s / 12f);
            Color acc = enabled ? Theme.OnDark(accent) : ink;
            using var pen = new Pen(ink, lw) { StartCap = LineCap.Round, EndCap = LineCap.Round, LineJoin = LineJoin.Round };
            using var accPen = new Pen(acc, lw) { StartCap = LineCap.Round, EndCap = LineCap.Round, LineJoin = LineJoin.Round };
            using var inkBr = new SolidBrush(ink);
            using var accBr = new SolidBrush(acc);
            PointF P(float fx, float fy) => new(b.X + s * fx, b.Y + s * fy);
            void L(Pen p, float x1, float y1, float x2, float y2) => g.DrawLine(p, P(x1, y1), P(x2, y2));
            RectangleF R(float x, float y, float w, float h) => new(b.X + s * x, b.Y + s * y, s * w, s * h);
            void Letter(string t, FontStyle st, Color c, float size = 0.78f, float dy = 0)
            {
                using var f = new Font("Segoe UI", Math.Max(6f, s * size), st, GraphicsUnit.Pixel);
                var sz = g.MeasureString(t, f, PointF.Empty, StringFormat.GenericTypographic);
                using var br = new SolidBrush(c);
                var hint = g.TextRenderingHint;
                g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.AntiAliasGridFit;
                g.DrawString(t, f, br, b.X + (s - sz.Width) / 2f, b.Y + (s - sz.Height) / 2f + s * dy, StringFormat.GenericTypographic);
                g.TextRenderingHint = hint;
            }
            void Lines(float[] xs0, float[] xs1, float y0 = 0.2f, float step = 0.2f)
            {
                for (int i = 0; i < xs0.Length; i++) L(pen, xs0[i], y0 + i * step, xs1[i], y0 + i * step);
            }

            switch (name)
            {
                case "bold": Letter("B", FontStyle.Bold, ink); return;
                case "italic": Letter("I", FontStyle.Bold | FontStyle.Italic, ink); return;
                case "underline": Letter("U", FontStyle.Bold, ink, 0.7f, -0.06f); L(pen, 0.22f, 0.9f, 0.78f, 0.9f); return;
                case "strike": Letter("S", FontStyle.Bold, ink); L(accPen, 0.12f, 0.52f, 0.88f, 0.52f); return;
                case "superscript": Letter("x", FontStyle.Regular, ink, 0.7f, 0.08f); using (var f = new Font("Segoe UI", s * 0.42f, FontStyle.Bold, GraphicsUnit.Pixel)) g.DrawString("2", f, accBr, P(0.62f, -0.04f)); return;
                case "subscript": Letter("x", FontStyle.Regular, ink, 0.7f, -0.08f); using (var f = new Font("Segoe UI", s * 0.42f, FontStyle.Bold, GraphicsUnit.Pixel)) g.DrawString("2", f, accBr, P(0.62f, 0.48f)); return;
                case "case": Letter("Aa", FontStyle.Regular, ink, 0.62f); return;
                case "sum": Letter("Σ", FontStyle.Bold, ink, 0.86f); return;
                case "fx": Letter("fx", FontStyle.Italic | FontStyle.Bold, ink, 0.66f); return;
                case "currency": Letter("Rp", FontStyle.Bold, ink, 0.56f); return;
                case "percent": Letter("%", FontStyle.Bold, ink, 0.78f); return;
                case "thousands": Letter("000", FontStyle.Bold, ink, 0.44f); return;
                case "dec_inc":
                case "dec_dec":
                    {
                        // ".0 → .00" (tambah) / ".00 → .0" (kurangi) dengan panah aksen, seperti tombol desimal Excel
                        bool inc = name == "dec_inc";
                        using var f = new Font("Segoe UI", Math.Max(5f, s * 0.36f), FontStyle.Bold, GraphicsUnit.Pixel);
                        var hint = g.TextRenderingHint;
                        g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.AntiAliasGridFit;
                        g.DrawString(inc ? ".0" : ".00", f, inkBr, P(0.3f, 0.02f), StringFormat.GenericTypographic);
                        g.DrawString(inc ? ".00" : ".0", f, inkBr, P(0.3f, 0.5f), StringFormat.GenericTypographic);
                        g.TextRenderingHint = hint;
                        L(accPen, 0.14f, 0.24f, 0.14f, 0.78f);
                        L(accPen, 0.04f, 0.66f, 0.14f, 0.8f);
                        L(accPen, 0.24f, 0.66f, 0.14f, 0.8f);
                        return;
                    }
                case "font_color":
                    Letter("A", FontStyle.Bold, ink, 0.78f, -0.04f); return;
                case "font_grow": Letter("A", FontStyle.Regular, ink, 0.74f, 0.04f); L(pen, 0.74f, 0.22f, 0.86f, 0.1f); L(pen, 0.86f, 0.1f, 0.98f, 0.22f); return;
                case "font_shrink": Letter("A", FontStyle.Regular, ink, 0.6f, 0.08f); L(pen, 0.74f, 0.1f, 0.86f, 0.22f); L(pen, 0.86f, 0.22f, 0.98f, 0.1f); return;
                case "align_left": Lines(new[] { 0.12f, 0.12f, 0.12f, 0.12f }, new[] { 0.88f, 0.6f, 0.88f, 0.6f }); return;
                case "align_center": Lines(new[] { 0.12f, 0.26f, 0.12f, 0.26f }, new[] { 0.88f, 0.74f, 0.88f, 0.74f }); return;
                case "align_right": Lines(new[] { 0.12f, 0.4f, 0.12f, 0.4f }, new[] { 0.88f, 0.88f, 0.88f, 0.88f }); return;
                case "align_justify": Lines(new[] { 0.12f, 0.12f, 0.12f, 0.12f }, new[] { 0.88f, 0.88f, 0.88f, 0.88f }); return;
                case "list_bullet":
                    for (int i = 0; i < 3; i++) { g.FillEllipse(accBr, R(0.1f, 0.18f + i * 0.28f, 0.14f, 0.14f)); L(pen, 0.36f, 0.25f + i * 0.28f, 0.9f, 0.25f + i * 0.28f); }
                    return;
                case "list_number":
                    using (var f = new Font("Segoe UI", s * 0.3f, FontStyle.Bold, GraphicsUnit.Pixel))
                        for (int i = 0; i < 3; i++) { g.DrawString((i + 1).ToString(), f, accBr, P(0.04f, 0.08f + i * 0.28f)); L(pen, 0.36f, 0.25f + i * 0.28f, 0.9f, 0.25f + i * 0.28f); }
                    return;
                case "indent_inc":
                case "indent_dec":
                    L(pen, 0.12f, 0.14f, 0.88f, 0.14f); L(pen, 0.46f, 0.38f, 0.88f, 0.38f); L(pen, 0.46f, 0.62f, 0.88f, 0.62f); L(pen, 0.12f, 0.86f, 0.88f, 0.86f);
                    if (name == "indent_inc") { L(accPen, 0.1f, 0.36f, 0.28f, 0.5f); L(accPen, 0.28f, 0.5f, 0.1f, 0.64f); }
                    else { L(accPen, 0.3f, 0.36f, 0.12f, 0.5f); L(accPen, 0.12f, 0.5f, 0.3f, 0.64f); }
                    return;
                case "line_spacing":
                    L(pen, 0.44f, 0.2f, 0.9f, 0.2f); L(pen, 0.44f, 0.4f, 0.9f, 0.4f); L(pen, 0.44f, 0.6f, 0.9f, 0.6f); L(pen, 0.44f, 0.8f, 0.9f, 0.8f);
                    L(accPen, 0.2f, 0.12f, 0.2f, 0.88f); L(accPen, 0.1f, 0.24f, 0.2f, 0.12f); L(accPen, 0.2f, 0.12f, 0.3f, 0.24f);
                    L(accPen, 0.1f, 0.76f, 0.2f, 0.88f); L(accPen, 0.2f, 0.88f, 0.3f, 0.76f);
                    return;
                case "highlight":
                    using (var gp = new GraphicsPath())
                    {
                        gp.AddPolygon(new[] { P(0.56f, 0.1f), P(0.86f, 0.4f), P(0.5f, 0.76f), P(0.2f, 0.46f) });
                        g.DrawPath(pen, gp);
                        L(pen, 0.2f, 0.46f, 0.12f, 0.74f); L(pen, 0.12f, 0.74f, 0.3f, 0.78f); L(pen, 0.3f, 0.78f, 0.5f, 0.76f);
                    }
                    return;
                case "fill":
                    using (var gp = new GraphicsPath())
                    {
                        gp.AddPolygon(new[] { P(0.42f, 0.12f), P(0.78f, 0.48f), P(0.46f, 0.8f), P(0.1f, 0.44f) });
                        g.DrawPath(pen, gp);
                        g.FillEllipse(accBr, R(0.74f, 0.56f, 0.18f, 0.24f));
                    }
                    return;
                case "border":
                    g.DrawRectangle(pen, R(0.12f, 0.12f, 0.76f, 0.76f).X, R(0.12f, 0.12f, 0.76f, 0.76f).Y, s * 0.76f, s * 0.76f);
                    using (var dp = new Pen(ink, lw * 0.7f) { DashStyle = DashStyle.Dot }) { g.DrawLine(dp, P(0.5f, 0.12f), P(0.5f, 0.88f)); g.DrawLine(dp, P(0.12f, 0.5f), P(0.88f, 0.5f)); }
                    return;
                case "table":
                    {
                        var rr = R(0.1f, 0.14f, 0.8f, 0.72f);
                        g.FillRectangle(accBr, rr.X, rr.Y, rr.Width, rr.Height * 0.28f);
                        g.DrawRectangle(pen, rr.X, rr.Y, rr.Width, rr.Height);
                        L(pen, 0.1f, 0.5f, 0.9f, 0.5f); L(pen, 0.1f, 0.68f, 0.9f, 0.68f); L(pen, 0.37f, 0.34f, 0.37f, 0.86f); L(pen, 0.63f, 0.34f, 0.63f, 0.86f);
                        return;
                    }
                case "shape":
                    g.FillEllipse(accBr, R(0.44f, 0.1f, 0.46f, 0.46f));
                    g.DrawRectangle(pen, R(0.1f, 0.42f, 0.44f, 0.44f).X, R(0.1f, 0.42f, 0.44f, 0.44f).Y, s * 0.44f, s * 0.44f);
                    return;
                case "textbox":
                    {
                        var rr = R(0.08f, 0.16f, 0.84f, 0.68f);
                        using var dp = new Pen(ink, lw * 0.8f) { DashStyle = DashStyle.Dash };
                        g.DrawRectangle(dp, rr.X, rr.Y, rr.Width, rr.Height);
                        Letter("A", FontStyle.Bold, acc, 0.5f);
                        return;
                    }
                case "header_footer":
                    {
                        // halaman dengan pita aksen di atas & bawah (header dan footer), dua baris teks di tengah
                        var rr = R(0.18f, 0.06f, 0.64f, 0.88f);
                        g.DrawRectangle(pen, rr.X, rr.Y, rr.Width, rr.Height);
                        g.FillRectangle(accBr, R(0.28f, 0.15f, 0.44f, 0.1f));
                        g.FillRectangle(accBr, R(0.28f, 0.75f, 0.44f, 0.1f));
                        L(pen, 0.3f, 0.42f, 0.7f, 0.42f); L(pen, 0.3f, 0.58f, 0.6f, 0.58f);
                        return;
                    }
                case "page_break":
                    g.DrawRectangle(pen, R(0.2f, 0.04f, 0.6f, 0.3f).X, R(0.2f, 0.04f, 0.6f, 0.3f).Y, s * 0.6f, s * 0.3f);
                    g.DrawRectangle(pen, R(0.2f, 0.66f, 0.6f, 0.3f).X, R(0.2f, 0.66f, 0.6f, 0.3f).Y, s * 0.6f, s * 0.3f);
                    using (var dp = new Pen(acc, lw) { DashStyle = DashStyle.Dash }) g.DrawLine(dp, P(0.04f, 0.5f), P(0.96f, 0.5f));
                    return;
                case "page_setup":
                case "page":
                    {
                        var rr = R(0.2f, 0.08f, 0.6f, 0.84f);
                        g.DrawRectangle(pen, rr.X, rr.Y, rr.Width, rr.Height);
                        if (name == "page_setup") using (var dp = new Pen(acc, lw * 0.8f) { DashStyle = DashStyle.Dot }) g.DrawRectangle(dp, R(0.3f, 0.2f, 0.4f, 0.6f).X, R(0.3f, 0.2f, 0.4f, 0.6f).Y, s * 0.4f, s * 0.6f);
                        return;
                    }
                case "orientation":
                    g.DrawRectangle(pen, R(0.08f, 0.1f, 0.44f, 0.6f).X, R(0.08f, 0.1f, 0.44f, 0.6f).Y, s * 0.44f, s * 0.6f);
                    g.DrawRectangle(accPen, R(0.36f, 0.5f, 0.56f, 0.4f).X, R(0.36f, 0.5f, 0.56f, 0.4f).Y, s * 0.56f, s * 0.4f);
                    return;
                case "margins":
                    {
                        var rr = R(0.16f, 0.08f, 0.68f, 0.84f);
                        g.DrawRectangle(pen, rr.X, rr.Y, rr.Width, rr.Height);
                        using var dp = new Pen(acc, lw * 0.8f);
                        L(dp, 0.16f, 0.24f, 0.84f, 0.24f); L(dp, 0.16f, 0.76f, 0.84f, 0.76f); L(dp, 0.3f, 0.08f, 0.3f, 0.92f); L(dp, 0.7f, 0.08f, 0.7f, 0.92f);
                        return;
                    }
                case "slide_new":
                case "slide":
                    {
                        var rr = R(0.06f, 0.18f, 0.74f, 0.54f);
                        g.DrawRectangle(pen, rr.X, rr.Y, rr.Width, rr.Height);
                        L(pen, 0.18f, 0.36f, 0.6f, 0.36f); L(pen, 0.18f, 0.52f, 0.5f, 0.52f);
                        if (name == "slide_new") { g.FillEllipse(accBr, R(0.56f, 0.52f, 0.42f, 0.42f)); using var wp = new Pen(Theme.ReadableOn(acc), lw); L(wp, 0.77f, 0.62f, 0.77f, 0.84f); L(wp, 0.66f, 0.73f, 0.88f, 0.73f); }
                        return;
                    }
                case "layout":
                    g.DrawRectangle(pen, R(0.08f, 0.14f, 0.84f, 0.72f).X, R(0.08f, 0.14f, 0.84f, 0.72f).Y, s * 0.84f, s * 0.72f);
                    g.FillRectangle(accBr, R(0.16f, 0.22f, 0.68f, 0.14f));
                    g.DrawRectangle(pen, R(0.16f, 0.44f, 0.3f, 0.34f).X, R(0.16f, 0.44f, 0.3f, 0.34f).Y, s * 0.3f, s * 0.34f);
                    g.DrawRectangle(pen, R(0.54f, 0.44f, 0.3f, 0.34f).X, R(0.54f, 0.44f, 0.3f, 0.34f).Y, s * 0.3f, s * 0.34f);
                    return;
                case "duplicate":
                    g.DrawRectangle(pen, R(0.08f, 0.08f, 0.56f, 0.56f).X, R(0.08f, 0.08f, 0.56f, 0.56f).Y, s * 0.56f, s * 0.56f);
                    g.FillRectangle(accBr, R(0.36f, 0.36f, 0.56f, 0.56f));
                    return;
                case "theme":
                    g.FillEllipse(accBr, R(0.1f, 0.1f, 0.42f, 0.42f));
                    using (var b2 = new SolidBrush(Theme.Mix(acc, ink, 0.5))) g.FillEllipse(b2, R(0.48f, 0.1f, 0.42f, 0.42f));
                    g.DrawEllipse(pen, R(0.29f, 0.46f, 0.42f, 0.42f));
                    return;
                case "background":
                    g.FillRectangle(accBr, R(0.08f, 0.14f, 0.84f, 0.72f));
                    using (var wp = new Pen(Theme.ReadableOn(acc), lw)) { L(wp, 0.2f, 0.74f, 0.42f, 0.46f); L(wp, 0.42f, 0.46f, 0.58f, 0.64f); L(wp, 0.58f, 0.64f, 0.8f, 0.4f); }
                    return;
                case "outline":
                    using (var op = new Pen(acc, lw * 1.4f)) g.DrawRectangle(op, R(0.14f, 0.14f, 0.72f, 0.72f).X, R(0.14f, 0.14f, 0.72f, 0.72f).Y, s * 0.72f, s * 0.72f);
                    return;
                case "arrange":
                    g.FillRectangle(accBr, R(0.36f, 0.36f, 0.52f, 0.52f));
                    using (var sb = new SolidBrush(Theme.SURFACE)) g.FillRectangle(sb, R(0.1f, 0.1f, 0.52f, 0.52f));
                    g.DrawRectangle(pen, R(0.1f, 0.1f, 0.52f, 0.52f).X, R(0.1f, 0.1f, 0.52f, 0.52f).Y, s * 0.52f, s * 0.52f);
                    return;
                case "sort_asc":
                case "sort_desc":
                    {
                        // A di atas Z (naik) atau Z di atas A (turun), panah aksen ke bawah, seperti tombol urut Excel
                        bool asc = name == "sort_asc";
                        using var f = new Font("Segoe UI", Math.Max(5f, s * 0.4f), FontStyle.Bold, GraphicsUnit.Pixel);
                        var hint = g.TextRenderingHint;
                        g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.AntiAliasGridFit;
                        g.DrawString(asc ? "A" : "Z", f, inkBr, P(0.06f, -0.02f), StringFormat.GenericTypographic);
                        g.DrawString(asc ? "Z" : "A", f, inkBr, P(0.06f, 0.5f), StringFormat.GenericTypographic);
                        g.TextRenderingHint = hint;
                        L(accPen, 0.74f, 0.12f, 0.74f, 0.86f); L(accPen, 0.74f, 0.86f, 0.6f, 0.72f); L(accPen, 0.74f, 0.86f, 0.88f, 0.72f);
                        return;
                    }
                case "filter":
                    g.DrawPolygon(accPen, new[] { P(0.12f, 0.16f), P(0.88f, 0.16f), P(0.58f, 0.52f), P(0.58f, 0.86f), P(0.42f, 0.76f), P(0.42f, 0.52f) });
                    return;
                case "chevron_down":
                    L(pen, 0.22f, 0.38f, 0.5f, 0.66f); L(pen, 0.5f, 0.66f, 0.78f, 0.38f);
                    return;
                case "freeze":
                    {
                        // kisi dengan baris atas & kolom kiri beku (garis aksen tebal di batasnya)
                        var rr = R(0.1f, 0.1f, 0.8f, 0.8f);
                        g.DrawRectangle(pen, rr.X, rr.Y, rr.Width, rr.Height);
                        L(pen, 0.1f, 0.62f, 0.9f, 0.62f); L(pen, 0.64f, 0.1f, 0.64f, 0.9f);
                        using var thick = new Pen(acc, lw * 1.6f) { StartCap = LineCap.Round, EndCap = LineCap.Round };
                        L(thick, 0.1f, 0.36f, 0.9f, 0.36f); L(thick, 0.36f, 0.1f, 0.36f, 0.9f);
                        return;
                    }
                case "wrap_text":
                    // baris atas penuh; baris kedua membelok turun lalu kembali ke kiri (panah aksen), baris ketiga pendek
                    L(pen, 0.12f, 0.2f, 0.88f, 0.2f);
                    L(accPen, 0.12f, 0.46f, 0.72f, 0.46f);
                    g.DrawArc(accPen, R(0.58f, 0.46f, 0.28f, 0.3f), -90, 180);
                    L(accPen, 0.72f, 0.76f, 0.5f, 0.76f); L(accPen, 0.5f, 0.76f, 0.59f, 0.67f); L(accPen, 0.5f, 0.76f, 0.59f, 0.85f);
                    L(pen, 0.12f, 0.76f, 0.34f, 0.76f);
                    return;
                case "valign_top":
                    L(pen, 0.14f, 0.14f, 0.86f, 0.14f);
                    L(accPen, 0.5f, 0.86f, 0.5f, 0.3f); L(accPen, 0.5f, 0.3f, 0.34f, 0.46f); L(accPen, 0.5f, 0.3f, 0.66f, 0.46f);
                    return;
                case "valign_middle":
                    L(pen, 0.14f, 0.5f, 0.86f, 0.5f);
                    L(accPen, 0.5f, 0.06f, 0.5f, 0.36f); L(accPen, 0.5f, 0.36f, 0.38f, 0.24f); L(accPen, 0.5f, 0.36f, 0.62f, 0.24f);
                    L(accPen, 0.5f, 0.94f, 0.5f, 0.64f); L(accPen, 0.5f, 0.64f, 0.38f, 0.76f); L(accPen, 0.5f, 0.64f, 0.62f, 0.76f);
                    return;
                case "valign_bottom":
                    L(pen, 0.14f, 0.86f, 0.86f, 0.86f);
                    L(accPen, 0.5f, 0.14f, 0.5f, 0.7f); L(accPen, 0.5f, 0.7f, 0.34f, 0.54f); L(accPen, 0.5f, 0.7f, 0.66f, 0.54f);
                    return;
                case "row_height":
                    L(pen, 0.1f, 0.2f, 0.9f, 0.2f); L(pen, 0.1f, 0.8f, 0.9f, 0.8f);
                    L(accPen, 0.5f, 0.3f, 0.5f, 0.7f); L(accPen, 0.5f, 0.3f, 0.4f, 0.4f); L(accPen, 0.5f, 0.3f, 0.6f, 0.4f); L(accPen, 0.5f, 0.7f, 0.4f, 0.6f); L(accPen, 0.5f, 0.7f, 0.6f, 0.6f);
                    return;
                case "row_add":
                case "row_del":
                    g.DrawRectangle(pen, R(0.06f, 0.1f, 0.6f, 0.8f).X, R(0.06f, 0.1f, 0.6f, 0.8f).Y, s * 0.6f, s * 0.8f);
                    L(pen, 0.06f, 0.37f, 0.66f, 0.37f); L(pen, 0.06f, 0.63f, 0.66f, 0.63f);
                    L(accPen, 0.68f, 0.5f, 0.96f, 0.5f); if (name == "row_add") L(accPen, 0.82f, 0.36f, 0.82f, 0.64f);
                    return;
                case "col_add":
                case "col_del":
                    g.DrawRectangle(pen, R(0.1f, 0.06f, 0.8f, 0.6f).X, R(0.1f, 0.06f, 0.8f, 0.6f).Y, s * 0.8f, s * 0.6f);
                    L(pen, 0.37f, 0.06f, 0.37f, 0.66f); L(pen, 0.63f, 0.06f, 0.63f, 0.66f);
                    L(accPen, 0.36f, 0.84f, 0.64f, 0.84f); if (name == "col_add") L(accPen, 0.5f, 0.7f, 0.5f, 0.98f);
                    return;
                case "col_width":
                    L(pen, 0.2f, 0.1f, 0.2f, 0.9f); L(pen, 0.8f, 0.1f, 0.8f, 0.9f);
                    L(accPen, 0.3f, 0.5f, 0.7f, 0.5f); L(accPen, 0.3f, 0.5f, 0.4f, 0.4f); L(accPen, 0.3f, 0.5f, 0.4f, 0.6f); L(accPen, 0.7f, 0.5f, 0.6f, 0.4f); L(accPen, 0.7f, 0.5f, 0.6f, 0.6f);
                    return;
                case "autofit":
                    L(pen, 0.12f, 0.1f, 0.12f, 0.9f); L(pen, 0.88f, 0.1f, 0.88f, 0.9f);
                    Letter("ab", FontStyle.Bold, acc, 0.42f);
                    return;
                case "find":
                    if (DepupIcons.Has("search")) { DepupIcons.Draw(g, "search", b, ink); return; }
                    break;
                case "replace":
                    Letter("ab", FontStyle.Regular, ink, 0.4f, -0.2f);
                    L(accPen, 0.2f, 0.62f, 0.8f, 0.62f); L(accPen, 0.8f, 0.62f, 0.66f, 0.5f); L(accPen, 0.8f, 0.62f, 0.66f, 0.74f);
                    return;
                case "preview":
                    g.DrawEllipse(pen, R(0.08f, 0.28f, 0.84f, 0.44f));
                    g.FillEllipse(accBr, R(0.38f, 0.38f, 0.24f, 0.24f));
                    return;
                case "save":
                    {
                        var rr = R(0.12f, 0.12f, 0.76f, 0.76f);
                        using (var gp = Theme.RoundedRect(Rectangle.Round(rr), (int)(s * 0.08f))) g.DrawPath(pen, gp);
                        g.DrawRectangle(pen, R(0.3f, 0.12f, 0.4f, 0.24f).X, R(0.3f, 0.12f, 0.4f, 0.24f).Y, s * 0.4f, s * 0.24f);
                        g.FillRectangle(accBr, R(0.28f, 0.54f, 0.44f, 0.24f));
                        return;
                    }
                case "save_as":
                    {
                        var rr = R(0.08f, 0.12f, 0.66f, 0.66f);
                        g.DrawRectangle(pen, rr.X, rr.Y, rr.Width, rr.Height);
                        g.DrawRectangle(pen, R(0.22f, 0.12f, 0.34f, 0.2f).X, R(0.22f, 0.12f, 0.34f, 0.2f).Y, s * 0.34f, s * 0.2f);
                        L(accPen, 0.6f, 0.9f, 0.92f, 0.58f); L(accPen, 0.56f, 0.94f, 0.6f, 0.9f);
                        return;
                    }
                case "slideshow":
                case "play_from":
                    g.DrawRectangle(pen, R(0.06f, 0.14f, 0.88f, 0.6f).X, R(0.06f, 0.14f, 0.88f, 0.6f).Y, s * 0.88f, s * 0.6f);
                    L(pen, 0.5f, 0.74f, 0.5f, 0.9f); L(pen, 0.32f, 0.9f, 0.68f, 0.9f);
                    using (var gp = new GraphicsPath()) { gp.AddPolygon(new[] { P(0.42f, 0.28f), P(0.64f, 0.44f), P(0.42f, 0.6f) }); g.FillPath(accBr, gp); }
                    return;
                case "zoom_100":
                    {
                        // ukuran asli: bingkai berisi "1:1" (kotak bersilang dulu terbaca seperti "tutup" / gambar rusak)
                        var fr = R(0.06f, 0.2f, 0.88f, 0.6f);
                        using (var gp = Theme.RoundedRect(Rectangle.Round(fr), (int)(s * 0.1f))) g.DrawPath(pen, gp);
                        Letter("1:1", FontStyle.Bold, acc, 0.34f);
                        return;
                    }
                case "ruler":
                    g.DrawRectangle(pen, R(0.06f, 0.32f, 0.88f, 0.36f).X, R(0.06f, 0.32f, 0.88f, 0.36f).Y, s * 0.88f, s * 0.36f);
                    for (int i = 1; i < 6; i++) L(pen, 0.06f + i * 0.147f, 0.32f, 0.06f + i * 0.147f, i % 2 == 0 ? 0.52f : 0.44f);
                    return;
                case "word_count":
                    Letter("123", FontStyle.Bold, ink, 0.4f);
                    L(accPen, 0.14f, 0.78f, 0.86f, 0.78f);
                    return;
            }
            // ikon DepUp Android (undo, redo, image, sign, merge, print, pdf, …)
            var alias = name switch { "find" => "search", "paste" => "paste", "picture" => "image", _ => name };
            if (DepupIcons.Has(alias)) DepupIcons.Draw(g, alias, b, ink);
            else Letter(name.Length <= 2 ? name : name[..1].ToUpperInvariant(), letterStyle, ink, 0.7f);
        }
    }

    /// <summary>Kelompok pita: kolom tombol besar / tumpukan baris tombol kecil, keterangan di bawah, garis pemisah di kanan.</summary>
    public sealed class OfficeRibbonGroup : Control
    {
        private readonly List<(Control? Large, Control[][]? Rows)> _cols = new();

        public OfficeRibbonGroup(string caption)
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw | ControlStyles.SupportsTransparentBackColor, true);
            BackColor = Color.Transparent;
            Text = caption;
            AccessibleName = caption;
            AccessibleRole = AccessibleRole.Grouping;
            Margin = Padding.Empty;
            Font = Theme.FontBody(8.25f);
        }

        public Color Accent { get; set; } = Theme.ACCENT;

        public OfficeRibbonGroup Large(OfficeButton b)
        {
            b.Accent = Accent;
            Controls.Add(b);
            _cols.Add((b, null));
            return this;
        }

        /// <summary>Kolom berisi 1–3 baris kontrol kecil (combo, tombol kecil, tombol ikon).</summary>
        public OfficeRibbonGroup Rows(params Control[][] rows)
        {
            foreach (var row in rows)
                foreach (var c in row)
                {
                    if (c is OfficeButton ob) ob.Accent = Accent;
                    Controls.Add(c);
                }
            _cols.Add((null, rows));
            return this;
        }

        /// <summary>Kolom tombol kecil bertumpuk satu per baris (maks. 3 per kolom; sisanya ke kolom berikut).</summary>
        public OfficeRibbonGroup Stack(params Control[] items)
        {
            for (int i = 0; i < items.Length; i += 3)
                Rows(items.Skip(i).Take(3).Select(c => new[] { c }).ToArray());
            return this;
        }

        public IEnumerable<OfficeButton> Buttons => Controls.OfType<OfficeButton>();

        private int ContentH => Theme.S(68);
        private int CaptionH => Theme.S(18);

        public void DoLayout()
        {
            int S(int v) => Theme.S(v);
            int x = S(6), top = S(4), ch = ContentH;
            foreach (var (large, rows) in _cols)
            {
                if (large != null)
                {
                    var sz = large.GetPreferredSize(Size.Empty);
                    large.SetBounds(x, top, sz.Width, ch);
                    x += sz.Width + S(2);
                    continue;
                }
                int n = rows!.Length;
                int rowH = S(26);
                int gap = n <= 1 ? 0 : Math.Max(0, (ch - n * rowH) / (n - 1));
                if (n == 2) gap = Math.Min(gap, S(8));
                int y0 = top + (ch - (n * rowH + (n - 1) * gap)) / 2;
                int colW = 0;
                for (int i = 0; i < n; i++)
                {
                    int rx = x;
                    foreach (var c in rows[i])
                    {

                        var sz = c is OfficeButton ob ? ob.GetPreferredSize(Size.Empty) : c.Size;
                        int h = c is ComboBox ? c.Height : Math.Min(rowH, sz.Height);
                        c.SetBounds(rx, y0 + i * (rowH + gap) + (rowH - h) / 2, sz.Width, h);
                        rx += sz.Width + (c is ComboBox ? S(4) : S(1));
                    }
                    colW = Math.Max(colW, rx - x);
                }
                x += colW + S(4);
            }
            int capW = TextRenderer.MeasureText(Text, Font).Width + S(16);
            int w = Math.Max(x + S(6), capW);
            // kolom di tengah bila keterangan lebih lebar dari isi
            if (capW > x + S(6))
            {
                int shift = (capW - x - S(6)) / 2;
                foreach (Control c in Controls) c.Left += shift;
            }
            Size = new Size(w, top + ch + CaptionH + S(2));
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            var cap = new Rectangle(0, Height - CaptionH - Theme.S(2), Width - Theme.S(1), CaptionH);
            TextRenderer.DrawText(g, Text, Font, cap, Theme.MUTED, TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPrefix | TextFormatFlags.EndEllipsis);
            using var p = new Pen(Theme.LINE);
            g.DrawLine(p, Width - 1, Theme.S(8), Width - 1, Height - Theme.S(8));
        }
    }

    /// <summary>Isi satu tab pita: kelompok berjajar dari kiri. Saat terlalu sempit, label tombol kecil disembunyikan.</summary>
    public sealed class OfficeRibbonPage : Panel
    {
        private readonly List<OfficeRibbonGroup> _groups = new();
        public Color Accent { get; set; } = Theme.ACCENT;

        public OfficeRibbonPage()
        {
            DoubleBuffered = true;
            BackColor = Theme.SURFACE;
            AccessibleRole = AccessibleRole.ToolBar;
        }

        public OfficeRibbonGroup Group(string caption)
        {
            var g = new OfficeRibbonGroup(caption) { Accent = Accent };
            _groups.Add(g);
            Controls.Add(g);
            return g;
        }

        public IEnumerable<OfficeButton> Buttons => _groups.SelectMany(g => g.Buttons);

        public void DoLayout()
        {
            if (_groups.Count == 0) return;
            SuspendLayout();
            foreach (var b in Buttons) b.Compact = false;
            foreach (var g in _groups) g.DoLayout();
            int need = _groups.Sum(g => g.Width) + Theme.S(8);
            if (Width > 0 && need > Width)
            {
                foreach (var b in Buttons.Where(b => b.Kind == OfficeButtonKind.Small)) b.Compact = true;
                foreach (var g in _groups) g.DoLayout();
                need = _groups.Sum(g => g.Width) + Theme.S(8);
                if (need > Width)
                {
                    foreach (var b in Buttons.Where(b => b.Kind == OfficeButtonKind.Large)) b.Compact = true;
                    foreach (var g in _groups) g.DoLayout();
                }
            }
            int x = Theme.S(4);
            foreach (var g in _groups) { g.Location = new Point(x, 0); x += g.Width; }
            ResumeLayout(false);
        }

        protected override void OnResize(EventArgs eventargs) { base.OnResize(eventargs); DoLayout(); }

        public int PreferredRibbonHeight => _groups.Count == 0 ? Theme.S(92) : _groups.Max(g => g.Height);
    }

    /// <summary>
    /// Pita Office: deretan tab (tab "File" berwarna aksen membuka menu berkas) + kartu isi tab. Isi tiap tab dibangun
    /// sekali oleh <c>build</c> lalu disimpan; <see cref="Rebuild"/> membangun ulang tab aktif (mis. label yang berubah).
    /// </summary>
    public sealed class OfficeRibbon : Panel
    {
        private readonly string[] _tabs;
        private readonly Action<int, OfficeRibbonPage> _build;
        private readonly Dictionary<int, OfficeRibbonPage> _pages = new();
        private readonly Panel _card;
        private readonly TabStrip _strip;
        private int _sel;

        public OfficeApp App { get; }
        public Color Accent => OfficeColors.Accent(App);

        /// <summary>Dipanggil saat tab "File" diklik (anchor = tab File).</summary>
        public event Action<Control>? FileMenuRequested;
        public event Action<int>? TabChanged;

        public OfficeRibbon(OfficeApp app, string[] tabs, Action<int, OfficeRibbonPage> build)
        {
            App = app;
            _tabs = tabs;
            _build = build;
            Dock = DockStyle.Top;
            BackColor = Theme.BG;
            DoubleBuffered = true;
            Padding = new Padding(Theme.S(8), 0, Theme.S(8), Theme.S(6));
            AccessibleName = "Pita";
            _card = new Panel { Dock = DockStyle.Fill, BackColor = Theme.SURFACE, Padding = new Padding(Theme.S(2), Theme.S(2), Theme.S(2), 0) };
            _card.Paint += (s, e) =>
            {
                using var p = new Pen(Theme.LINE);
                e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
                using var path = Theme.RoundedRect(new Rectangle(0, 0, _card.Width - 1, _card.Height - 1), Theme.S(10));
                e.Graphics.DrawPath(p, path);
            };
            _card.Resize += (s, e) => RoundCard();
            _strip = new TabStrip(this) { Dock = DockStyle.Top, Height = Theme.S(34) };
            Controls.Add(_card);
            Controls.Add(_strip);
            Height = _strip.Height + Theme.S(98) + Padding.Bottom;
            ShowPage(0);
        }

        private void RoundCard()
        {
            if (_card.Width <= 0 || _card.Height <= 0) return;
            using var path = Theme.RoundedRect(new Rectangle(0, 0, _card.Width, _card.Height), Theme.S(10));
            _card.Region?.Dispose();
            _card.Region = new Region(path);
        }

        public IReadOnlyList<string> Tabs => _tabs;

        public int SelectedIndex
        {
            get => _sel;
            set { if (value < 0 || value >= _tabs.Length) return; ShowPage(value); }
        }

        /// <summary>Isi tab aktif.</summary>
        public OfficeRibbonPage Body => _pages[_sel];

        /// <summary>Bangun ulang isi tab aktif.</summary>
        public void Rebuild()
        {
            if (_pages.Remove(_sel, out var old)) { _card.Controls.Remove(old); old.Dispose(); }
            ShowPage(_sel, force: true);
        }

        /// <summary>Buang semua tab kecuali yang aktif (dibangun ulang saat dibuka lagi).</summary>
        public void InvalidateOtherPages()
        {
            foreach (var k in _pages.Keys.Where(k => k != _sel).ToList())
            {
                var p = _pages[k];
                _pages.Remove(k);
                p.Dispose();
            }
        }

        private void ShowPage(int i, bool force = false)
        {
            if (i == _sel && !force && _pages.ContainsKey(i) && _card.Controls.Contains(_pages[i])) return;
            if (!_pages.TryGetValue(i, out var page))
            {
                page = new OfficeRibbonPage { Dock = DockStyle.Fill, Accent = Accent, AccessibleName = _tabs[i] };
                page.SuspendLayout();
                _build(i, page);
                page.ResumeLayout(false);
                _pages[i] = page;
            }
            _card.SuspendLayout();
            foreach (Control c in _card.Controls.Cast<Control>().ToList()) if (c != page) _card.Controls.Remove(c);
            if (!_card.Controls.Contains(page)) _card.Controls.Add(page);
            _card.ResumeLayout(true);
            page.DoLayout();
            bool changed = _sel != i;
            _sel = i;
            _strip.Invalidate();
            if (changed) TabChanged?.Invoke(i);
        }

        /// <summary>Deretan tab: "File" (isi aksen) lalu tab biasa; tab terpilih bergaris bawah aksen seperti Office 365.</summary>
        private sealed class TabStrip : Control
        {
            private readonly OfficeRibbon _r;
            private int _hover = -2;
            private readonly List<Rectangle> _rects = new();
            private Rectangle _fileRect;

            public TabStrip(OfficeRibbon r)
            {
                _r = r;
                SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
                BackColor = Theme.BG;
                Font = Theme.FontLabel(9.5f);
                Cursor = Cursors.Hand;
                AccessibleRole = AccessibleRole.PageTabList;
                AccessibleName = "Tab pita";
            }

            private void Measure()
            {
                _rects.Clear();
                int x = Theme.S(2), h = Height - Theme.S(6), y = Theme.S(3);
                int fw = TextRenderer.MeasureText("File", Font).Width + Theme.S(22);
                _fileRect = new Rectangle(x, y, fw, h);
                x += fw + Theme.S(6);
                foreach (var t in _r._tabs)
                {
                    int w = TextRenderer.MeasureText(t, Theme.FontLabel(9.5f, FontStyle.Bold)).Width + Theme.S(22);
                    _rects.Add(new Rectangle(x, y, w, h));
                    x += w + Theme.S(2);
                }
            }

            private int HitTest(Point p)
            {
                Measure();
                if (_fileRect.Contains(p)) return -1;
                for (int i = 0; i < _rects.Count; i++) if (_rects[i].Contains(p)) return i;
                return -2;
            }

            protected override void OnMouseMove(MouseEventArgs e) { int h = HitTest(e.Location); if (h != _hover) { _hover = h; Invalidate(); } base.OnMouseMove(e); }
            protected override void OnMouseLeave(EventArgs e) { _hover = -2; Invalidate(); base.OnMouseLeave(e); }
            protected override void OnMouseClick(MouseEventArgs e)
            {
                base.OnMouseClick(e);
                if (e.Button != MouseButtons.Left) return;
                int h = HitTest(e.Location);
                if (h == -1) _r.FileMenuRequested?.Invoke(this);
                else if (h >= 0) _r.SelectedIndex = h;
            }

            /// <summary>Titik di bawah tab File (untuk menu berkas).</summary>
            public Point FileMenuPoint { get { Measure(); return new Point(_fileRect.Left, _fileRect.Bottom + Theme.S(2)); } }

            protected override void OnPaint(PaintEventArgs e)
            {
                Measure();
                var g = e.Graphics;
                g.SmoothingMode = SmoothingMode.AntiAlias;
                Color acc = _r.Accent;
                // File: pil berisi aksen
                using (var path = Theme.RoundedRect(_fileRect, Theme.S(6)))
                using (var b = new SolidBrush(_hover == -1 ? Theme.Mix(acc, Theme.TEXT, 0.18) : acc))
                    g.FillPath(b, path);
                TextRenderer.DrawText(g, "File", Theme.FontLabel(9.5f, FontStyle.Bold), _fileRect, Theme.ReadableOn(acc),
                    TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPrefix);
                for (int i = 0; i < _rects.Count; i++)
                {
                    var rc = _rects[i];
                    bool sel = i == _r._sel;
                    if (_hover == i && !sel)
                        using (var path = Theme.RoundedRect(rc, Theme.S(6)))
                        using (var b = new SolidBrush(Theme.SURFACE2)) g.FillPath(b, path);
                    var f = Theme.FontLabel(9.5f, sel ? FontStyle.Bold : FontStyle.Regular);
                    TextRenderer.DrawText(g, _r._tabs[i], f, rc, sel ? Theme.OnDark(acc) : Theme.TEXT,
                        TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPrefix);
                    if (sel)
                    {
                        int bw = Math.Max(Theme.S(16), rc.Width - Theme.S(26)), bh = Theme.S(3);
                        var bar = new Rectangle(rc.X + (rc.Width - bw) / 2, rc.Bottom - bh, bw, bh);
                        using var bp = Theme.RoundedRect(bar, 1);
                        using var bb = new SolidBrush(acc);
                        g.FillPath(bb, bp);
                    }
                }
            }
        }

        /// <summary>Tampilkan menu berkas di bawah tab File.</summary>
        public void ShowFileMenu(ContextMenuStrip menu)
        {
            menu.Closed += (s, e) => BeginInvoke(new Action(menu.Dispose));
            menu.Show(_strip, _strip.FileMenuPoint);
        }
    }

    /// <summary>
    /// Bilah judul editor: Kembali · lencana aplikasi (W/X/P) · akses cepat (Simpan, Urungkan, Ulangi) · judul dokumen ·
    /// tombol aksi di kanan. Latar halaman BG seperti bilah atas Android.
    /// </summary>
    public sealed class OfficeHeader : Panel
    {
        private readonly FlowLayoutPanel _quick, _right;
        private readonly Panel _titleHost;
        private readonly ToolTip _tips = new();
        public OfficeApp App { get; }

        public OfficeHeader(OfficeApp app, Control title, Action back)
        {
            int S(int v) => Theme.S(v);
            App = app;
            Dock = DockStyle.Top;
            Height = S(52);
            BackColor = Theme.BG;
            Padding = new Padding(S(8), S(8), S(12), S(6));

            var backBtn = new OfficeButton("back", "", "Kembali", OfficeButtonKind.Icon) { Dock = DockStyle.Left, Width = S(36), Accent = OfficeColors.Accent(app) };
            backBtn.Click += (s, e) => back();
            _tips.SetToolTip(backBtn, "Kembali");
            var badge = new AppBadge(app) { Dock = DockStyle.Left, Width = S(40) };
            _quick = new FlowLayoutPanel { Dock = DockStyle.Left, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, WrapContents = false, BackColor = Theme.BG, Padding = new Padding(S(2), S(5), S(8), 0) };
            _right = new FlowLayoutPanel { Dock = DockStyle.Right, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, WrapContents = false, BackColor = Theme.BG, Padding = Padding.Empty };
            _titleHost = new Panel { Dock = DockStyle.Fill, BackColor = Theme.BG, Padding = new Padding(S(8), 0, S(8), 0) };
            _titleHost.Controls.Add(title);
            title.BackColor = Theme.BG;
            _titleHost.Resize += (s, e) => PlaceTitle(title);
            title.SizeChanged += (s, e) => PlaceTitle(title);
            Controls.Add(_titleHost);
            Controls.Add(_right);
            Controls.Add(_quick);
            Controls.Add(badge);
            Controls.Add(backBtn);
            Paint += (s, e) => { };
        }

        private void PlaceTitle(Control title)
        {
            int h = title is TextBox tb ? tb.PreferredHeight : title.PreferredSize.Height;
            int w = title is Label { AutoSize: true } ? Math.Min(title.PreferredSize.Width, _titleHost.ClientSize.Width - _titleHost.Padding.Horizontal) : _titleHost.ClientSize.Width - _titleHost.Padding.Horizontal;
            if (title is Label l) { l.AutoSize = false; l.AutoEllipsis = true; w = _titleHost.ClientSize.Width - _titleHost.Padding.Horizontal; }
            title.SetBounds(_titleHost.Padding.Left, Math.Max(0, (_titleHost.ClientSize.Height - h) / 2), Math.Max(10, w), h);
        }

        /// <summary>Tombol ikon akses cepat (Simpan / Urungkan / Ulangi) di samping lencana.</summary>
        public OfficeButton AddQuick(string glyph, string tip, Action act)
        {
            var b = new OfficeButton(glyph, "", tip, OfficeButtonKind.Icon) { Accent = OfficeColors.Accent(App), Margin = new Padding(0, 0, Theme.S(2), 0) };
            b.Size = new Size(Theme.S(32), Theme.S(30));
            b.Click += (s, e) => act();
            _tips.SetToolTip(b, tip);
            _quick.Controls.Add(b);
            return b;
        }

        /// <summary>Tombol aksi di kanan. <paramref name="primary"/> = isi warna aksen editor.</summary>
        public Button AddAction(string text, string tip, bool primary, Action act)
        {
            Color acc = OfficeColors.Accent(App);
            var b = Theme.CreateButton(text, primary, acc, Theme.S(36));
            if (!primary) { b.BackColor = Theme.SURFACE; b.ForeColor = Theme.TEXT; }
            b.Margin = new Padding(Theme.S(6), 0, 0, 0);
            b.AccessibleName = tip;
            b.Click += (s, e) => act();
            _tips.SetToolTip(b, tip);
            _right.Controls.Add(b);
            return b;
        }

        public void AddRight(Control c) { c.Margin = new Padding(Theme.S(6), 0, 0, 0); _right.Controls.Add(c); }

        private sealed class AppBadge : Control
        {
            private readonly OfficeApp _app;
            public AppBadge(OfficeApp app)
            {
                _app = app;
                SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
                BackColor = Theme.BG;
                AccessibleName = app switch { OfficeApp.Excel => "Excel", OfficeApp.PowerPoint => "PowerPoint", _ => "Word" };
            }

            protected override void OnPaint(PaintEventArgs e)
            {
                var g = e.Graphics;
                g.SmoothingMode = SmoothingMode.AntiAlias;
                int sz = Theme.S(28);
                var r = new Rectangle((Width - sz) / 2, (Height - sz) / 2, sz, sz);
                // ikon jenis dokumen Depup (bukan huruf W/X/P milik Microsoft) di wadah warna aplikasi
                Color acc = OfficeColors.Accent(_app);
                using (var path = Theme.RoundedRect(r, Theme.S(8)))
                using (var b = new SolidBrush(acc)) g.FillPath(b, path);
                string icon = _app switch { OfficeApp.Excel => "sheet", OfficeApp.PowerPoint => "slides", _ => "doc" };
                int ic = Theme.S(18);
                DepupIcons.Draw(g, icon, new RectangleF(r.X + (sz - ic) / 2f, r.Y + (sz - ic) / 2f, ic, ic), Theme.ReadableOn(acc));
            }
        }
    }

    /// <summary>
    /// Bilah status Office: teks di kiri, keterangan tambahan di kanan, dan (opsional) zoom: − [penggeser] + 100%.
    /// </summary>
    public sealed class OfficeStatusBar : Panel
    {
        private readonly Label _left, _right;
        private readonly FlowLayoutPanel _zoomBox;
        private readonly ZoomSlider _slider;
        private readonly Label _pct;

        /// <summary>Dipicu saat pengguna mengubah zoom (persen).</summary>
        public event Action<int>? ZoomChanged;

        public OfficeStatusBar(OfficeApp app, bool zoom, int min = 50, int max = 250)
        {
            int S(int v) => Theme.S(v);
            Dock = DockStyle.Bottom;
            Height = S(30);
            BackColor = Theme.SURFACE;
            Padding = new Padding(S(14), 0, S(10), 0);
            _left = new Label { Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleLeft, Font = Theme.FontBody(9f), ForeColor = Theme.MUTED, UseMnemonic = false, AutoEllipsis = true, BackColor = Theme.SURFACE };
            _right = new Label { Dock = DockStyle.Right, AutoSize = false, TextAlign = ContentAlignment.MiddleRight, Font = Theme.FontBody(9f), ForeColor = Theme.MUTED, UseMnemonic = false, BackColor = Theme.SURFACE, Padding = new Padding(0, 0, S(10), 0) };
            _zoomBox = new FlowLayoutPanel { Dock = DockStyle.Right, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, WrapContents = false, BackColor = Theme.SURFACE, Padding = new Padding(0, S(2), 0, 0), Visible = zoom };
            var minus = new OfficeButton("minus", "", "Perkecil", OfficeButtonKind.Icon) { Accent = OfficeColors.Accent(app), Size = new Size(S(24), S(24)) };
            var plus = new OfficeButton("plus", "", "Perbesar", OfficeButtonKind.Icon) { Accent = OfficeColors.Accent(app), Size = new Size(S(24), S(24)) };
            _slider = new ZoomSlider(min, max, OfficeColors.Accent(app)) { Size = new Size(S(120), S(24)), Margin = new Padding(S(2), 0, S(2), 0) };
            _pct = new Label { AutoSize = false, Size = new Size(S(48), S(24)), TextAlign = ContentAlignment.MiddleRight, Font = Theme.FontBody(9f), ForeColor = Theme.TEXT, Text = "100%", BackColor = Theme.SURFACE, Cursor = Cursors.Hand };
            minus.Click += (s, e) => Step(-10);
            plus.Click += (s, e) => Step(10);
            _pct.Click += (s, e) => SetZoom(100, true);
            _slider.ValueChanged += v => SetZoom(v, true);
            _zoomBox.Controls.AddRange(new Control[] { minus, _slider, plus, _pct });
            Controls.Add(_left);
            Controls.Add(_right);
            Controls.Add(_zoomBox);
            Paint += (s, e) => { using var p = new Pen(Theme.LINE); e.Graphics.DrawLine(p, 0, 0, Width, 0); };
        }

        public string LeftText { get => _left.Text; set => _left.Text = value; }
        public string RightText
        {
            get => _right.Text;
            set { _right.Text = value; _right.Width = string.IsNullOrEmpty(value) ? 0 : TextRenderer.MeasureText(value, _right.Font).Width + Theme.S(16); }
        }
        public Label LeftLabel => _left;
        public Label RightLabel => _right;

        public int Zoom => _slider.Value;

        private void Step(int d)
        {
            int v = _slider.Value;
            int next = d > 0 ? (v / 10 + 1) * 10 : ((v + 9) / 10 - 1) * 10;
            SetZoom(next, true);
        }

        /// <summary>Atur zoom yang ditampilkan; <paramref name="notify"/> = pengguna yang mengubah.</summary>
        public void SetZoom(int pct, bool notify = false)
        {
            pct = Math.Clamp(pct, _slider.Min, _slider.Max);
            _slider.SetValue(pct);
            _pct.Text = pct + "%";
            if (notify) ZoomChanged?.Invoke(pct);
        }

        private sealed class ZoomSlider : Control
        {
            public int Min { get; }
            public int Max { get; }
            public int Value { get; private set; } = 100;
            private readonly Color _accent;
            private bool _drag;
            public event Action<int>? ValueChanged;

            public ZoomSlider(int min, int max, Color accent)
            {
                Min = min; Max = max; _accent = accent;
                SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
                BackColor = Theme.SURFACE;
                Cursor = Cursors.Hand;
                AccessibleRole = AccessibleRole.Slider;
                AccessibleName = "Zoom";
            }

            public void SetValue(int v) { Value = Math.Clamp(v, Min, Max); AccessibleDescription = Value + "%"; Invalidate(); }

            // 100% selalu di tengah (seperti Office): kiri Min..100, kanan 100..Max
            private float XOf(int v)
            {
                float l = Theme.S(6), r = Width - Theme.S(6), mid = (l + r) / 2f;
                return v <= 100 ? l + (mid - l) * (v - Min) / Math.Max(1f, 100 - Min) : mid + (r - mid) * (v - 100) / Math.Max(1f, Max - 100);
            }

            private int ValueAt(float x)
            {
                float l = Theme.S(6), r = Width - Theme.S(6), mid = (l + r) / 2f;
                float v = x <= mid ? Min + (100 - Min) * (x - l) / Math.Max(1f, mid - l) : 100 + (Max - 100) * (x - mid) / Math.Max(1f, r - mid);
                int iv = (int)Math.Round(v);
                if (Math.Abs(iv - 100) <= 4) iv = 100;   // magnet di 100%
                return Math.Clamp(iv, Min, Max);
            }

            protected override void OnMouseDown(MouseEventArgs e) { _drag = true; Apply(e.X); base.OnMouseDown(e); }
            protected override void OnMouseMove(MouseEventArgs e) { if (_drag) Apply(e.X); base.OnMouseMove(e); }
            protected override void OnMouseUp(MouseEventArgs e) { _drag = false; base.OnMouseUp(e); }
            private void Apply(float x) { int v = ValueAt(x); if (v == Value) return; SetValue(v); ValueChanged?.Invoke(v); }

            protected override void OnPaint(PaintEventArgs e)
            {
                var g = e.Graphics;
                g.SmoothingMode = SmoothingMode.AntiAlias;
                float cy = Height / 2f;
                using (var p = new Pen(Theme.LINE_STRONG, Math.Max(1f, Theme.S(1)))) g.DrawLine(p, Theme.S(6), cy, Width - Theme.S(6), cy);
                float mx = XOf(100);
                using (var p = new Pen(Theme.LINE_STRONG, 1f)) g.DrawLine(p, mx, cy - Theme.S(5), mx, cy + Theme.S(5));
                float x = XOf(Value), rr = Theme.S(5);
                using (var b = new SolidBrush(Theme.OnDark(_accent))) g.FillEllipse(b, x - rr, cy - rr, rr * 2, rr * 2);
            }
        }
    }
}
