using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;
using DepupOfficeDesktop.Core;

namespace DepupOfficeDesktop.Controls
{
    public enum NoticeLevel { Info, Warning, Danger }

    /// <summary>
    /// Bilah pesan selebar jendela di bawah pita atau bilah alat, seperti bilah kuning di Office: ikon, teks, tombol aksi
    /// opsional, dan tombol tutup. Untuk hal yang perlu diketahui selama dokumen dibuka tetapi tidak perlu menghentikan
    /// pekerjaan, mis. isi berkas yang tidak ikut tersimpan. Tingginya menyesuaikan teks yang dibungkus.
    /// </summary>
    public sealed class NoticeBar : Panel
    {
        private readonly NoticeLevel _level;
        private readonly Label _text;
        private readonly FlowLayoutPanel _actions;
        private readonly IconButton? _close;
        private readonly ToolTip _tips = new() { ShowAlways = true };

        /// <summary>Dipanggil setelah pengguna menutup bilah dengan tombol ×.</summary>
        public event Action? Dismissed;

        public NoticeBar(string message, NoticeLevel level = NoticeLevel.Warning, bool closable = true)
        {
            _level = level;
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw | ControlStyles.UserPaint, true);
            Dock = DockStyle.Top;
            BackColor = Back;
            Padding = new Padding(S(46), 0, S(6), 1);
            AccessibleRole = AccessibleRole.Alert;
            AccessibleName = message;

            _text = new Label
            {
                Dock = DockStyle.Fill, Text = message, Font = Theme.FontBody(9.5f), ForeColor = Theme.TEXT, BackColor = Color.Transparent,
                TextAlign = ContentAlignment.MiddleLeft, UseMnemonic = false, AutoEllipsis = true, Padding = new Padding(0, S(2), S(8), S(2))
            };
            _actions = new FlowLayoutPanel
            {
                Dock = DockStyle.Right, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, WrapContents = false,
                BackColor = Color.Transparent, Padding = new Padding(0), Margin = new Padding(0)
            };
            Controls.Add(_text);
            Controls.Add(_actions);
            if (closable)
            {
                _close = new IconButton("close", Theme.MUTED, "Tutup pesan", 18) { Dock = DockStyle.Right, Width = S(40) };
                _tips.SetToolTip(_close, "Tutup pesan");
                _close.Click += (s, e) => { Visible = false; Dismissed?.Invoke(); };
                Controls.Add(_close);
            }
            Height = S(44);
        }

        private static int S(int v) => Theme.S(v);

        public string Message
        {
            get => _text.Text;
            set { _text.Text = value; AccessibleName = value; FitHeight(); }
        }

        /// <summary>Tombol teks di kanan pesan (mis. "Simpan salinan…").</summary>
        public Button AddAction(string label, Action onClick, bool primary = false)
        {
            var b = Theme.CreateButton(label, primary, primary ? Ink : Theme.TEXT, S(32));
            b.Margin = new Padding(S(4), (Height - S(32)) / 2, S(2), 0);
            b.Click += (s, e) => onClick();
            _actions.Controls.Add(b);
            FitHeight();
            return b;
        }

        private Color Back => _level switch { NoticeLevel.Info => Theme.BLUE_BG, NoticeLevel.Danger => Theme.ERROR_BG, _ => Theme.AMBER_BG };
        private Color Ink => _level switch { NoticeLevel.Info => Theme.ACCENT_LIGHT, NoticeLevel.Danger => Theme.RED, _ => Theme.AMBER };
        private string Icon => _level switch { NoticeLevel.Info => "info", NoticeLevel.Danger => "warning", _ => "warning" };

        protected override void OnResize(EventArgs e) { base.OnResize(e); FitHeight(); }

        /// <summary>Bungkus teks panjang menjadi beberapa baris alih-alih memotongnya.</summary>
        private void FitHeight()
        {
            int textWidth = ClientSize.Width - Padding.Horizontal - _actions.Width - (_close?.Width ?? 0) - S(10);
            if (textWidth < S(80)) return;
            int h = TextRenderer.MeasureText(_text.Text, _text.Font, new Size(textWidth, int.MaxValue),
                TextFormatFlags.WordBreak | TextFormatFlags.NoPrefix).Height;
            int want = Math.Max(S(44), h + S(18));
            if (Height != want) Height = want;
            foreach (Control c in _actions.Controls) c.Margin = new Padding(c.Margin.Left, Math.Max(0, (want - c.Height) / 2), c.Margin.Right, 0);
            _tips.SetToolTip(_text, h > S(40) * 2 ? _text.Text : null);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            var g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            int ic = S(20);
            DepupIcons.Draw(g, Icon, new RectangleF(S(16), (Height - ic) / 2f, ic, ic), Ink);
            using var line = new Pen(Theme.Mix(Back, Ink, 0.3));
            g.DrawLine(line, 0, Height - 1, Width, Height - 1);
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing) _tips.Dispose();
            base.Dispose(disposing);
        }
    }
}
