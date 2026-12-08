using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Linq;
using System.Media;
using System.Windows.Forms;
using DepupOfficeDesktop.Core;

namespace DepupOfficeDesktop.Forms
{
    /// <summary>Jenis pesan <see cref="Msg"/>: menentukan ikon, warna, dan bunyi.</summary>
    internal enum MsgKind { Info, Success, Warning, Error, Question }

    /// <summary>
    /// Kotak pesan bergaya Depup Office, pengganti MessageBox bawaan Windows: ikut tema terang/gelap, ikon vektor berwarna,
    /// tombol berbahasa Indonesia, jalur berkas panjang tetap terbungkus rapi, pesan panjang bisa digulir, dan Ctrl+C
    /// menyalin isi pesan (sama seperti kotak pesan Windows).
    /// </summary>
    internal sealed class MessageDlg : Form
    {
        private static int S(int v) => Theme.S(v);

        /// <summary>Judul asli pemanggil (mis. "Editor Word"); dipakai uji otomatis dan Ctrl+C.</summary>
        internal string Caption { get; }
        internal string Body { get; }
        internal MsgKind Kind { get; }
        private readonly List<Button> _buttons = new();

        internal MessageDlg(string caption, string body, MsgKind kind, IReadOnlyList<(string Text, DialogResult Result)> buttons,
            int defaultButton = 0, bool destructive = false)
        {
            Caption = caption ?? "";
            Body = body ?? "";
            Kind = kind;

            string heading = Heading(Caption, kind);
            Text = "Depup Office";
            StartPosition = FormStartPosition.CenterParent;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = MinimizeBox = false;
            ShowInTaskbar = false;
            ShowIcon = false;
            AutoScaleMode = AutoScaleMode.None;
            BackColor = Theme.SURFACE;
            ForeColor = Theme.TEXT;
            KeyPreview = true;

            var bodyFont = Theme.FontBody(10f);
            int pad = S(24), chip = S(40), gap = S(16);
            string shown = Wrapable(Body);
            var flags = TextFormatFlags.WordBreak | TextFormatFlags.NoPrefix | TextFormatFlags.TextBoxControl;
            int width = S(468);
            int textW = width - pad - chip - gap - pad;
            int bodyH = Body.Length == 0 ? 0 : TextRenderer.MeasureText(shown, bodyFont, new Size(textW, int.MaxValue), flags).Height;
            if (bodyH > S(220) && width < S(600))
            {
                // pesan panjang (mis. daftar berkas gagal): jendela lebih lebar dulu sebelum menggulir
                width = S(600);
                textW = width - pad - chip - gap - pad;
                bodyH = TextRenderer.MeasureText(shown, bodyFont, new Size(textW, int.MaxValue), flags).Height;
            }

            var icon = new MsgIcon(kind) { Bounds = new Rectangle(pad, pad, chip, chip) };
            var title = new Label
            {
                Text = heading, Font = Theme.FontHead(12.5f), ForeColor = Theme.TEXT, UseMnemonic = false, AutoSize = false,
                Location = new Point(pad + chip + gap, pad - S(1)), BackColor = Color.Transparent
            };
            title.Size = new Size(textW, TextRenderer.MeasureText(heading, title.Font, new Size(textW, int.MaxValue), flags).Height + S(2));
            Controls.Add(icon);
            Controls.Add(title);

            int y = title.Bottom + S(6);
            const int maxBody = 340;
            if (bodyH > S(maxBody))
            {
                var box = new TextBox
                {
                    Text = Body.Replace("\r\n", "\n").Replace("\n", "\r\n"), Multiline = true, ReadOnly = true, ScrollBars = ScrollBars.Vertical,
                    BorderStyle = BorderStyle.None, BackColor = Theme.SURFACE, ForeColor = Theme.TEXT, Font = bodyFont, TabStop = false,
                    Location = new Point(title.Left, y), Size = new Size(textW, S(maxBody))
                };
                Theme.DarkScrollbars(box);
                Controls.Add(box);
                y = box.Bottom;
            }
            else if (bodyH > 0)
            {
                var text = new Label
                {
                    Text = shown, Font = bodyFont, ForeColor = Theme.Mix(Theme.TEXT, Theme.MUTED, 0.3), UseMnemonic = false,
                    AutoSize = false, Location = new Point(title.Left, y), Size = new Size(textW, bodyH + S(2)), BackColor = Color.Transparent
                };
                Controls.Add(text);
                y = text.Bottom;
            }
            int contentBottom = Math.Max(icon.Bottom, y) + pad;

            // baris tombol: latar sedikit berbeda (gaya dialog Windows 11), tombol rata kanan
            var bar = new Panel { BackColor = Theme.SOFT, Location = new Point(0, contentBottom), Size = new Size(width, S(68)) };
            Controls.Add(bar);
            Controls.Add(new Panel { BackColor = Theme.LINE, Location = new Point(0, contentBottom - 1), Size = new Size(width, 1) });
            int x = width - pad;
            for (int i = buttons.Count - 1; i >= 0; i--)
            {
                var (label, result) = buttons[i];
                bool primary = i == defaultButton;
                Color accent = primary ? (destructive ? Theme.ERROR : Theme.ACCENT) : Theme.TEXT;
                var b = Theme.CreateButton(label, primary, accent, S(38));
                b.AutoSize = false;
                b.Width = Math.Max(S(92), TextRenderer.MeasureText(label, b.Font).Width + S(36));
                b.DialogResult = result;
                x -= b.Width;
                b.Location = new Point(x, (bar.Height - b.Height) / 2);
                x -= S(8);
                bar.Controls.Add(b);
                _buttons.Insert(0, b);
            }
            if (_buttons.Count > 0)
            {
                AcceptButton = _buttons[Math.Clamp(defaultButton, 0, _buttons.Count - 1)];
                var cancel = _buttons.FirstOrDefault(b => b.DialogResult == DialogResult.Cancel)
                             ?? _buttons.FirstOrDefault(b => b.DialogResult == DialogResult.No)
                             ?? (_buttons.Count == 1 ? _buttons[0] : null);
                if (cancel != null) CancelButton = cancel;
            }
            ClientSize = new Size(width, bar.Bottom);

            Shown += (s, e) =>
            {
                (AcceptButton as Control)?.Focus();
                try
                {
                    switch (kind)
                    {
                        case MsgKind.Warning: SystemSounds.Exclamation.Play(); break;
                        case MsgKind.Error: SystemSounds.Hand.Play(); break;
                        case MsgKind.Info: SystemSounds.Asterisk.Play(); break;
                    }
                }
                catch { /* bunyi hanya pelengkap */ }
            };
        }

        protected override void OnKeyDown(KeyEventArgs e)
        {
            if (e.Control && e.KeyCode is Keys.C or Keys.Insert)
            {
                try { Clipboard.SetText((Caption.Length > 0 ? Caption + "\r\n\r\n" : "") + Body.Replace("\r\n", "\n").Replace("\n", "\r\n")); } catch { }
                e.Handled = e.SuppressKeyPress = true;
                return;
            }
            base.OnKeyDown(e);
        }

        /// <summary>Jawab otomatis (uji): true = Ya/OK, false = Tidak/Batal/OK.</summary>
        internal void Answer(bool yes)
        {
            DialogResult[] order = yes
                ? new[] { DialogResult.Yes, DialogResult.OK, DialogResult.Retry }
                : new[] { DialogResult.No, DialogResult.Cancel, DialogResult.OK, DialogResult.Ignore };
            foreach (var r in order)
                if (_buttons.Any(b => b.DialogResult == r)) { DialogResult = r; return; }
            DialogResult = DialogResult.Cancel;
        }

        /// <summary>Judul tebal di dalam kotak: judul pemanggil, kecuali judul umum (nama aplikasi) → sesuai jenis pesan.</summary>
        private static string Heading(string caption, MsgKind kind)
        {
            string c = caption.Trim();
            bool generic = c.Length == 0 || c.Equals("DEPUP OFFICE", StringComparison.OrdinalIgnoreCase)
                           || c.Equals("Depup Office", StringComparison.OrdinalIgnoreCase) || c.Equals(Theme.AppName, StringComparison.OrdinalIgnoreCase);
            if (!generic) return c;
            return kind switch
            {
                MsgKind.Success => "Selesai",
                MsgKind.Warning => "Perhatian",
                MsgKind.Error => "Terjadi kesalahan",
                MsgKind.Question => "Konfirmasi",
                _ => "Informasi"
            };
        }

        /// <summary>Sisipkan titik putus tak terlihat setelah pemisah jalur agar jalur panjang terbungkus, bukan terpotong.</summary>
        private static string Wrapable(string text) => text.Replace("\\", "\\​").Replace("/", "/​");

        /// <summary>Ikon bulat berwarna jenis pesan (digambar vektor, tajam di semua DPI).</summary>
        private sealed class MsgIcon : Control
        {
            private readonly MsgKind _kind;
            public MsgIcon(MsgKind kind)
            {
                _kind = kind;
                SetStyle(ControlStyles.SupportsTransparentBackColor | ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer, true);
                BackColor = Color.Transparent;
                TabStop = false;
            }

            protected override void OnPaint(PaintEventArgs e)
            {
                var g = e.Graphics;
                g.SmoothingMode = SmoothingMode.AntiAlias;
                (Color fg, Color bg) = _kind switch
                {
                    MsgKind.Success => (Theme.SUCCESS, Theme.SUCCESS_BG),
                    MsgKind.Warning => (Theme.AMBER, Theme.AMBER_BG),
                    MsgKind.Error => (Theme.ERROR, Theme.ERROR_BG),
                    _ => (Theme.ACCENT_LIGHT, Theme.BLUE_BG)
                };
                var r = new RectangleF(0, 0, Width - 1, Height - 1);
                using (var b = new SolidBrush(bg)) g.FillEllipse(b, r);
                float cx = r.Width / 2f, cy = r.Height / 2f, u = r.Width / 40f;
                using var pen = new Pen(fg, 3f * u) { StartCap = LineCap.Round, EndCap = LineCap.Round, LineJoin = LineJoin.Round };
                using var dot = new SolidBrush(fg);
                switch (_kind)
                {
                    case MsgKind.Success:
                        g.DrawLines(pen, new[] { new PointF(cx - 8 * u, cy + 0.5f * u), new PointF(cx - 2.5f * u, cy + 6 * u), new PointF(cx + 8.5f * u, cy - 6 * u) });
                        break;
                    case MsgKind.Error:
                        g.DrawLine(pen, cx - 6 * u, cy - 6 * u, cx + 6 * u, cy + 6 * u);
                        g.DrawLine(pen, cx + 6 * u, cy - 6 * u, cx - 6 * u, cy + 6 * u);
                        break;
                    case MsgKind.Warning:
                        g.DrawLine(pen, cx, cy - 9 * u, cx, cy + 2.5f * u);
                        g.FillEllipse(dot, cx - 2 * u, cy + 6 * u, 4 * u, 4 * u);
                        break;
                    case MsgKind.Question:
                        g.DrawArc(pen, cx - 5.5f * u, cy - 11 * u, 11 * u, 10 * u, 180, 250);
                        g.DrawLine(pen, cx + 0.4f * u, cy - 1.2f * u, cx, cy + 2.5f * u);
                        g.FillEllipse(dot, cx - 2 * u, cy + 6 * u, 4 * u, 4 * u);
                        break;
                    default:
                        g.FillEllipse(dot, cx - 2 * u, cy - 10.5f * u, 4 * u, 4 * u);
                        g.DrawLine(pen, cx, cy - 2.5f * u, cx, cy + 9 * u);
                        break;
                }
            }
        }
    }

    /// <summary>
    /// Pengganti <see cref="MessageBox.Show(string)"/> dengan tanda tangan yang sama, memakai <see cref="MessageDlg"/>.
    /// Pesan yang diawali "✓" ditampilkan sebagai pesan sukses (ikon centang hijau).
    /// </summary>
    internal static class Msg
    {
        public static DialogResult Show(string text) => Show(null, text, "", MessageBoxButtons.OK, MessageBoxIcon.None);
        public static DialogResult Show(string text, string caption) => Show(null, text, caption, MessageBoxButtons.OK, MessageBoxIcon.None);
        public static DialogResult Show(string text, string caption, MessageBoxButtons buttons) => Show(null, text, caption, buttons, MessageBoxIcon.None);
        public static DialogResult Show(string text, string caption, MessageBoxButtons buttons, MessageBoxIcon icon) => Show(null, text, caption, buttons, icon);
        public static DialogResult Show(string text, string caption, MessageBoxButtons buttons, MessageBoxIcon icon, MessageBoxDefaultButton def) => Show(null, text, caption, buttons, icon, def);
        public static DialogResult Show(IWin32Window? owner, string text) => Show(owner, text, "", MessageBoxButtons.OK, MessageBoxIcon.None);
        public static DialogResult Show(IWin32Window? owner, string text, string caption) => Show(owner, text, caption, MessageBoxButtons.OK, MessageBoxIcon.None);
        public static DialogResult Show(IWin32Window? owner, string text, string caption, MessageBoxButtons buttons) => Show(owner, text, caption, buttons, MessageBoxIcon.None);

        public static DialogResult Show(IWin32Window? owner, string text, string caption, MessageBoxButtons buttons, MessageBoxIcon icon,
            MessageBoxDefaultButton def = MessageBoxDefaultButton.Button1)
        {
            text ??= "";
            MsgKind kind = icon switch
            {
                MessageBoxIcon.Warning => MsgKind.Warning,          // = Exclamation
                MessageBoxIcon.Error => MsgKind.Error,              // = Hand = Stop
                MessageBoxIcon.Question => MsgKind.Question,
                _ => MsgKind.Info
            };
            string trimmed = text.TrimStart();
            if (trimmed.StartsWith("✓"))
            {
                kind = MsgKind.Success;
                text = trimmed.TrimStart('✓').TrimStart();
            }
            var list = buttons switch
            {
                MessageBoxButtons.YesNo => new[] { ("Ya", DialogResult.Yes), ("Tidak", DialogResult.No) },
                MessageBoxButtons.YesNoCancel => new[] { ("Ya", DialogResult.Yes), ("Tidak", DialogResult.No), ("Batal", DialogResult.Cancel) },
                MessageBoxButtons.OKCancel => new[] { ("OK", DialogResult.OK), ("Batal", DialogResult.Cancel) },
                MessageBoxButtons.RetryCancel => new[] { ("Coba lagi", DialogResult.Retry), ("Batal", DialogResult.Cancel) },
                MessageBoxButtons.AbortRetryIgnore => new[] { ("Hentikan", DialogResult.Abort), ("Coba lagi", DialogResult.Retry), ("Abaikan", DialogResult.Ignore) },
                _ => new[] { ("OK", DialogResult.OK) }
            };
            int defIndex = def switch { MessageBoxDefaultButton.Button2 => 1, MessageBoxDefaultButton.Button3 => 2, _ => 0 };
            defIndex = Math.Clamp(defIndex, 0, list.Length - 1);
            // konfirmasi yang membuang sesuatu: tombol utama merah
            bool destructive = list.Length > 1 && kind is MsgKind.Warning or MsgKind.Question && defIndex == 0
                && System.Text.RegularExpressions.Regex.IsMatch(caption + " " + text, @"\b(hapus|buang|recycle bin)\b", System.Text.RegularExpressions.RegexOptions.IgnoreCase);
            return Run(owner, () => new MessageDlg(caption ?? "", text, kind, list, defIndex, destructive));
        }

        /// <summary>
        /// Hasil berhasil disimpan: pesan sukses dengan tombol "Buka", "Tampilkan di folder", dan "Tutup".
        /// </summary>
        public static void Saved(IWin32Window? owner, string caption, string text, string path)
        {
            bool folder = System.IO.Directory.Exists(path);
            var list = folder
                ? new[] { ("Buka folder", DialogResult.Yes), ("Tutup", DialogResult.Cancel) }
                : new[] { ("Buka", DialogResult.Yes), ("Tampilkan di folder", DialogResult.Retry), ("Tutup", DialogResult.Cancel) };
            var r = Run(owner, () => new MessageDlg(caption, text, MsgKind.Success, list));
            if (r == DialogResult.Yes) ShellOpen.Open(path);
            else if (r == DialogResult.Retry) ShellOpen.Reveal(path);
        }

        private static DialogResult Run(IWin32Window? owner, Func<MessageDlg> make)
        {
            if (owner is Control oc && !oc.IsDisposed && oc.IsHandleCreated && oc.InvokeRequired)
                return (DialogResult)oc.Invoke(new Func<DialogResult>(() => Run(owner, make)));
            owner = ResolveOwner(owner);
            using var dlg = make();
            if (owner == null) dlg.StartPosition = FormStartPosition.CenterScreen;
            try { return owner != null ? dlg.ShowDialog(owner) : dlg.ShowDialog(); }
            catch (InvalidOperationException) { return dlg.ShowDialog(); }   // pemilik tersembunyi / sedang ditutup
            catch (ArgumentException) { return dlg.ShowDialog(); }
        }

        private static IWin32Window? ResolveOwner(IWin32Window? owner)
        {
            if (owner is Control c)
            {
                var f = c.FindForm() ?? c as Form;
                if (f != null && !f.IsDisposed && f.Visible) return f;
            }
            else if (owner != null) return owner;
            var active = Form.ActiveForm;
            if (active != null && !active.IsDisposed && active.Visible) return active;
            return Application.OpenForms.Cast<Form>().LastOrDefault(f => !f.IsDisposed && f.Visible && f.TopLevel);
        }
    }
}
