using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using System.Windows.Forms;
using DepupOfficeDesktop.Controls;
using DepupOfficeDesktop.Core;

namespace DepupOfficeDesktop.Forms
{
    /// <summary>
    /// Porting dari VaultActivity.kt: Brankas Pribadi. Berkas dienkripsi AES-256-GCM; kunci master dibungkus PIN
    /// (PBKDF2 600.000 iterasi) dan akun Windows ini (DPAPI), jadi isi Brankas hanya terbuka dengan PIN yang benar.
    /// <para>
    /// Dengan <c>purpose</c>, jendela ini hanya meminta (atau membuat) PIN, lalu menyerahkan Brankas yang terbuka ke
    /// pemanggil lewat <see cref="TakeSession"/> — misalnya untuk "Kunci ke Brankas" dari menu berkas.
    /// </para>
    /// </summary>
    public class VaultForm : Form
    {
        private Panel _bodyHost = null!;
        private Label _subLabel = null!;
        private Pill _statePill = null!;
        private Action? _relayout;
        private Action? _leaveView;
        private VaultSession? _session;
        private VaultSession? _handOff;
        private readonly string? _purpose;

        private static int S(int px) => Theme.S(px);

        /// <summary>Folder salinan terdekripsi sementara: dibersihkan saat Brankas dikunci / ditutup dan saat aplikasi dibuka.</summary>
        internal static string TempRoot => Path.Combine(Path.GetTempPath(), "DepupOffice_VaultTmp");

        /// <param name="purpose">Bila diisi: hanya minta / buat PIN untuk keperluan ini, lalu tutup dengan <see cref="DialogResult.OK"/>.</param>
        public VaultForm(string? purpose = null)
        {
            _purpose = purpose;
            CleanupTempFolder();

            Text = "Brankas — " + Theme.AppName;
            AutoScaleMode = AutoScaleMode.None;
            var wa = Screen.FromPoint(Cursor.Position).WorkingArea;
            Size = purpose == null
                ? new Size(Math.Min(S(760), wa.Width - S(40)), Math.Min(S(640), wa.Height - S(40)))
                : new Size(Math.Min(S(600), wa.Width - S(40)), Math.Min(S(600), wa.Height - S(40)));
            MinimumSize = new Size(Math.Min(S(520), wa.Width), Math.Min(S(460), wa.Height));
            StartPosition = FormStartPosition.CenterParent;
            BackColor = Theme.BG;
            ForeColor = Theme.TEXT;
            KeyPreview = true;
            KeyDown += (s, e) => { if (e.KeyCode == Keys.Escape) Close(); };

            BuildFrame();
            ShowForState();
        }

        /// <summary>Brankas yang dibuka dalam mode <c>purpose</c>; pemanggil wajib membuangnya (Dispose) setelah dipakai.</summary>
        public VaultSession? TakeSession()
        {
            var s = _handOff;
            _handOff = null;
            return s;
        }

        protected override void OnFormClosed(FormClosedEventArgs e)
        {
            _leaveView?.Invoke();
            _leaveView = null;
            _session?.Dispose();
            _session = null;
            CleanupTempFolder();
            base.OnFormClosed(e);
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                _session?.Dispose();
                _handOff?.Dispose();   // tidak diambil pemanggil
                _handOff = null;
            }
            base.Dispose(disposing);
        }

        // ================= salinan sementara =================

        /// <summary>Hapus semua salinan terdekripsi sementara (juga yang tertinggal saat aplikasi ditutup paksa).</summary>
        internal static void CleanupTempFolder() => DeleteTempDir(TempRoot);

        private static void DeleteTempDir(string dir)
        {
            try
            {
                if (!Directory.Exists(dir)) return;
                foreach (var f in Directory.GetFiles(dir, "*", SearchOption.AllDirectories))
                {
                    PdfRenderer.Forget(f);
                    try
                    {
                        File.SetAttributes(f, FileAttributes.Normal);
                        long len = Math.Min(new FileInfo(f).Length, 1L << 20);
                        using (var fs = new FileStream(f, FileMode.Open, FileAccess.Write, FileShare.None))
                            fs.Write(new byte[len]);
                        File.Delete(f);
                    }
                    catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { }
                }
                Directory.Delete(dir, true);
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { }
        }

        // ================= kerangka =================

        private void BuildFrame()
        {
            var header = new Panel { Dock = DockStyle.Top, Height = S(76), BackColor = Theme.SURFACE };
            header.Paint += (s, e) => { using var pen = new Pen(Theme.LINE); e.Graphics.DrawLine(pen, 0, header.Height - 1, header.Width, header.Height - 1); };

            var icon = new IconChip { Size = new Size(S(42), S(42)), Radius = S(12), Bg = Theme.AMBER_BG, Fg = Theme.AMBER, Icon = CardIcon.Vault, Location = new Point(S(20), S(17)) };
            header.Controls.Add(icon);
            header.Controls.Add(new Label
            {
                Text = "Brankas pribadi",
                Font = Theme.FontHead(14f),
                ForeColor = Theme.TEXT,
                AutoSize = true,
                UseMnemonic = false,
                Location = new Point(S(74), S(14))
            });
            _subLabel = new Label
            {
                Text = "",
                Font = Theme.FontBody(9f),
                ForeColor = Theme.MUTED,
                AutoEllipsis = true,
                UseMnemonic = false,
                Location = new Point(S(75), S(44)),
                Size = new Size(S(300), S(20))
            };
            header.Controls.Add(_subLabel);

            _statePill = new Pill { Text = "Terkunci", Dot = Theme.AMBER, Fg = Theme.AMBER, Bg = Theme.AMBER_BG, Outline = Theme.Mix(Theme.AMBER_BG, Theme.AMBER, 0.35), Font = Theme.FontLabel(9f, FontStyle.Bold) };
            header.Controls.Add(_statePill);
            var btnClose = Theme.CreateButton("Tutup", false, Theme.TEXT, S(34), S(84));
            btnClose.Click += (s, e) => Close();
            header.Controls.Add(btnClose);
            void LayoutHeader()
            {
                btnClose.Location = new Point(header.ClientSize.Width - btnClose.Width - S(20), (header.Height - btnClose.Height) / 2);
                _statePill.Location = new Point(btnClose.Left - _statePill.Width - S(12), (header.Height - _statePill.Height) / 2);
                int textRight = _statePill.Left - S(12);
                // jangan membaca _statePill.Visible: sebelum jendela tampil nilainya selalu false
                bool showPill = textRight - _subLabel.Left > S(200);
                _statePill.Visible = showPill;
                _subLabel.Width = Math.Max(S(80), (showPill ? textRight : btnClose.Left - S(12)) - _subLabel.Left);
            }
            header.Resize += (s, e) => LayoutHeader();
            _statePill.SizeChanged += (s, e) => LayoutHeader();

            _bodyHost = new Panel
            {
                Dock = DockStyle.Fill,
                AutoScroll = true,
                BackColor = Theme.BG,
                Padding = new Padding(S(24))
            };
            Theme.DarkScrollbars(_bodyHost);
            _bodyHost.Resize += (s, e) => _relayout?.Invoke();

            Controls.Add(_bodyHost);
            Controls.Add(header);
        }

        /// <summary>Kapsul status di kepala jendela. <paramref name="noPin"/>: Brankas belum dibuat, jadi belum ada yang terkunci.</summary>
        private void SetState(bool unlocked, bool noPin = false)
        {
            _statePill.Text = unlocked ? "Terbuka" : noPin ? "Belum ada PIN" : "Terkunci";
            Color fg = unlocked ? Theme.SUCCESS : noPin ? Theme.MUTED : Theme.AMBER;
            _statePill.Dot = fg;
            _statePill.Fg = fg;
            _statePill.Bg = unlocked ? Theme.SUCCESS_BG : noPin ? Theme.SURFACE2 : Theme.AMBER_BG;
            _statePill.Outline = Theme.Mix(_statePill.Bg, _statePill.Fg, 0.35);
            _statePill.Fit();
        }

        /// <summary>
        /// Kolom PIN seperti kolom lain di aplikasi: label di atas, kapsul membulat yang menyala saat aktif, teks tanpa garis
        /// tepi kotak. Kotak teksnya dikembalikan terpisah untuk dibaca dan diberi fokus.
        /// </summary>
        private static (Panel Host, TextBox Box) PinField(string label, int width)
        {
            var host = new Panel { Size = new Size(width, S(74)), BackColor = Theme.SURFACE };
            var caption = new Label
            {
                Text = label, AutoSize = true, Font = Theme.FontLabel(9.5f, FontStyle.Bold), ForeColor = Theme.TEXT,
                UseMnemonic = false, Location = new Point(S(4), 0)
            };
            var capsule = new FieldCapsule { Location = new Point(0, S(26)), Size = new Size(width, S(46)), Fill = Theme.BG, FocusColor = Theme.ACCENT_LIGHT };
            var box = new TextBox
            {
                UseSystemPasswordChar = true, MaxLength = VaultManager.MaxPinLength, BorderStyle = BorderStyle.None,
                Font = Theme.FontBody(12.5f), BackColor = Theme.BG, ForeColor = Theme.TEXT, AccessibleName = label
            };
            capsule.Controls.Add(box);
            void Center() { box.Width = capsule.Width - S(44); box.Location = new Point(S(22), (capsule.Height - box.Height) / 2); }
            capsule.Resize += (s, e) => Center();
            Center();
            capsule.MouseDown += (s, e) => box.Focus();
            caption.Click += (s, e) => box.Focus();
            host.Controls.Add(capsule);
            host.Controls.Add(caption);
            return (host, box);
        }

        /// <summary>Bilah kekuatan PIN: 3 segmen (merah = belum memenuhi syarat, kuning = mudah ditebak, hijau = kuat) dan pesannya.</summary>
        private sealed class StrengthMeter : Control
        {
            private int _level;
            private Color _ink = Theme.MUTED;

            public StrengthMeter()
            {
                SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
                BackColor = Theme.SURFACE;
                Font = Theme.FontBody(8.5f);
                AccessibleRole = AccessibleRole.StaticText;
            }

            public void SetPin(string pin)
            {
                var (text, color) = PinStrength(pin);
                _level = pin.Length == 0 ? 0 : color == Theme.SUCCESS ? 3 : color == Theme.AMBER ? 2 : 1;
                _ink = _level == 1 ? Theme.ERROR : color;
                Text = text;
                AccessibleName = text;
                Invalidate();
            }

            protected override void OnPaint(PaintEventArgs e)
            {
                var g = e.Graphics;
                g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
                int gap = S(6), h = S(4), w = (Width - gap * 2) / 3;
                Color on = _level switch { 3 => Theme.SUCCESS, 2 => Theme.AMBER_FILL, 1 => Theme.ERROR, _ => Theme.LINE };
                for (int i = 0; i < 3; i++)
                {
                    using var b = new SolidBrush(i < _level ? on : Theme.LINE);
                    using var path = Theme.RoundedRect(new Rectangle(i * (w + gap), S(2), w, h), h / 2);
                    g.FillPath(b, path);
                }
                if (!string.IsNullOrEmpty(Text))
                    TextRenderer.DrawText(g, Text, Font, new Rectangle(0, S(10), Width, Height - S(10)), _ink,
                        TextFormatFlags.WordBreak | TextFormatFlags.NoPrefix | TextFormatFlags.Left | TextFormatFlags.Top);
            }
        }

        private static CheckBox ShowPinToggle(params TextBox[] boxes)
        {
            var c = new CheckBox { Text = "Tampilkan PIN", AutoSize = true, Font = Theme.FontBody(9f), ForeColor = Theme.MUTED };
            c.CheckedChanged += (s, e) => { foreach (var b in boxes) b.UseSystemPasswordChar = !c.Checked; };
            return c;
        }

        private static Label Note(string text, Color color, int width, float size = 9f) => new Label
        {
            Text = text,
            Font = Theme.FontBody(size),
            ForeColor = color,
            AutoSize = true,
            UseMnemonic = false,
            MaximumSize = new Size(width, 0)
        };

        /// <summary>Penilaian PIN baru yang sedang diketik (kosong = belum ada yang dinilai).</summary>
        internal static (string Text, Color Color) PinStrength(string pin)
        {
            if (pin.Length == 0) return ("", Theme.MUTED);
            if (VaultManager.NewPinProblem(pin) is { } problem) return (problem, Theme.MUTED);
            if (VaultManager.IsWeakPin(pin))
                return ("Bisa dipakai, tetapi mudah ditebak. Tambahkan huruf atau buat lebih panjang (8+ karakter).", Theme.AMBER);
            return ("PIN kuat.", Theme.SUCCESS);
        }

        /// <summary>Fokuskan kontrol setelah jendela tampil (aman dipanggil dari konstruktor).</summary>
        private void FocusLater(Control c)
        {
            if (IsHandleCreated)
            {
                BeginInvoke(new Action(() => { if (!c.IsDisposed) c.Focus(); }));
                return;
            }
            void OnShown(object? s, EventArgs e)
            {
                Shown -= OnShown;
                if (!c.IsDisposed) c.Focus();
            }
            Shown += OnShown;
        }

        private void ClearBody()
        {
            _leaveView?.Invoke();
            _leaveView = null;
            _relayout = null;
            var old = _bodyHost.Controls.Cast<Control>().ToList();
            _bodyHost.Controls.Clear();
            foreach (var c in old) c.Dispose();
        }

        /// <summary>Kartu di tengah area isi (ikut berpindah saat jendela diubah ukurannya).</summary>
        private void ShowCentered(CardPanel card)
        {
            _bodyHost.Controls.Add(card);
            _relayout = () =>
            {
                if (card.IsDisposed) return;
                card.Location = new Point(Math.Max(S(16), (_bodyHost.ClientSize.Width - card.Width) / 2), S(28));
            };
            _relayout();
        }

        private void ShowForState()
        {
            var state = VaultManager.GetState();
            switch (state)
            {
                case VaultState.Locked:
                case VaultState.LegacyPin:
                    ShowLoginView(state);
                    break;
                case VaultState.New:
                case VaultState.LegacyNoPin:
                    ShowCreatePinView(state);
                    break;
                default:
                    ShowProblemView(state);
                    break;
            }
        }

        private void OnUnlocked(VaultSession session)
        {
            if (_purpose != null)
            {
                _handOff = session;
                DialogResult = DialogResult.OK;
                Close();
                return;
            }
            _session?.Dispose();
            _session = session;
            ShowVaultListView();
            if (session.Upgraded) Theme.Toast(this, "Brankas ditingkatkan: kuncinya kini hanya terbuka dengan PIN.");
        }

        // ================= buat PIN =================

        private void ShowCreatePinView(VaultState state, bool startOver = false)
        {
            ClearBody();
            SetState(false, noPin: true);
            _subLabel.Text = _purpose ?? "Buat PIN untuk mengunci Brankas";
            int cw = S(480), inner = cw - S(48), x = S(24), y = S(22);
            var card = new CardPanel { Size = new Size(cw, S(400)), CornerRadius = 16 };
            void Put(Control c, int gap = 8) { c.Location = new Point(x, y); card.Controls.Add(c); y = c.Bottom + S(gap); }

            Put(new Label
            {
                Text = state == VaultState.LegacyNoPin ? "Buat PIN baru untuk Brankas ini" : "Buat PIN Brankas",
                Font = Theme.FontHead(13f), ForeColor = Theme.TEXT, AutoSize = true, UseMnemonic = false
            }, 6);
            if (state == VaultState.LegacyNoPin)
                Put(Note("Ada berkas Brankas dari versi lama, tetapi PIN-nya tidak ditemukan (misalnya pengaturan aplikasi direset). " +
                         "Buat PIN baru: berkas yang ada tetap bisa dibuka, dan mulai sekarang kuncinya hanya terbuka dengan PIN ini.", Theme.TEXT, inner), 10);
            else if (startOver)
                Put(Note("Brankas baru dibuat dengan kunci baru. Berkas dan kunci lama tidak dihapus.", Theme.TEXT, inner), 10);
            Put(Note("Minimal 6 karakter. Boleh huruf, angka, spasi, dan simbol. Gabungan huruf dan angka jauh lebih sulit ditebak daripada angka saja.", Theme.MUTED, inner), 12);

            var (field1, txtPin1) = PinField("PIN baru", inner);
            Put(field1, 6);
            var strength = new StrengthMeter { Size = new Size(inner, S(42)) };
            Put(strength, 8);
            var (field2, txtPin2) = PinField("Ulangi PIN baru", inner);
            Put(field2, 8);
            Put(ShowPinToggle(txtPin1, txtPin2), 14);
            txtPin1.TextChanged += (s, e) => strength.SetPin(txtPin1.Text);

            var btnCreate = Theme.CreateButton(_purpose == null ? "Buat PIN & buka Brankas" : "Buat PIN & lanjutkan", true, Theme.ACCENT, S(44), inner);
            Put(btnCreate, 4);
            var lblErr = new Label { Font = Theme.FontBody(9f), ForeColor = Theme.ERROR, AutoEllipsis = true, UseMnemonic = false, Size = new Size(inner, S(26)), TextAlign = ContentAlignment.MiddleLeft };
            Put(lblErr, 8);
            Put(Note("PIN tidak bisa dipulihkan. Kunci Brankas dibungkus dengan PIN ini dan dengan akun Windows ini, jadi tanpa PIN yang benar " +
                     "isi Brankas tidak bisa dibuka, juga oleh Depup Office. Simpan cadangan berkas penting di tempat lain.", Theme.AMBER, inner), 0);
            card.Height = y + S(22);

            bool busy = false;
            async void Create()
            {
                if (busy) return;
                string a = txtPin1.Text;
                if (VaultManager.NewPinProblem(a) is { } problem) { lblErr.Text = problem; txtPin1.Focus(); return; }
                if (a != txtPin2.Text) { lblErr.Text = "PIN dan ulangan PIN tidak sama."; txtPin2.Focus(); txtPin2.SelectAll(); return; }

                busy = true;
                btnCreate.Enabled = txtPin1.Enabled = txtPin2.Enabled = false;
                lblErr.ForeColor = Theme.MUTED;
                lblErr.Text = "Membuat kunci Brankas…";
                UseWaitCursor = true;
                VaultSession? session = null;
                Exception? error = null;
                try { session = await Task.Run(() => VaultManager.CreateVault(a, startOver)); }
                catch (Exception ex) { error = ex; }
                if (IsDisposed || btnCreate.IsDisposed)
                {
                    session?.Dispose();
                    return;
                }
                UseWaitCursor = false;
                busy = false;
                btnCreate.Enabled = txtPin1.Enabled = txtPin2.Enabled = true;
                lblErr.ForeColor = Theme.ERROR;
                if (session != null) { OnUnlocked(session); return; }
                if (error is VaultKeyException)
                {
                    ShowProblemView(VaultManager.GetState(), error.Message);
                    return;
                }
                lblErr.Text = "PIN tidak bisa dibuat: " + error?.Message;
            }
            btnCreate.Click += (s, e) => Create();
            txtPin2.KeyDown += (s, e) => { if (e.KeyCode == Keys.Enter) { e.SuppressKeyPress = true; Create(); } };
            txtPin1.KeyDown += (s, e) => { if (e.KeyCode == Keys.Enter) { e.SuppressKeyPress = true; txtPin2.Focus(); } };

            ShowCentered(card);
            FocusLater(txtPin1);
        }

        // ================= buka dengan PIN =================

        private void ShowLoginView(VaultState state)
        {
            ClearBody();
            SetState(false);
            _subLabel.Text = _purpose ?? "Masukkan PIN untuk membuka Brankas";
            int cw = S(440), inner = cw - S(48), x = S(24), y = S(22);
            var card = new CardPanel { Size = new Size(cw, S(300)), CornerRadius = 16 };
            void Put(Control c, int gap = 8) { c.Location = new Point(x, y); card.Controls.Add(c); y = c.Bottom + S(gap); }

            Put(new Label { Text = "Masukkan PIN Brankas", Font = Theme.FontHead(13f), ForeColor = Theme.TEXT, AutoSize = true, UseMnemonic = false }, 10);
            if (state == VaultState.LegacyPin)
                Put(Note("Brankas ini dibuat versi lama. Setelah PIN benar, kuncinya ditingkatkan agar hanya bisa dibuka dengan PIN (sekali saja, beberapa detik).", Theme.TEXT, inner), 10);
            var (field, txtPin) = PinField("PIN", inner);
            Put(field, 8);
            Put(ShowPinToggle(txtPin), 14);
            var btnUnlock = Theme.CreateButton(_purpose == null ? "Buka Brankas" : "Buka & lanjutkan", true, Theme.ACCENT, S(44), inner);
            Put(btnUnlock, 4);
            var lblErr = new Label { Font = Theme.FontBody(9f), ForeColor = Theme.ERROR, AutoEllipsis = true, UseMnemonic = false, Size = new Size(inner, S(26)), TextAlign = ContentAlignment.MiddleLeft };
            Put(lblErr, 8);
            Put(Note($"Lupa PIN? Isi Brankas tidak bisa dipulihkan tanpa PIN, juga oleh Depup Office. Setelah {VaultManager.FreeAttempts} kali salah " +
                     "berturut-turut, ada jeda sebelum bisa mencoba lagi, makin lama setiap kali salah.", Theme.MUTED, inner, 8.5f), 0);
            card.Height = y + S(22);

            bool busy = false;
            var timer = new System.Windows.Forms.Timer { Interval = 500 };
            _leaveView = () => { timer.Stop(); timer.Dispose(); };

            void Enable(bool on)
            {
                btnUnlock.Enabled = txtPin.Enabled = on;
                if (on) { txtPin.Focus(); txtPin.SelectAll(); }
            }
            void RefreshLockout()
            {
                var left = VaultManager.LockoutRemaining();
                if (left > TimeSpan.Zero)
                {
                    lblErr.ForeColor = Theme.ERROR;
                    lblErr.Text = $"Terlalu banyak PIN salah. Coba lagi dalam {VaultManager.FormatWait(left)}.";
                    if (btnUnlock.Enabled) Enable(false);
                    if (!timer.Enabled) timer.Start();
                    return;
                }
                timer.Stop();
                if (!btnUnlock.Enabled && !busy)
                {
                    lblErr.Text = "Silakan coba lagi.";
                    Enable(true);
                }
            }
            timer.Tick += (s, e) => { if (!btnUnlock.IsDisposed) RefreshLockout(); };

            async void Attempt()
            {
                if (busy || !btnUnlock.Enabled) return;
                string pin = txtPin.Text.Trim();
                if (pin.Length == 0) { lblErr.Text = "Ketik PIN terlebih dahulu."; return; }
                busy = true;
                Enable(false);
                lblErr.ForeColor = Theme.MUTED;
                lblErr.Text = state == VaultState.LegacyPin ? "Memeriksa PIN & meningkatkan kunci…" : "Memeriksa PIN…";
                UseWaitCursor = true;
                VaultSession? session = null;
                Exception? error = null;
                try { session = await Task.Run(() => VaultManager.Unlock(pin)); }
                catch (Exception ex) { error = ex; }
                if (IsDisposed || btnUnlock.IsDisposed)
                {
                    session?.Dispose();
                    return;
                }
                UseWaitCursor = false;
                busy = false;
                lblErr.ForeColor = Theme.ERROR;
                if (session != null) { OnUnlocked(session); return; }
                if (error is VaultLockedOutException || error is VaultPinException { Wait.Ticks: > 0 })
                {
                    txtPin.Clear();
                    RefreshLockout();
                }
                else if (error is VaultPinException wrong)
                {
                    int left = VaultManager.FreeAttempts - wrong.Failures;
                    lblErr.Text = left > 0 ? $"PIN salah. {left} percobaan lagi sebelum ada jeda." : "PIN salah.";
                    txtPin.Clear();
                    Enable(true);
                }
                else if (error is VaultKeyException keyError)
                    ShowProblemView(VaultManager.GetState(), keyError.Message);
                else
                {
                    lblErr.Text = "Brankas tidak bisa dibuka: " + error?.Message;
                    Enable(true);
                }
            }
            btnUnlock.Click += (s, e) => Attempt();
            txtPin.KeyDown += (s, e) => { if (e.KeyCode == Keys.Enter) { e.SuppressKeyPress = true; Attempt(); } };

            ShowCentered(card);
            RefreshLockout();
            if (btnUnlock.Enabled) FocusLater(txtPin);
        }

        // ================= kunci hilang / tidak terbaca =================

        private void ShowProblemView(VaultState state, string? message = null)
        {
            ClearBody();
            SetState(false);
            _subLabel.Text = "Brankas tidak bisa dibuka di akun ini";
            int files = VaultManager.ListEncryptedFiles().Count;
            message ??= state == VaultState.KeyMissing
                ? $"Kunci Brankas (vault.key) tidak ditemukan, jadi {files} berkas di Brankas tidak bisa dibuka. Bila Anda punya cadangan " +
                  "vault.key, kembalikan ke folder Brankas lalu pilih Coba lagi."
                : "Kunci Brankas tidak bisa dibuka dengan akun Windows ini (misalnya folder Brankas disalin dari PC atau akun lain). " +
                  "Berkas dan kuncinya tidak diubah. Buka Brankas dari akun asalnya untuk mengekspor berkas.";
            bool canStartOver = state == VaultState.KeyMissing || (state == VaultState.Unreadable && files == 0);

            int cw = S(500), inner = cw - S(48), x = S(24), y = S(22);
            var card = new CardPanel { Size = new Size(cw, S(300)), CornerRadius = 16 };
            void Put(Control c, int gap = 8) { c.Location = new Point(x, y); card.Controls.Add(c); y = c.Bottom + S(gap); }
            Put(new Label { Text = "Brankas tidak bisa dibuka", Font = Theme.FontHead(13f), ForeColor = Theme.TEXT, AutoSize = true, UseMnemonic = false }, 10);
            Put(Note(message, Theme.TEXT, inner, 9.5f), 16);

            var actions = new FlowLayoutPanel { AutoSize = true, FlowDirection = FlowDirection.LeftToRight, WrapContents = true, MaximumSize = new Size(inner, 0), BackColor = Color.Transparent };
            var btnFolder = Theme.CreateButton("Buka folder Brankas", false, Theme.ACCENT, S(38));
            btnFolder.Click += (s, e) => ShellOpen.Reveal(AppStorage.VaultDir);
            var btnRetry = Theme.CreateButton("Coba lagi", false, Theme.TEXT, S(38));
            btnRetry.Click += (s, e) => ShowForState();
            actions.Controls.Add(btnFolder);
            actions.Controls.Add(btnRetry);
            if (canStartOver)
            {
                var btnNew = Theme.CreateButton("Mulai Brankas baru…", false, Theme.RED, S(38));
                btnNew.Click += (s, e) =>
                {
                    string detail = state == VaultState.KeyMissing
                        ? $"{files} berkas lama dipindah ke subfolder \"tanpa-kunci-…\" di folder Brankas (tidak dihapus). Berkas itu hanya bisa dibuka lagi bila vault.key aslinya ditemukan."
                        : "Kunci lama disimpan dengan nama lain di folder Brankas (tidak dihapus), lalu Brankas baru dibuat.";
                    if (Msg.Show(this, detail + "\n\nLanjutkan membuat Brankas baru?", "Mulai Brankas baru",
                            MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2) == DialogResult.Yes)
                        ShowCreatePinView(state, startOver: true);
                };
                actions.Controls.Add(btnNew);
            }
            foreach (Control c in actions.Controls) c.Margin = new Padding(0, 0, S(8), S(6));
            Put(actions, 0);
            card.Height = y + S(22);
            ShowCentered(card);
        }

        // ================= isi Brankas =================

        private void ShowVaultListView()
        {
            ClearBody();
            SetState(true);
            _subLabel.Text = "Terbuka • dikunci lagi saat jendela ini ditutup";

            var flow = new FlowLayoutPanel
            {
                Dock = DockStyle.Top,
                FlowDirection = FlowDirection.TopDown,
                WrapContents = false,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                BackColor = Theme.BG
            };
            _bodyHost.Controls.Add(flow);

            int Width0() => Math.Max(S(420), _bodyHost.ClientSize.Width - _bodyHost.Padding.Horizontal - SystemInformation.VerticalScrollBarWidth);

            void Build()
            {
                int w = Width0();
                flow.SuspendLayout();
                var old = flow.Controls.Cast<Control>().ToList();
                flow.Controls.Clear();
                foreach (var c in old) c.Dispose();

                // bilah aksi atas (gaya toolbar)
                bool narrow = w < S(600);
                var bar = new Panel { Width = w, Height = S(44), Margin = new Padding(0, 0, 0, S(14)), BackColor = Theme.BG };
                var btnAdd = Theme.CreateButton(narrow ? "+  Tambah berkas" : "+  Tambah & enkripsi berkas", true, Theme.ACCENT, S(40), narrow ? S(170) : S(250));
                btnAdd.Location = new Point(0, S(2));
                btnAdd.Click += (s, e) => AddFiles();
                var btnLock = Theme.CreateButton(narrow ? "Kunci" : "Kunci Brankas", false, Theme.AMBER, S(40), narrow ? S(100) : S(170));
                btnLock.Location = new Point(w - btnLock.Width, S(2));
                btnLock.Click += (s, e) => LockNow();
                var btnPin = Theme.CreateButton("Ganti PIN", false, Theme.TEXT, S(40), narrow ? S(110) : S(120));
                btnPin.Location = new Point(btnLock.Left - btnPin.Width - S(8), S(2));
                btnPin.Click += (s, e) => ChangePinDialog();
                bar.Controls.AddRange(new Control[] { btnAdd, btnPin, btnLock });
                flow.Controls.Add(bar);

                if (_session is { WeakPin: true })
                {
                    var warn = new CardPanel { Width = w, CornerRadius = 14, Margin = new Padding(0, 0, 0, S(14)), BorderColor = Theme.Mix(Theme.AMBER_BG, Theme.AMBER, 0.45) };
                    var text = Note("PIN Brankas hanya angka atau kurang dari 8 karakter. Brankas tetap terkunci, tetapi PIN seperti ini jauh lebih " +
                                    "mudah ditebak bila berkas kunci Brankas dicuri dari akun ini. Ganti dengan gabungan huruf dan angka.", Theme.TEXT, w - S(32) - S(130));
                    text.Location = new Point(S(16), S(14));
                    var fix = Theme.CreateButton("Ganti PIN", true, Theme.AMBER, S(34), S(110));
                    fix.Click += (s, e) => ChangePinDialog();
                    warn.Height = Math.Max(text.Bottom, S(14) + fix.Height) + S(14);
                    fix.Location = new Point(w - fix.Width - S(16), (warn.Height - fix.Height) / 2);
                    warn.Controls.AddRange(new Control[] { text, fix });
                    flow.Controls.Add(warn);
                }

                var files = VaultManager.ListEncryptedFiles();
                var cap = new Label { Text = $"Berkas terenkripsi ({files.Count})", Font = Theme.FontLabel(8.5f), ForeColor = Theme.MUTED, AutoSize = true, Margin = new Padding(0, 0, 0, S(8)) };
                flow.Controls.Add(cap);

                if (files.Count == 0)
                {
                    var emptyCard = new CardPanel { Width = w, Height = S(96), DashedBorder = true, BorderColor = Theme.LINE_STRONG };
                    emptyCard.Controls.Add(new Label
                    {
                        Text = "Brankas masih kosong. Klik “Tambah Berkas” untuk mengamankan KTP, ijazah, kontrak, atau dokumen rahasia lain.",
                        Font = Theme.FontBody(9.5f),
                        ForeColor = Theme.MUTED,
                        Location = new Point(S(20), S(16)),
                        Size = new Size(w - S(40), S(64)),
                        TextAlign = ContentAlignment.MiddleCenter
                    });
                    flow.Controls.Add(emptyCard);
                }
                else
                {
                    foreach (var f in files)
                        flow.Controls.Add(BuildRow(f, w));
                }
                flow.ResumeLayout(true);
            }

            _relayout = () =>
            {
                if (flow.IsDisposed) return;
                if (flow.Controls.Count > 0 && Math.Abs(flow.Controls[0].Width - Width0()) < S(4)) return;
                Build();
            };
            Build();
        }

        private void LockNow()
        {
            _session?.Dispose();
            _session = null;
            CleanupTempFolder();
            ShowForState();
        }

        /// <summary>Sesi yang masih terbuka; bila sudah dikunci, kembali ke layar PIN.</summary>
        private VaultSession? OpenSession()
        {
            if (_session is { IsOpen: true } s) return s;
            ShowForState();
            return null;
        }

        private Control BuildRow(FileInfo fi, int w)
        {
            string disp = VaultManager.DisplayName(fi);
            var row = new CardPanel { Width = w, Height = S(72), Margin = new Padding(0, 0, 0, S(10)), CornerRadius = 14 };

            var (label, fg, bg) = AppStorage.TypeBadgeOf(AppStorage.MimeByName(disp), disp);
            var chip = new IconChip
            {
                Size = new Size(S(42), S(42)), Radius = S(10), Bg = bg, Fg = fg, Location = new Point(S(16), S(15)),
                Icon = label switch { "PDF" => CardIcon.Pdf, "DOCX" => CardIcon.Word, "XLSX" => CardIcon.Excel, "IMG" => CardIcon.Image, "PPTX" => CardIcon.ImagePdf, _ => CardIcon.Lock }
            };

            bool compact = w < S(600);
            int bw = compact ? S(40) : S(78);
            int bx = w - S(16) - bw * 3 - S(8) * 2;
            int textW = Math.Max(S(80), bx - S(74) - S(12));
            var lblName = new Label { Text = disp, Font = Theme.FontLabel(10.5f), ForeColor = Theme.TEXT, AutoEllipsis = true, UseMnemonic = false, Location = new Point(S(72), S(15)), Size = new Size(textW, S(22)) };
            var lblMeta = new Label { Text = $"{AppStorage.FmtSize(fi.Length)} • AES-256-GCM • {fi.LastWriteTime:dd MMM yyyy, HH:mm}", Font = Theme.FontMono(8f), ForeColor = Theme.MUTED, AutoEllipsis = true, Location = new Point(S(72), S(40)), Size = new Size(textW, S(18)) };

            var btnOpen = Theme.CreateButton(compact ? "👁" : "Buka", false, Theme.ACCENT, S(34), bw);
            btnOpen.Location = new Point(bx, S(19));
            btnOpen.Click += (s, e) => OpenEncryptedFile(fi);
            var btnExport = Theme.CreateButton(compact ? "⇩" : "Ekspor", false, Theme.TEAL, S(34), bw);
            btnExport.Location = new Point(bx + bw + S(8), S(19));
            btnExport.Click += (s, e) => ExportEncryptedFile(fi);
            var btnDel = Theme.CreateButton(compact ? "✕" : "Hapus", false, Theme.RED, S(34), bw);
            btnDel.Location = new Point(bx + (bw + S(8)) * 2, S(19));
            btnDel.Click += (s, e) =>
            {
                if (Msg.Show(this, $"Pindahkan \"{disp}\" dari Brankas ke Recycle Bin?\nBerkas tetap terenkripsi dan bisa dipulihkan dari Recycle Bin selama belum dikosongkan.",
                        "Hapus dari Brankas", MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes)
                    return;
                try
                {
                    if (!RecycleBin.MoveFile(fi.FullName, Handle)) return;
                    ShowVaultListView();
                    Theme.Toast(this, $"\"{disp}\" dipindahkan ke Recycle Bin.");
                }
                catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
                {
                    Msg.Show(this, $"Berkas tidak dapat dihapus: {ex.Message}", "Brankas", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            };
            btnOpen.AccessibleName = "Buka (didekripsi sementara)";
            btnExport.AccessibleName = "Ekspor salinan tanpa enkripsi";
            btnDel.AccessibleName = "Hapus dari Brankas (ke Recycle Bin)";

            row.Controls.AddRange(new Control[] { chip, lblName, lblMeta, btnOpen, btnExport, btnDel });
            row.AttachHover();
            return row;
        }

        private void ChangePinDialog()
        {
            if (OpenSession() is not { } session) return;
            bool changed = false, busy = false;
            using (var d = new Dlg("Ganti PIN Brankas", "Isi Brankas tidak dienkripsi ulang: kunci yang sama dibungkus PIN baru.", 470))
            {
                var current = d.Field("PIN sekarang", "", password: true);
                var pin1 = d.Field("PIN baru (minimal 6 karakter, boleh huruf)", "", password: true);
                var strength = d.Label("", false, Theme.MUTED, 0);
                var pin2 = d.Field("Ulangi PIN baru", "", password: true);
                foreach (var t in new[] { current, pin1, pin2 }) t.MaxLength = VaultManager.MaxPinLength;
                var toggle = ShowPinToggle(current, pin1, pin2);
                d.Add(toggle);
                var err = d.Label("", false, Theme.ERROR, 0);
                pin1.TextChanged += (s, e) => (strength.Text, strength.ForeColor) = PinStrength(pin1.Text);
                d.FormClosing += (s, e) => { if (busy) e.Cancel = true; };

                Button ok = null!;
                ok = d.Action("Ganti PIN", true, async () =>
                {
                    if (busy) return;
                    string cur = current.Text.Trim(), a = pin1.Text;
                    if (cur.Length == 0) { err.Text = "Ketik PIN sekarang."; current.Focus(); return; }
                    if (VaultManager.NewPinProblem(a) is { } problem) { err.Text = problem; pin1.Focus(); return; }
                    if (a != pin2.Text) { err.Text = "PIN baru dan ulangannya tidak sama."; pin2.Focus(); return; }
                    var wait = VaultManager.LockoutRemaining();
                    if (wait > TimeSpan.Zero) { err.Text = $"Terlalu banyak PIN salah. Coba lagi dalam {VaultManager.FormatWait(wait)}."; return; }

                    busy = true;
                    ok.Enabled = false;
                    d.UseWaitCursor = true;
                    err.ForeColor = Theme.MUTED;
                    err.Text = "Menyimpan PIN baru…";
                    Exception? error = null;
                    try { await Task.Run(() => VaultManager.ChangePin(session, cur, a)); }
                    catch (Exception ex) { error = ex; }
                    busy = false;
                    d.UseWaitCursor = false;
                    ok.Enabled = true;
                    err.ForeColor = Theme.ERROR;
                    if (error == null)
                    {
                        changed = true;
                        d.Close();
                    }
                    else if (error is VaultPinException wrong)
                    {
                        err.Text = wrong.Wait > TimeSpan.Zero ? wrong.Message : "PIN sekarang salah.";
                        current.Clear();
                        current.Focus();
                    }
                    else err.Text = error.Message;
                });
                d.Action("Batal", false, d.Close, Theme.TEXT);
                d.Shown += (s, e) => current.Focus();
                d.ShowDialog(this);
            }
            if (!changed) return;
            ShowVaultListView();
            Theme.Toast(this, "PIN Brankas diganti.");
        }

        private void AddFiles()
        {
            if (OpenSession() is not { } session) return;
            using var ofd = new OpenFileDialog
            {
                Title = "Pilih berkas untuk dienkripsi ke Brankas",
                Multiselect = true,
                Filter = "Semua berkas (*.*)|*.*"
            };
            if (ofd.ShowDialog(this) != DialogResult.OK) return;
            string[] names = ofd.FileNames;
            var locked = new List<LockedOriginal>();
            var failed = new List<string>();
            string? keyError = null;
            Ui.Busy(this, names.Length == 1 ? "Mengenkripsi berkas ke Brankas…" : $"Mengenkripsi {names.Length} berkas ke Brankas…", progress =>
            {
                for (int i = 0; i < names.Length; i++)
                {
                    progress(i, names.Length);
                    try { locked.Add(LockIntoVault(session, names[i])); }
                    catch (VaultKeyException ex) { keyError = ex.Message; break; }   // sama untuk semua berkas: tampilkan sekali
                    catch (Exception ex) { failed.Add($"{Path.GetFileName(names[i])}: {ex.Message}"); }
                }
                progress(names.Length, names.Length);
            });
            ShowVaultListView();
            if (keyError != null)
                Msg.Show(this, (locked.Count > 0 ? $"{locked.Count} berkas sudah terkunci, sisanya dihentikan.\n\n" : "") + keyError,
                    "Brankas", MessageBoxButtons.OK, MessageBoxIcon.Error);
            else if (failed.Count > 0)
                Msg.Show(this, $"{locked.Count} berkas terenkripsi, {failed.Count} gagal:\n\n" + string.Join("\n", failed.Take(8)), "Brankas", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            else if (locked.Count > 0)
                Theme.Toast(this, locked.Count == 1 ? "Berkas terenkripsi ke Brankas." : $"{locked.Count} berkas terenkripsi ke Brankas.");
            OfferDeleteOriginals(this, locked);
        }

        /// <summary>Berkas asli yang sudah terkunci di Brankas, dengan ukuran &amp; waktu ubahnya saat dibaca untuk dienkripsi.</summary>
        internal sealed record LockedOriginal(string Path, long Length, DateTime LastWriteUtc);

        /// <summary>Enkripsi berkas ke Brankas yang terbuka (salinan terverifikasi); catat keadaan aslinya untuk tawaran hapus.</summary>
        internal static LockedOriginal LockIntoVault(VaultSession session, string path)
        {
            var info = new FileInfo(path);
            var original = new LockedOriginal(info.FullName, info.Length, info.LastWriteTimeUtc);
            VaultManager.EncryptFile(session, path);
            return original;
        }

        /// <summary>
        /// Setelah berkas terkunci, tawarkan menghapus berkas aslinya — kalau tidak, isinya tetap terbuka di folder asal.
        /// Bawaannya (Enter / Esc) membiarkan berkas asli. Berkas yang berubah sejak dikunci tidak dihapus.
        /// </summary>
        internal static void OfferDeleteOriginals(IWin32Window owner, IReadOnlyList<LockedOriginal> originals)
        {
            var present = originals.Where(o => File.Exists(o.Path)).ToList();
            if (present.Count == 0) return;
            string where = present.Count == 1
                ? $"“{System.IO.Path.GetFileName(present[0].Path)}” sudah terkunci di Brankas dan salinannya sudah diperiksa bisa dibuka. " +
                  $"Berkas aslinya masih ada dan bisa dibuka siapa pun yang memakai PC ini:\n{System.IO.Path.GetDirectoryName(present[0].Path)}"
                : $"{present.Count} berkas sudah terkunci di Brankas dan salinannya sudah diperiksa bisa dibuka. " +
                  "Berkas aslinya masih ada di folder asalnya dan bisa dibuka siapa pun yang memakai PC ini.";

            bool delete = false;
            using (var d = new Dlg(present.Count == 1 ? "Hapus berkas asli?" : $"Hapus {present.Count} berkas asli?", "", 520))
            {
                d.Label(where, false, Theme.TEXT, 0);
                d.Label("Berkas asli dihapus permanen, tidak lewat Recycle Bin, agar tidak ada salinan terbuka yang tertinggal. " +
                        "Setelah itu isinya hanya bisa dibuka dengan PIN Brankas dari akun Windows ini; bila PIN terlupa, berkas tidak bisa dipulihkan.",
                        false, Theme.MUTED);
                d.Action("Biarkan berkas asli", true, d.Close);
                d.Action(present.Count == 1 ? "Hapus berkas asli" : $"Hapus {present.Count} berkas asli", false, () => { delete = true; d.Close(); }, Theme.RED);
                d.ShowDialog(owner);
            }
            if (!delete) return;

            int removed = 0;
            var problems = new List<string>();
            foreach (var o in present)
            {
                string name = System.IO.Path.GetFileName(o.Path);
                try
                {
                    var now = new FileInfo(o.Path);
                    if (!now.Exists) continue;
                    if (now.Length != o.Length || now.LastWriteTimeUtc != o.LastWriteUtc)
                    {
                        problems.Add($"{name}: berubah setelah dikunci, jadi tidak dihapus.");
                        continue;
                    }
                    now.Delete();
                    removed++;
                }
                catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
                {
                    problems.Add($"{name}: {ex.Message}");
                }
            }
            if (problems.Count > 0)
                Msg.Show(owner, $"{removed} berkas asli dihapus. Yang tidak dihapus (salinannya di Brankas tetap aman):\n\n" +
                    string.Join("\n", problems.Take(8)), "Brankas", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            else if (owner is Control c)
                Theme.Toast(c, removed == 1 ? "Berkas asli dihapus." : $"{removed} berkas asli dihapus.");
        }

        private void OpenEncryptedFile(FileInfo encFile)
        {
            if (OpenSession() is not { } session) return;
            string name = VaultManager.DisplayName(encFile);
            // folder acak per berkas yang dibuka, dihapus saat pembaca ditutup
            string dir = Path.Combine(TempRoot, Guid.NewGuid().ToString("N"));
            string outTmp = Path.Combine(dir, name);
            try
            {
                VaultManager.DecryptFile(session, encFile.FullName, outTmp);
                using var viewer = new ViewerForm(outTmp, new ViewerOptions
                {
                    Secure = true,
                    DisplayName = name,
                    SecureLabel = "🔒 Brankas • tangkapan layar diblokir • salinan sementara dihapus saat ditutup",
                });
                viewer.ShowDialog(this);
            }
            catch (Exception ex)
            {
                Msg.Show(this, $"Berkas tidak bisa dibuka.\n\n{ex.Message}", "Brankas", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                DeleteTempDir(dir);
            }
        }

        private void ExportEncryptedFile(FileInfo encFile)
        {
            if (OpenSession() is not { } session) return;
            try
            {
                // langsung ke folder Salinan: tidak ada salinan terbuka lain yang tertinggal di folder sementara
                string dst = AppStorage.UniqueCopyPath(VaultManager.DisplayName(encFile));
                VaultManager.DecryptFile(session, encFile.FullName, dst);
                Theme.Toast(this, $"Diekspor tanpa enkripsi ke Documents\\DepupOffice\\Salinan: {Path.GetFileName(dst)}");
            }
            catch (Exception ex)
            {
                Msg.Show(this, $"Berkas tidak bisa diekspor.\n\n{ex.Message}", "Brankas", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
    }
}
