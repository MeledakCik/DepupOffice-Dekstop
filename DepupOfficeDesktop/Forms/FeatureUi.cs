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
    /// Dialog formulir serbaguna (padanan "sheet" bawah di Android): judul + subjudul, isian bertumpuk yang ikut skala
    /// DPI (<see cref="Theme.S"/>), area gulir, dan baris tombol aksi di bawah.
    /// </summary>
    internal sealed class Dlg : Form
    {
        public readonly FlowLayoutPanel Body;
        private readonly FlowLayoutPanel _actions;
        private readonly int _innerW;
        private static int S(int v) => Theme.S(v);

        public Dlg(string title, string subtitle, int width = 560, int maxHeight = 680)
        {
            Text = title;
            StartPosition = FormStartPosition.CenterParent;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = MinimizeBox = false;
            ShowInTaskbar = false;
            AutoScaleMode = AutoScaleMode.None;
            BackColor = Theme.SURFACE;
            KeyPreview = true;
            KeyDown += (s, e) => { if (e.KeyCode == Keys.Escape) Close(); };
            var wa = Screen.FromPoint(Cursor.Position).WorkingArea;
            int w = Math.Max(1, Math.Min(S(width), wa.Width - S(40)));
            _innerW = Math.Max(1, w - S(48) - SystemInformation.VerticalScrollBarWidth);
            // Sisa lebar dibagi rata kiri-kanan: isi tampak di tengah tanpa bilah gulir, dan tetap muat saat bilah gulir muncul
            // (margin > lebar bilah gulir). Judul, isi, dan tepi kanan tombol memakai margin yang sama.
            int margin = (w - _innerW) / 2;

            var subtitleFont = Theme.FontBody(9.5f);
            int subtitleHeight = string.IsNullOrEmpty(subtitle) ? 0 : Math.Min(S(72),
                TextRenderer.MeasureText(subtitle, subtitleFont, new Size(_innerW, int.MaxValue), TextFormatFlags.WordBreak | TextFormatFlags.NoPrefix).Height + S(4));
            var head = new Panel { Dock = DockStyle.Top, Height = S(54) + subtitleHeight, BackColor = Theme.SURFACE, Padding = new Padding(margin, S(10), margin, S(8)) };
            if (subtitleHeight > 0)
                head.Controls.Add(new Label { UseMnemonic = false, Text = subtitle, Font = subtitleFont, ForeColor = Theme.MUTED, Dock = DockStyle.Top, Height = subtitleHeight, AutoEllipsis = true });
            head.Controls.Add(new Label { UseMnemonic = false, Text = title, Font = Theme.FontHead(13f), ForeColor = Theme.TEXT, Dock = DockStyle.Top, Height = S(30), AutoEllipsis = true });

            Body = new FlowLayoutPanel
            {
                Dock = DockStyle.Fill, FlowDirection = FlowDirection.TopDown, WrapContents = false, AutoScroll = true,
                Padding = new Padding(margin, S(12), 0, S(8)), BackColor = Theme.SURFACE
            };
            _actions = new FlowLayoutPanel
            {
                Dock = DockStyle.Bottom, FlowDirection = FlowDirection.RightToLeft, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink,
                // arah kanan-ke-kiri: Padding.Left ikut ditambahkan ke celah kanan, jadi 0 agar tombol kanan sejajar tepi isi
                Padding = new Padding(0, S(10), margin, S(12)), BackColor = Theme.SURFACE, WrapContents = true
            };
            Theme.DarkScrollbars(Body);
            Controls.Add(Body);
            Controls.Add(new Panel { Dock = DockStyle.Bottom, Height = 1, BackColor = Theme.LINE });
            Controls.Add(_actions);
            Controls.Add(new Panel { Dock = DockStyle.Top, Height = 1, BackColor = Theme.LINE });
            Controls.Add(head);
            ClientSize = new Size(w, Math.Max(1, Math.Min(S(maxHeight), wa.Height - S(60))));
            _maxHeight = maxHeight;
            _head = head;
            Shown += (s, e) => FitHeight(maxHeight, head.Height);
        }

        private readonly int _maxHeight;
        private readonly Panel _head;

        public int InnerWidth => _innerW;

        /// <summary>Sesuaikan tinggi lagi setelah isian ditampilkan/disembunyikan (mis. pilihan "Ukuran lain").</summary>
        public void Refit()
        {
            if (Visible) FitHeight(_maxHeight, _head.Height);
        }

        private void FitHeight(int maxHeight, int headerHeight)
        {
            // isian yang disembunyikan tidak ikut dihitung (dipanggil saat jendela sudah tampil, jadi Visible = keadaan sebenarnya)
            int content = Body.Controls.Cast<Control>().Where(c => c.Visible).Sum(c => c.Height + c.Margin.Vertical) + Body.Padding.Vertical + S(8);
            int want = headerHeight + content + _actions.Height;
            var wa = Screen.FromControl(this).WorkingArea;
            int limit = Math.Max(1, Math.Min(S(maxHeight), wa.Height - S(60)));
            ClientSize = new Size(ClientSize.Width, Math.Clamp(want, Math.Min(S(220), limit), limit));
            if (Bottom > wa.Bottom) Top = Math.Max(wa.Top, wa.Bottom - Height);
        }

        public T Add<T>(T c, int top = 0) where T : Control
        {
            if (c is not (CheckBox or Button)) c.Width = _innerW;
            c.Margin = new Padding(0, S(top), 0, S(6));
            Body.Controls.Add(c);
            return c;
        }

        public Label Label(string text, bool bold = false, Color? color = null, int top = 4)
        {
            var l = new Label
            {
                UseMnemonic = false, Text = text, AutoSize = true, MaximumSize = new Size(_innerW, 0),
                Font = bold ? Theme.FontLabel(10f, FontStyle.Bold) : Theme.FontBody(9.5f), ForeColor = color ?? (bold ? Theme.TEXT : Theme.MUTED)
            };
            return Add(l, top);
        }

        public TextBox Field(string label, string value = "", bool password = false, bool multiline = false, int lines = 4)
        {
            if (!string.IsNullOrEmpty(label)) Label(label);
            var t = new TextBox
            {
                Text = value, Font = Theme.FontBody(10.5f), UseSystemPasswordChar = password, Multiline = multiline,
                ScrollBars = multiline ? ScrollBars.Vertical : ScrollBars.None,
                BackColor = Theme.FIELD, ForeColor = Theme.TEXT, BorderStyle = BorderStyle.FixedSingle
            };
            if (multiline) t.Height = S(22) * lines;
            return Add(t);
        }

        public CheckBox Check(string text, bool value)
        {
            var c = new CheckBox { Text = text, Checked = value, AutoSize = true, Font = Theme.FontBody(10f), ForeColor = Theme.TEXT, MaximumSize = new Size(_innerW, 0) };
            // CheckBox AutoSize tidak membungkus teks: kalimat panjang terpotong di tepi kanan. Bungkus ke beberapa baris.
            int glyph = S(24);
            var line = TextRenderer.MeasureText(text, c.Font, new Size(int.MaxValue, int.MaxValue), TextFormatFlags.SingleLine | TextFormatFlags.NoPrefix);
            if (line.Width + glyph > _innerW)
            {
                var wrapped = TextRenderer.MeasureText(text, c.Font, new Size(_innerW - glyph, int.MaxValue), TextFormatFlags.WordBreak | TextFormatFlags.NoPrefix);
                c.AutoSize = false;
                c.MaximumSize = Size.Empty;
                c.Size = new Size(_innerW, wrapped.Height + S(6));
                c.CheckAlign = ContentAlignment.TopLeft;
                c.TextAlign = ContentAlignment.TopLeft;
            }
            return Add(c);
        }

        public ComboBox Choice(string label, IEnumerable<string> items, int selected = 0)
        {
            if (!string.IsNullOrEmpty(label)) Label(label);
            var c = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Font = Theme.FontBody(10f) };
            Theme.StyleCombo(c);
            c.Items.AddRange(items.Cast<object>().ToArray());
            if (c.Items.Count > 0) c.SelectedIndex = Math.Clamp(selected, 0, c.Items.Count - 1);
            return Add(c);
        }

        public NumericUpDown Number(string label, decimal min, decimal max, decimal value)
        {
            if (!string.IsNullOrEmpty(label)) Label(label);
            var n = new NumericUpDown { Minimum = min, Maximum = max, Value = Math.Clamp(value, min, max), Font = Theme.FontBody(10f), Width = S(140), BackColor = Theme.FIELD, ForeColor = Theme.TEXT, BorderStyle = BorderStyle.FixedSingle };
            Theme.StyleUpDown(n);
            Body.Controls.Add(n); n.Margin = new Padding(0, 0, 0, S(6));
            return n;
        }

        public Button Action(string text, bool primary, Action click, Color? color = null)
        {
            var b = Theme.CreateButton(text, primary, color ?? Theme.ACCENT, S(40));
            b.Margin = new Padding(S(6), 0, 0, 0);
            b.Click += (s, e) => click();
            _actions.Controls.Add(b);
            if (primary && AcceptButton == null) AcceptButton = b;
            return b;
        }

        /// <summary>Baris horizontal untuk beberapa kontrol kecil.</summary>
        public FlowLayoutPanel Row(params Control[] items)
        {
            var r = new FlowLayoutPanel { AutoSize = true, FlowDirection = FlowDirection.LeftToRight, WrapContents = true, MaximumSize = new Size(_innerW, 0) };
            foreach (var c in items) { c.Margin = new Padding(0, 0, S(8), S(4)); r.Controls.Add(c); }
            Body.Controls.Add(r); r.Margin = new Padding(0, 0, 0, S(4));
            return r;
        }

        public Button SmallButton(string text, Action click, Color? color = null)
        {
            var b = Theme.CreateButton(text, false, color ?? Theme.ACCENT, S(34));
            b.Click += (s, e) => click();
            return b;
        }
    }

    /// <summary>Jawaban dialog "Simpan perubahan?" (<see cref="Ui.AskSaveChanges"/>).</summary>
    internal enum SaveChoice { Save, Discard, Cancel }

    /// <summary>Utilitas UI fitur: pilih berkas, minta teks, proses latar dengan progres, pratinjau gambar.</summary>
    internal static class Ui
    {
        private static int S(int v) => Theme.S(v);

        /// <summary>Perlu bertanya sebelum menutup editor? (tidak bila penutupan sudah dibatalkan atau diakhiri Task Manager).</summary>
        public static bool ShouldAskToSave(FormClosingEventArgs e) => !e.Cancel && e.CloseReason != CloseReason.TaskManagerClosing;

        /// <summary>
        /// Dialog seragam semua editor sebelum menutup dokumen yang berubah: Simpan / Jangan simpan / Batal
        /// (Enter = Simpan, Esc = Batal). Tombolnya berlabel kata kerja, jadi artinya tidak bergantung pada "Ya / Tidak".
        /// </summary>
        public static SaveChoice AskSaveChanges(IWin32Window owner, string documentName, string? detail = null, string saveText = "Simpan",
            string? message = null, string title = "Simpan perubahan?")
        {
            using var d = new Dlg(title, "", 470);
            string text = message ?? $"“{documentName}” punya perubahan yang belum disimpan. Kalau tidak disimpan, perubahan itu hilang.";
            if (!string.IsNullOrEmpty(detail)) text += "\n\n" + detail;
            d.Label(text, false, Theme.TEXT, 0);
            var choice = SaveChoice.Cancel;
            d.Action(saveText, true, () => { choice = SaveChoice.Save; d.Close(); });
            d.Action("Jangan simpan", false, () => { choice = SaveChoice.Discard; d.Close(); }, Theme.TEXT);
            d.Action("Batal", false, d.Close, Theme.TEXT);
            d.ShowDialog(owner);
            return choice;
        }

        public const string FilterPdf = "PDF (*.pdf)|*.pdf";
        public const string FilterImages = "Gambar (*.jpg;*.jpeg;*.png;*.bmp;*.webp)|*.jpg;*.jpeg;*.png;*.bmp;*.webp";
        public const string FilterDocs = "Dokumen (*.pdf;*.docx;*.xlsx;*.csv;*.pptx;*.txt)|*.pdf;*.docx;*.xlsx;*.csv;*.pptx;*.txt";
        public const string FilterSheets = "Excel & CSV (*.xlsx;*.csv)|*.xlsx;*.csv";

        public static string? PickFile(IWin32Window owner, string title, string filter)
        {
            using var ofd = new OpenFileDialog { Title = title, Filter = filter + "|Semua berkas (*.*)|*.*" };
            return ofd.ShowDialog(owner) == DialogResult.OK ? ofd.FileName : null;
        }

        public static string[]? PickFiles(IWin32Window owner, string title, string filter)
        {
            using var ofd = new OpenFileDialog { Title = title, Filter = filter + "|Semua berkas (*.*)|*.*", Multiselect = true };
            return ofd.ShowDialog(owner) == DialogResult.OK ? ofd.FileNames : null;
        }

        public static string? AskText(IWin32Window owner, string title, string prompt, bool password = false, string value = "")
        {
            using var d = new Dlg(title, prompt, 440);
            var t = d.Field("", value, password);
            string? result = null;
            d.Action("OK", true, () => { result = t.Text; d.Close(); });
            d.Action("Batal", false, d.Close, Theme.TEXT);
            d.Shown += (s, e) => t.Focus();
            d.ShowDialog(owner);
            return result;
        }

        /// <summary>
        /// Jalankan <paramref name="work"/> di latar dengan jendela progres modal. Pengecualian ditampilkan sebagai pesan
        /// yang ramah. Mengembalikan (berhasil, hasil).
        /// </summary>
        public static (bool ok, T? result) Busy<T>(IWin32Window? owner, string message, Func<Action<int, int>, T> work)
        {
            using var f = new Form
            {
                FormBorderStyle = FormBorderStyle.FixedDialog, ControlBox = false, StartPosition = FormStartPosition.CenterParent,
                ClientSize = new Size(S(420), S(118)), BackColor = Theme.SURFACE, ShowInTaskbar = false, Text = "Depup Office", AutoScaleMode = AutoScaleMode.None
            };
            var lbl = new Label { UseMnemonic = false, Text = message, Font = Theme.FontLabel(10f), ForeColor = Theme.TEXT, Location = new Point(S(20), S(18)), Size = new Size(S(380), S(24)), AutoEllipsis = true };
            var bar = new ProgressBar { Location = new Point(S(20), S(52)), Size = new Size(S(380), S(16)), Style = ProgressBarStyle.Marquee, MarqueeAnimationSpeed = 30 };
            var sub = new Label { UseMnemonic = false, Text = "Diproses di PC ini, tidak diunggah…", Font = Theme.FontBody(8.5f), ForeColor = Theme.MUTED, Location = new Point(S(20), S(78)), Size = new Size(S(380), S(20)) };
            f.Controls.AddRange(new Control[] { lbl, bar, sub });
            T? result = default;
            Exception? err = null;
            bool done = false;
            var progressGate = new object();
            (int Current, int Total) progress = default, shown = default;
            void Progress(int i, int n)
            {
                lock (progressGate) progress = (i, n);
            }
            using var timer = new System.Windows.Forms.Timer { Interval = 80 };
            timer.Tick += (s, e) =>
            {
                (int Current, int Total) next;
                lock (progressGate) next = progress;
                if (next == shown || next.Total <= 0) return;
                shown = next;
                bar.Style = ProgressBarStyle.Continuous;
                bar.Maximum = next.Total;
                bar.Value = Math.Clamp(next.Current, 0, next.Total);
                sub.Text = $"{bar.Value} / {next.Total}";
            };
            f.FormClosing += (_, e) => { if (!done && e.CloseReason == CloseReason.UserClosing) e.Cancel = true; };
            f.Shown += async (s, e) =>
            {
                timer.Start();
                try { result = await Task.Run(() => work(Progress)); }
                catch (Exception ex) { err = ex; }
                finally
                {
                    done = true;
                    if (!f.IsDisposed) { timer.Stop(); f.Close(); }
                }
            };
            f.ShowDialog(owner);
            if (err != null) { ShowError(owner, err); return (false, default); }
            return (done, result);
        }

        public static bool Busy(IWin32Window owner, string message, Action<Action<int, int>> work) =>
            Busy<bool>(owner, message, p => { work(p); return true; }).ok;

        public static void ShowError(IWin32Window? owner, Exception ex)
        {
            string text = ErrorText(ex);
            var inner = ex;
            while (inner is AggregateException ae && ae.InnerException != null) inner = ae.InnerException;
            // salah kata sandi atau link yang tidak bisa dibuka bukan galat aplikasi: tidak perlu dicatat
            if (inner is not (PdfPasswordException or ProtectedDocException or LinkFetch.LinkException))
                AppLog.Write("Ditampilkan ke pengguna: " + text, inner);
            Msg.Show(owner, text, "Depup Office", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }

        /// <summary>Pesan galat untuk pengguna: pesan aplikasi apa adanya, galat .NET diterjemahkan ke kalimat biasa.</summary>
        internal static string ErrorText(Exception ex)
        {
            while (ex is AggregateException ae && ae.InnerException != null) ex = ae.InnerException;
            return ex switch
            {
                PdfPasswordException => ex.Message,
                ProtectedDocException => ex.Message,
                LinkFetch.LinkException => ex.Message,
                PdfException pe => "Struktur PDF tidak bisa dibaca: " + pe.Message,
                _ when ThrownByApp(ex) => ex.Message,
                UnauthorizedAccessException => "Akses berkas ditolak. Tutup berkas di aplikasi lain lalu coba lagi.",
                FileNotFoundException => "Berkas tidak ditemukan. Mungkin sudah dipindah, diganti namanya, atau dihapus.",
                DirectoryNotFoundException => "Folder tidak ditemukan. Mungkin sudah dipindah atau dihapus.",
                PathTooLongException => "Nama folder dan berkas terlalu panjang. Pindahkan berkas ke folder yang lebih pendek.",
                EndOfStreamException => "Berkas rusak atau tidak lengkap.",
                IOException io => IoProblem(io),
                InvalidDataException or System.Xml.XmlException => "Berkas rusak atau isinya tidak bisa dibaca.",
                OutOfMemoryException => "Memori tidak cukup untuk berkas sebesar ini.",
                _ => ex.Message
            };
        }

        /// <summary>
        /// Dilempar oleh kode aplikasi sendiri (mis. "Format berkas Brankas tidak valid."): pesannya sudah ditulis untuk
        /// pengguna, jadi jangan diganti. Pesan dari .NET berbahasa Inggris dan teknis, itu yang diterjemahkan di bawah.
        /// </summary>
        private static bool ThrownByApp(Exception ex) =>
            ex.TargetSite?.Module.Assembly == System.Reflection.Assembly.GetExecutingAssembly();

        /// <summary>Galat baca/tulis Windows sebagai kalimat untuk pengguna.</summary>
        private static string IoProblem(IOException io)
        {
            // HRESULT_FROM_WIN32: 0x8007xxxx, xxxx = kode galat Win32
            int win32 = (io.HResult & unchecked((int)0xFFFF0000)) == unchecked((int)0x80070000) ? io.HResult & 0xFFFF : -1;
            return win32 switch
            {
                0x70 or 0x27 => "Ruang disk penuh. Kosongkan sebagian ruang, lalu coba lagi.",
                0x20 or 0x21 => "Berkas sedang dipakai aplikasi lain. Tutup berkas itu, lalu coba lagi.",
                0x13 => "Disk atau folder tujuan hanya bisa dibaca.",
                0x15 => "Drive tidak siap. Periksa flashdisk atau drive jaringan.",
                0x50 or 0xB7 => "Sudah ada berkas dengan nama yang sama. Pilih nama lain.",
                0x35 or 0x43 or 0x40 => "Lokasi jaringan tidak bisa dijangkau. Periksa koneksi ke folder bersama.",
                _ => "Berkas tidak bisa dibaca atau ditulis. Pastikan tidak sedang dipakai aplikasi lain, lalu coba lagi.",
            };
        }

        /// <summary>Pratinjau gambar dengan tombol aksi opsional.</summary>
        public static void ShowImage(IWin32Window owner, Image img, string title, string? savedPath = null)
        {
            using var d = new Dlg(title, savedPath != null ? "Tersimpan: " + savedPath : "Pratinjau", 760, 760);
            var pb = new PictureBox { Image = img, SizeMode = PictureBoxSizeMode.Zoom, Height = S(460), BackColor = Theme.SURFACE, BorderStyle = BorderStyle.FixedSingle };
            d.Add(pb);
            if (savedPath != null)
            {
                d.Action("Buka folder", false, () => ShellOpen.Reveal(savedPath), Theme.TEXT);
                d.Action("Buka gambar", true, () => ShellOpen.Open(savedPath));
            }
            d.Action("Tutup", savedPath == null, d.Close, Theme.TEXT);
            d.ShowDialog(owner);
        }

        public static string PictureOut(string baseName, string ext)
        {
            string stamp = DateTime.Now.ToString("yyyyMMdd_HHmmss");
            string safe = AppStorage.BaseName(baseName);
            return Path.Combine(AppStorage.PicturesDir, $"{safe}_{stamp}.{ext}");
        }

        /// <summary>
        /// Pustaka Tanda Tangan &amp; Stempel (port SignatureManager.kt): pilih TTD/stempel tersimpan (klik), atau buat baru dari
        /// coretan / foto stempel di kertas putih — opsional disimpan ke pustaka untuk dipakai lagi.
        /// <paramref name="manageOnly"/> = hanya mengelola pustaka (tanpa mengembalikan gambar).
        /// </summary>
        public static Bitmap? PickStamp(IWin32Window owner, string title = "Pustaka tanda tangan & stempel", bool manageOnly = false)
        {
            using var d = new Dlg(title, manageOnly ? "TTD & stempel tersimpan di PC ini (folder privat aplikasi). Klik kanan untuk menghapus."
                : "Klik TTD/stempel tersimpan untuk memakainya, atau gambar yang baru di kotak bawah.", 600, 760);
            Bitmap? result = null;
            var lib = new FlowLayoutPanel { Width = S(552), Height = S(150), AutoScroll = true, BackColor = Theme.SOFT, Padding = new Padding(S(6)), WrapContents = true };
            var empty = new Label { UseMnemonic = false, Text = "Pustaka masih kosong. Simpan TTD atau stempel pertama Anda di bawah.", AutoSize = true, ForeColor = Theme.MUTED, Font = Theme.FontBody(9.5f), Margin = new Padding(S(8)) };
            void Refresh()
            {
                foreach (Control c in lib.Controls.Cast<Control>().ToList()) { lib.Controls.Remove(c); if (c is PictureBox pb) pb.Image?.Dispose(); if (c != empty) c.Dispose(); }
                var items = SignatureLibrary.List();
                if (items.Count == 0) { lib.Controls.Add(empty); return; }
                foreach (var path in items)
                {
                    var img = SignatureLibrary.Load(path);
                    if (img == null) continue;
                    var pb = new PictureBox { Image = img, SizeMode = PictureBoxSizeMode.Zoom, Size = new Size(S(124), S(78)), BackColor = Color.White, Margin = new Padding(S(4)), Cursor = Cursors.Hand };
                    new ToolTip().SetToolTip(pb, Path.GetFileNameWithoutExtension(path) + (manageOnly ? "" : " — klik untuk memakai"));
                    var p = path;
                    if (!manageOnly) pb.Click += (s, e) => { result = SignatureLibrary.Load(p); d.Close(); };
                    var m = new ContextMenuStrip();
                    m.Items.Add("Hapus dari pustaka", null, (s, e) =>
                    {
                        if (Msg.Show(d, $"Pindahkan \"{Path.GetFileNameWithoutExtension(p)}\" dari pustaka ke Recycle Bin?", "Pustaka TTD", MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes) return;
                        if (!SignatureLibrary.Delete(p, d.Handle) && File.Exists(p))
                            Msg.Show(d, "Tanda tangan tidak bisa dihapus. Mungkin berkasnya sedang dipakai aplikasi lain.", "Pustaka TTD", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        Refresh();
                    });
                    pb.ContextMenuStrip = m;
                    lib.Controls.Add(pb);
                }
            }
            d.Label("Tersimpan", bold: true);
            d.Add(lib);
            d.Label("Buat baru — gambar di kotak putih", bold: true, top: S(10));
            var pad = new SignaturePadControl { Height = S(170) };
            d.Add(pad);
            var save = d.Check("Simpan ke pustaka untuk dipakai lagi", true);
            var name = d.Field("Nama (opsional)", "");
            Refresh();

            Bitmap? Keep(Bitmap bmp)
            {
                if (save.Checked || manageOnly) { SignatureLibrary.Save(name.Text, bmp); Refresh(); }
                return bmp;
            }
            d.Action(manageOnly ? "Simpan coretan" : "Pakai coretan", true, () =>
            {
                var bmp = pad.IsEmpty ? null : pad.ToBitmap();
                if (bmp == null) { Theme.Toast(d, "Coretan masih kosong"); return; }
                Keep(bmp);
                if (manageOnly) { bmp.Dispose(); pad.Clear(); name.Text = ""; Theme.Toast(d, "Tersimpan di pustaka"); return; }
                result = bmp; d.Close();
            });
            d.Action("Dari foto stempel / TTD…", false, () =>
            {
                var p = PickFile(d, "Pilih foto stempel / TTD di atas kertas putih", FilterImages);
                if (p == null) return;
                try
                {
                    using var raw = PdfEngine.Decode(p, 1200);
                    var bmp = SignatureLibrary.MakeTransparent(raw);   // latar putih → transparan
                    if (string.IsNullOrWhiteSpace(name.Text)) name.Text = Path.GetFileNameWithoutExtension(p);
                    Keep(bmp);
                    if (manageOnly) { bmp.Dispose(); name.Text = ""; Theme.Toast(d, "Tersimpan di pustaka"); return; }
                    result = bmp; d.Close();
                }
                catch (Exception ex) { ShowError(d, ex); }
            });
            d.Action("Bersihkan", false, () => pad.Clear(), Theme.TEXT);
            d.ShowDialog(owner);
            foreach (Control c in lib.Controls) if (c is PictureBox pb) pb.Image?.Dispose();
            return result;
        }
    }
}
