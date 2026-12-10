using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Windows.Forms;
using DepupOfficeDesktop.Controls;
using DepupOfficeDesktop.Core;

namespace DepupOfficeDesktop.Forms
{
    /// <summary>
    /// Porting menyeluruh dari MainActivity.kt (2.557 baris):
    /// Jendela Utama Desktop Depup Office v2.2.0 dengan 4 Tab Utama (Baca, Tools, Buat, Simpan),
    /// Pencarian Berkas, Drag & Drop PDF/Gambar, 12 Alat PDF & Office, Manajer Folder DepupOffice,
    /// Pembuat & Pemindai QR Code, Tanda Tangan Digital, Ekstrak TTD Transparan, dan Donasi QR.
    /// </summary>
    public partial class MainForm : Form
    {
        private readonly string? _initialFilePath;
        private readonly IDocumentHistoryService _historyService;
        private CancellationTokenSource? _recentLoadCts;
        private int _currentTab = 0; // 0 = Beranda, 1 = Dokumen, 2 = Buat, 3 = Alat, 4 = Saya
        private string _searchQuery = "";

        // Pengaman anti "tab/jendela ganda": klik ganda atau drop ganda tidak boleh membuka berkas dua kali.
        private bool _openingDocument;
        private Panel? _viewerHost;
        private ViewerForm? _activeViewer;
        private bool _actionRunning;
        private long _lastActionTick;
        private string _lastDropKey = "";
        private long _lastDropTick;

        private WorkspaceViewport _contentHost = null!;
        private readonly Dictionary<int, NavItem> _navItems = new();
        private readonly string[] _tabNames = { "Beranda", "Dokumen", "Buat", "Alat", "Pengaturan" };

        public MainForm(string? initialFilePath = null)
        {
            _initialFilePath = initialFilePath;
            _historyService = DocumentHistoryService.CreateDefault();

            // Skala DPI harus ditetapkan sebelum satu pun kontrol dibuat.
            Theme.SetDpi(DeviceDpi);

            Text = Theme.AppName;
            var workArea = Screen.PrimaryScreen?.WorkingArea ?? new Rectangle(0, 0, 1920, 1080);
            Size = new Size(Math.Min(Theme.S(1280), (int)(workArea.Width * 0.92)), Math.Min(Theme.S(840), (int)(workArea.Height * 0.92)));
            MinimumSize = new Size(Math.Min(Theme.S(720), workArea.Width), Math.Min(Theme.S(520), workArea.Height));
            StartPosition = FormStartPosition.CenterScreen;
            AutoScaleMode = AutoScaleMode.None; // ukuran diskalakan manual lewat Theme.S()
            KeyPreview = true;
            BackColor = Theme.BG;
            AllowDrop = true;

            _dragEnterHandler = (s, e) =>
            {
                if (e.Data?.GetData(DataFormats.FileDrop) is string[] files && files.Length > 0 && files.All(AppStorage.IsSupportedDocument))
                    e.Effect = DragDropEffects.Copy;
                else if (LinkFetch.ExtractUrl(e.Data?.GetData(DataFormats.UnicodeText) as string) != null)
                    e.Effect = DragDropEffects.Link;   // link dari browser: Buka dari link
                else
                    e.Effect = DragDropEffects.None;
            };
            DragEnter += _dragEnterHandler;
            _dragDropHandler = (s, e) =>
            {
                if (e.Data?.GetData(DataFormats.FileDrop) is not string[] files || files.Length == 0)
                {
                    if (e.Data?.GetData(DataFormats.UnicodeText) is string dropped && LinkFetch.ExtractUrl(dropped) != null)
                        BeginInvoke(new Action(() => RunGuarded(() => OpenFromLinkFlow(dropped))));
                    return;
                }

                // Satu drop bisa terkirim ke lebih dari satu kontrol / terulang: abaikan drop identik dalam 1,5 detik.
                string key = string.Join("|", files);
                long now = Environment.TickCount64;
                if (key == _lastDropKey && now - _lastDropTick < 1500) return;
                _lastDropKey = key;
                _lastDropTick = now;

                // Jangan membuka dialog modal di dalam callback drag-drop OLE (Explorer ikut terkunci & event bisa ganda).
                BeginInvoke(new Action(() => HandleDroppedFiles(files)));
            };

            DragDrop += _dragDropHandler;

            BuildShell();

            // Susun ulang halaman (dengan jeda singkat) saat lebar area konten berubah: drag, maximize, restore.
            _reflowTimer = new System.Windows.Forms.Timer { Interval = 150 };
            _reflowTimer.Tick += (s, e) =>
            {
                _reflowTimer.Stop();
                if (WantCompactNav() != _compactNav)
                {
                    _reflowOnly = true;
                    try { RebuildShellForDpi(); } finally { _reflowOnly = false; }   // ganti navigasi lebar ↔ ringkas
                }
                else if (Math.Abs(AvailableWidth() - _builtAvailWidth) > 2)
                {
                    _reflowOnly = true;
                    try { RenderCurrentTab(preserveScroll: true); } finally { _reflowOnly = false; }
                }
            };

            // Pindah ke monitor dengan DPI berbeda: hitung ulang seluruh ukuran.
            DpiChanged += (s, e) =>
            {
                Theme.SetDpi(e.DeviceDpiNew);
                BeginInvoke(new Action(RebuildShellForDpi));
            };

            // Ctrl+K memfokuskan kolom pencarian.
            KeyDown += (s, e) =>
            {
                if (e.KeyCode == Keys.Escape && _activeViewer != null)
                {
                    e.SuppressKeyPress = true;
                    CloseEmbeddedViewer();
                    return;
                }
                if (e.Control && e.KeyCode == Keys.K)
                {
                    e.SuppressKeyPress = true;
                    CloseEmbeddedViewer();
                    _searchBox.Input.Focus();
                    _searchBox.Input.SelectAll();
                    return;
                }
                if (e.Control && !e.Alt && !e.Shift && e.KeyCode == Keys.L && _activeViewer == null)
                {
                    e.SuppressKeyPress = true;
                    RunGuarded(() => OpenFromLinkFlow(null));
                    return;
                }
                if (e.Control && !e.Alt && e.KeyCode == Keys.O)
                {
                    e.SuppressKeyPress = true;
                    CloseEmbeddedViewer();
                    RunGuarded(PickAndOpenSupportedFile);
                    return;
                }
                if (e.Control && e.Shift && !e.Alt && e.KeyCode == Keys.S && _activeViewer == null)
                {
                    e.SuppressKeyPress = true;
                    RunGuarded(() => StartScanFlow());
                    return;
                }
                // Zoom tampilan seperti VS Code: Ctrl + / Ctrl − / Ctrl 0 (Reader punya zoom sendiri)
                if (e.Control && !e.Alt && _activeViewer == null)
                {
                    if (e.KeyCode is Keys.Oemplus or Keys.Add) { e.SuppressKeyPress = true; ChangeZoom(Theme.NextZoom(+1)); }
                    else if (e.KeyCode is Keys.OemMinus or Keys.Subtract) { e.SuppressKeyPress = true; ChangeZoom(Theme.NextZoom(-1)); }
                    else if (e.KeyCode is Keys.D0 or Keys.NumPad0) { e.SuppressKeyPress = true; ChangeZoom(Theme.DefaultZoom); }
                }
                if (e.Modifiers == Keys.None && _activeViewer == null && !_searchBox.Input.Focused &&
                    _contentHost.ScrollByKey(e.KeyCode))
                    e.SuppressKeyPress = true;
            };

            Shown += (s, e) =>
            {
                SelectTab(TAB_HOME, force: true);
                if (!string.IsNullOrWhiteSpace(_initialFilePath) && File.Exists(_initialFilePath))
                    OpenDocument(_initialFilePath);
                // dokumen yang belum sempat disimpan saat aplikasi tertutup tidak normal
                BeginInvoke(new Action(OfferRecovery));
            };
            // berkas dari proses kedua yang tiba saat dialog terbuka: dibuka setelah jendela utama aktif lagi (lihat OpenAfter)
            Activated += (_, _) => { if (_pendingOpen != null) BeginInvoke(new Action(OpenPendingFromOtherInstance)); };
        }

        // ================= ALUR FITUR & DIALOG LENGKAP =================

        private void HandleDroppedFiles(string[] files)
        {
            if (files.Any(file => !AppStorage.IsSupportedDocument(file)))
            {
                string unsupported = files.First(file => !AppStorage.IsSupportedDocument(file));
                Theme.Toast(this, AppStorage.UnsupportedDocumentMessage(unsupported));
            }
            else if (files.Length == 1)
            {
                OpenDocument(files[0]);
            }
            else if (files.All(file => new[] { ".jpg", ".jpeg", ".png", ".bmp" }.Contains(Path.GetExtension(file), StringComparer.OrdinalIgnoreCase)))
            {
                RunGuarded(() => StartScanFlow(files));
            }
            else
            {
                Theme.Toast(this, "Seret satu berkas untuk dibuka, atau pilih beberapa gambar untuk dijadikan PDF.");
            }
        }

        /// <summary>
        /// Jalankan aksi kartu/tombol sekali saja: abaikan klik berikutnya selama aksi berjalan
        /// atau dalam 600 ms setelahnya (klik ganda).
        /// </summary>
        private void RunGuarded(Action action)
        {
            if (_actionRunning) return;
            if (Environment.TickCount64 - _lastActionTick < 600) return;
            _actionRunning = true;
            try { action(); }
            finally
            {
                _actionRunning = false;
                _lastActionTick = Environment.TickCount64;
            }
        }

        private void PickAndOpenFile(string filter)
        {
            using var ofd = new OpenFileDialog
            {
                Title = "Pilih dokumen untuk dibuka",
                Filter = filter
            };
            if (ofd.ShowDialog(this) == DialogResult.OK)
            {
                if (!AppStorage.IsSupportedDocument(ofd.FileName))
                    Theme.Toast(this, AppStorage.UnsupportedDocumentMessage(ofd.FileName));
                else
                    OpenDocument(ofd.FileName);
            }
        }

        private void PickAndOpenSupportedFile()
        {
            using var ofd = new OpenFileDialog
            {
                Title = "Pilih dokumen untuk dibuka",
                Filter = AppStorage.DocumentPickerFilter
            };
            if (ofd.ShowDialog(this) == DialogResult.OK)
                OpenDocument(ofd.FileName);
        }

        private async void OpenDocument(string filePath)
        {
            // Sedang membuka satu berkas (termasuk saat menunggu riwayat tersimpan): tolak permintaan kedua.
            if (_openingDocument) return;
            filePath = Path.GetFullPath(filePath);

            if (!AppStorage.IsSupportedDocument(filePath))
            {
                Theme.Toast(this, AppStorage.UnsupportedDocumentMessage(filePath));
                return;
            }
            if (!File.Exists(filePath))
            {
                Theme.Toast(this, "Berkas tidak ditemukan");
                return;
            }

            // Dokumen Terlindungi DepUp (sampul + AES-256-GCM): dibuka di Reader mode aman.
            if (ProtectedDoc.IsProtected(filePath))
            {
                _openingDocument = true;
                try { await OpenProtectedDocumentAsync(filePath); }
                catch (Exception ex) { Msg.Show(this, $"Dokumen terlindungi tidak dapat dibuka:\n{ex.Message}", "Depup Office", MessageBoxButtons.OK, MessageBoxIcon.Warning); }
                finally { _openingDocument = false; _lastActionTick = Environment.TickCount64; }
                if (!IsDisposed && !Disposing) RenderCurrentTab();
                return;
            }

            _openingDocument = true;
            try
            {
                if (!IsDisposed && !Disposing) await ShowViewerEmbeddedAsync(filePath);
            }
            catch (Exception ex)
            {
                // berkas rusak / format tidak terbaca: jangan sampai menutup aplikasi
                if (!IsDisposed && !Disposing)
                {
                    CloseEmbeddedViewer();
                    Msg.Show(this, $"Berkas tidak dapat dibuka:\n{Path.GetFileName(filePath)}\n\n{ex.Message}", "Depup Office", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
            }
            finally
            {
                _openingDocument = false;
                _lastActionTick = Environment.TickCount64;
            }
            if (!IsDisposed && !Disposing) RenderCurrentTab(preserveScroll: true);
        }

        /// <summary>
        /// Tampilkan Reader DI DALAM jendela utama (menutupi area konten), bukan sebagai jendela kedua.
        /// Task selesai saat Reader ditutup.
        /// </summary>
        private async Task ShowViewerEmbeddedAsync(string filePath, ViewerOptions? options = null)
        {
            bool trackOpenedFile = options == null;
            Task recording = Task.CompletedTask;
            options ??= new ViewerOptions
            {
                BookmarkChanged = async (path, value) =>
                {
                    await recording;
                    return await _historyService.SetBookmarkedAsync(path, value);
                },
                Rename = async path =>
                {
                    await recording;
                    return !IsDisposed && !Disposing && ShowRenameDialog(path);
                }
            };
            var tcs = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
            var viewer = new ViewerForm(filePath, options)
            {
                TopLevel = false,
                FormBorderStyle = FormBorderStyle.None,
                MinimumSize = Size.Empty,
                Dock = DockStyle.Fill
            };
            var host = new Panel { Dock = DockStyle.Fill, BackColor = Theme.BG };
            host.Controls.Add(viewer);
            _rightHost.Controls.Add(host);
            _rightHost.Controls.SetChildIndex(host, 0); // paling depan: menutupi halaman di belakangnya
            _contentHost.Hide();
            _viewerHost = host;
            _activeViewer = viewer;

            if (trackOpenedFile)
                viewer.DocumentReady += () => recording = RecordOpenedHistoryAsync(filePath);
            viewer.FormClosed += (s, e) =>
            {
                _activeViewer = null;
                _viewerHost = null;
                _rightHost.Controls.Remove(host);
                host.Dispose();
                if (!Disposing && !IsDisposed) _contentHost.Show();
                if (_navItems.TryGetValue(_currentTab, out var nav) && !nav.IsDisposed) nav.Focus();
                tcs.TrySetResult();
            };
            try { viewer.Show(); }
            catch
            {
                _activeViewer = null;
                _viewerHost = null;
                host.Dispose();
                if (!Disposing && !IsDisposed) _contentHost.Show();
                throw;
            }
            await tcs.Task;
            await recording;
        }

        private async Task RecordOpenedHistoryAsync(string path)
        {
            AppStorage.AddRecent(path);
            try { await Task.Run(() => _historyService.RecordOpenedAsync(path)); }
            catch (Exception ex)
            {
                if (!IsDisposed && !Disposing) Theme.Toast(this, $"Riwayat lokal tidak dapat diperbarui: {ex.Message}");
            }
        }

        private void CloseEmbeddedViewer() => _activeViewer?.Close();

        /// <summary>Sedang menutup semua editor sebelum jendela ini ditutup.</summary>
        private bool _closingEditors;

        protected override void OnFormClosing(FormClosingEventArgs e)
        {
            // editor punya jendela sendiri: tutup dulu (masing-masing menawarkan simpan), jendela ini menyusul
            if (e.CloseReason == CloseReason.UserClosing && EditorWindows.Any)
            {
                e.Cancel = true;
                if (!_closingEditors) BeginInvoke(new Action(CloseEditorsThenExit));
                return;
            }
            base.OnFormClosing(e);
            if (e.Cancel) return;
            // Windows dimatikan atau aplikasi ditutup paksa: editor ikut hilang, jadi salinan pemulihannya ditulis sekarang
            if (EditorWindows.Any && AppStorage.Config.AutoRecover) EditorWindows.FlushRecovery();
            CloseEmbeddedViewer();
        }

        private async void CloseEditorsThenExit()
        {
            if (_closingEditors || IsDisposed) return;
            _closingEditors = true;
            bool closed;
            try { closed = await EditorWindows.CloseAllAsync(); }
            finally { _closingEditors = false; }
            if (closed && !IsDisposed) Close();
        }

        /// <summary>
        /// Buka editor di jendela sendiri: jendela utama tetap bisa dipakai. Daftar berkas di sini disegarkan setiap dokumen
        /// tersimpan dan setelah editor ditutup; <paramref name="also"/> ikut dipanggil pada saat yang sama.
        /// </summary>
        internal void ShowEditor(Form editor, Action? also = null) => EditorWindows.Show(editor, this, () =>
        {
            also?.Invoke();
            RefreshAfterEditor();
        });

        private void RefreshAfterEditor()
        {
            if (IsDisposed || Disposing || _closingEditors) return;
            RenderCurrentTab(preserveScroll: true);
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                if (_themeChanged != null) Theme.Changed -= _themeChanged;
                _recentLoadCts?.Cancel();
                _recentLoadCts?.Dispose();
                _recentLoadCts = null;
                _searchTimer.Dispose();
                _reflowTimer?.Dispose();
                _navTips.Dispose();
            }
            base.Dispose(disposing);
        }

        private void EditDocument(string filePath)
        {
            // sudah disunting di jendela lain: majukan jendela itu, jangan dibuka dua kali
            if (EditorWindows.Activate(filePath)) return;
            string ext = Path.GetExtension(filePath).ToLowerInvariant();
            Form? editor = ext switch
            {
                ".docx" or ".doc" => new DocEditorForm(filePath),
                ".xlsx" or ".xls" or ".csv" => new SheetEditorForm(filePath),
                ".pptx" => new SlideEditorForm(filePath),
                _ => null
            };
            if (editor != null)
            {
                ShowEditor(editor);
                return;
            }
            OpenDocument(filePath);
            RenderCurrentTab();
        }

        private bool ShowRenameDialog(string filePath)
        {
            using var dlg = new Form
            {
                Text = "Ubah nama berkas",
                Size = new Size(420, 180),
                StartPosition = FormStartPosition.CenterParent,
                FormBorderStyle = FormBorderStyle.FixedDialog,
                MaximizeBox = false,
                MinimizeBox = false,
                BackColor = Theme.SURFACE
            };
            var lbl = new Label { Text = "Nama berkas baru:", Location = new Point(18, 18), AutoSize = true, Font = Theme.FontLabel(9.5f) };
            var txt = new TextBox { Text = Path.GetFileNameWithoutExtension(filePath), Location = new Point(18, 46), Width = 365, Font = Theme.FontBody(10f) };
            var btn = Theme.CreateButton("Simpan nama", true, Theme.ACCENT, 36, 140);
            btn.Location = new Point(243, 86);
            bool succeeded = false;
            btn.Click += async (s, e) =>
            {
                string? renamed = AppStorage.RenameFile(filePath, txt.Text);
                if (renamed == null)
                {
                    Theme.Toast(dlg, "Nama tidak dapat disimpan. Periksa nama atau pilih nama lain.");
                    return;
                }
                succeeded = true;
                btn.Enabled = false;
                try
                {
                    if (!await _historyService.UpdatePathAsync(filePath, renamed))
                        await _historyService.RecordOpenedAsync(renamed);
                }
                catch (Exception ex)
                {
                    Theme.Toast(this, $"Nama berubah, tetapi riwayat gagal diperbarui: {ex.Message}");
                }
                if (!dlg.IsDisposed) dlg.Close();
                if (_activeViewer == null && !IsDisposed) RenderCurrentTab(preserveScroll: true);
            };
            dlg.AcceptButton = btn;
            dlg.Controls.AddRange(new Control[] { lbl, txt, btn });
            ShowScaledDialog(dlg);
            return succeeded;
        }

        private void StartPdfEditorFlow() => StartPdfEditorFlow(annotate: false);

        private void StartPdfEditorFlow(bool annotate)
        {
            using var ofd = new OpenFileDialog
            {
                Title = annotate ? "Pilih PDF untuk diberi anotasi" : "Pilih PDF atau gambar untuk diedit",
                Filter = annotate ? Ui.FilterPdf : "PDF / Gambar (*.pdf;*.jpg;*.jpeg;*.png;*.bmp)|*.pdf;*.jpg;*.jpeg;*.png;*.bmp"
            };
            if (ofd.ShowDialog(this) == DialogResult.OK)
                OpenPdfEditor(ofd.FileName, annotate);
        }

        internal void OpenPdfEditor(string path, bool annotate = false)
        {
            if (EditorWindows.Activate(path)) return;
            var editor = new PdfEditorForm(path, this, annotate);
            if (!editor.Ready)
            {
                editor.Dispose();
                return;
            }
            // editor memberi tahu lokasi simpan sendiri (dialog/notifikasi); daftar berkas di sini ikut disegarkan
            ShowEditor(editor);
        }

        private void QuickProcessDroppedFiles(string[] files)
        {
            string first = files[0];
            string mime = AppStorage.MimeByName(first);
            if (mime.StartsWith("image/"))
            {
                string outPdf = AppStorage.NewOut("gambar", "pdf");
                var pictures = files.Where(file => AppStorage.MimeByName(file).StartsWith("image/")).ToList();
                if (!Ui.Busy(this, "Menggabungkan gambar ke PDF…", progress => PdfEngine.ImagesToPdf(pictures, outPdf, progress: progress))) return;
                AppStorage.AddRecent(outPdf);
                AppStorage.SetLastJob("Gambar ke PDF", outPdf);
                ShowOperationResultDialog("PDF dibuat dari gambar", outPdf);
                RenderCurrentTab();
                return;
            }
            if (mime != AppStorage.MIME_PDF)
            {
                OpenDocument(first);
                return;
            }

            // Dlg: tinggi mengikuti isi & skala layar (dulu 420×310 px tetap sehingga tombol terakhir terpotong)
            Action? chosen = null;
            using var dlg = new Dlg("Olah berkas PDF", Path.GetFileName(first), 500);
            // daftar berikon seperti menu Alat (ikon & warna sama), bukan tombol berlabel emoji
            ListRow Act(string styleKey, string title, string sub, Action act)
            {
                var (icon, fg, bg) = StyleFor(styleKey) ?? (CardIcon.Pdf, Theme.RED, Theme.RED_BG);
                var r = new ListRow { Icon = icon, IconFg = fg, IconBg = bg, Title = title, Subtitle = sub };
                r.Click += (s, e) => { chosen = act; dlg.Close(); };
                return r;
            }
            dlg.Add(CreateListCard(dlg.InnerWidth, new[]
            {
                Act("", "Buka di Pembaca", "Baca, cari teks, dan cetak", () => OpenDocument(first)),
                Act("Pisah PDF", "Pisah halaman", "Ambil halaman tertentu menjadi PDF baru", () => SplitPdfFlowForFile(first)),
                Act("Kompres PDF presisi", "Kompres ukuran", "Perkecil berkas, mis. untuk unggahan SSCASN / CPNS", () => CompressPdfFlowForFile(first)),
                Act("PDF ke JPG", "Simpan halaman sebagai JPG", "Setiap halaman menjadi satu gambar", () =>
                {
                    if (!PdfEngine.EnsureUnlocked(this, first)) return;
                    var (ok, n) = Ui.Busy(this, "Mengekspor halaman PDF ke JPG…",
                        progress => PdfEngine.ToJpg(first, AppStorage.BaseName(Path.GetFileName(first)), progress));
                    if (!ok) return;
                    Msg.Saved(this, "PDF ke JPG", $"{n} halaman disimpan sebagai JPG di:\n{AppStorage.PicturesDir}", AppStorage.PicturesDir);
                }),
                Act("Tanda tangan PDF", "Bubuhkan tanda tangan", "Tempel tanda tangan dari pustaka atau gambar", () => SignPdfForFile(first)),
            }), 0);
            dlg.Action("Batal", false, dlg.Close, Theme.TEXT);

            dlg.ShowDialog(this);
            chosen?.Invoke();   // jalankan setelah dialog pilihan tertutup
        }

        // --- 1. Gabung PDF ---
        private void MergePdfFlow()
        {
            using var ofd = new OpenFileDialog
            {
                Title = "Pilih minimal 2 berkas PDF untuk digabungkan",
                Multiselect = true,
                Filter = "Berkas PDF (*.pdf)|*.pdf"
            };
            if (ofd.ShowDialog(this) != DialogResult.OK || ofd.FileNames.Length < 2)
            {
                if (ofd.FileNames.Length == 1) Theme.Toast(this, "Pilih minimal 2 berkas PDF untuk digabungkan");
                return;
            }

            var list = ofd.FileNames.ToList();
            foreach (string pdf in list)
                if (!PdfEngine.EnsureUnlocked(this, pdf)) return;
            using var dlg = new Form
            {
                Text = "Urutan penggabungan PDF",
                Size = new Size(520, 420),
                StartPosition = FormStartPosition.CenterParent,
                FormBorderStyle = FormBorderStyle.FixedDialog,
                MaximizeBox = false,
                MinimizeBox = false,
                BackColor = Theme.SURFACE
            };

            var lb = new ListBox { Location = new Point(20, 44), Size = new Size(460, 240), Font = Theme.FontBody(10f) };
            void RebuildList()
            {
                lb.Items.Clear();
                for (int i = 0; i < list.Count; i++)
                    lb.Items.Add($"{i + 1}. {Path.GetFileName(list[i])}");
            }
            RebuildList();

            dlg.Controls.Add(new Label { Text = "Atur urutan berkas PDF dari atas ke bawah:", Font = Theme.FontLabel(9.5f), Location = new Point(20, 16), AutoSize = true });

            var btnUp = Theme.CreateButton("↑ Naik", false, Theme.TEXT, 36, 90);
            btnUp.Location = new Point(20, 296);
            btnUp.Click += (s, e) =>
            {
                int i = lb.SelectedIndex;
                if (i > 0) { (list[i - 1], list[i]) = (list[i], list[i - 1]); RebuildList(); lb.SelectedIndex = i - 1; }
            };

            var btnDown = Theme.CreateButton("↓ Turun", false, Theme.TEXT, 36, 90);
            btnDown.Location = new Point(118, 296);
            btnDown.Click += (s, e) =>
            {
                int i = lb.SelectedIndex;
                if (i >= 0 && i < list.Count - 1) { (list[i + 1], list[i]) = (list[i], list[i + 1]); RebuildList(); lb.SelectedIndex = i + 1; }
            };

            var btnMerge = Theme.CreateButton("Gabungkan PDF", true, Theme.ACCENT, 38, 250);
            btnMerge.Location = new Point(230, 295);
            btnMerge.Click += (s, e) =>
            {
                string outPdf = AppStorage.NewOut("gabung", "pdf");
                if (!Ui.Busy(dlg, "Menggabungkan PDF…", _ =>
                {
                    try { PdfToolsX.MergeAny(list, outPdf); } catch (PdfException) { PdfEngine.Merge(list, outPdf); }
                })) return;
                AppStorage.AddRecent(outPdf);
                AppStorage.SetLastJob("Gabung PDF", outPdf);
                dlg.Close();
                ShowOperationResultDialog("PDF berhasil digabungkan", outPdf);
                RenderCurrentTab();
            };

            dlg.Controls.AddRange(new Control[] { lb, btnUp, btnDown, btnMerge });
            ShowScaledDialog(dlg);
        }

        // --- 2. Pisah PDF ---
        private void SplitPdfFlow()
        {
            using var ofd = new OpenFileDialog { Title = "Pilih berkas PDF untuk dipisah", Filter = "Berkas PDF (*.pdf)|*.pdf" };
            if (ofd.ShowDialog(this) == DialogResult.OK)
                SplitPdfFlowForFile(ofd.FileName);
        }

        private void SplitPdfFlowForFile(string pdfPath)
        {
            if (!PdfEngine.EnsureUnlocked(this, pdfPath)) return;
            int pages = PdfEngine.PageCount(pdfPath);
            using var dlg = new Form
            {
                Text = "Pratinjau & pisah PDF",
                Size = new Size(440, 270),
                StartPosition = FormStartPosition.CenterParent,
                FormBorderStyle = FormBorderStyle.FixedDialog,
                MaximizeBox = false,
                MinimizeBox = false,
                BackColor = Theme.SURFACE
            };

            dlg.Controls.Add(new Label { Text = $"{Path.GetFileName(pdfPath)} (Total: {pages} halaman)", Font = Theme.FontLabel(10f), Location = new Point(20, 18), AutoSize = true });
            dlg.Controls.Add(new Label { Text = "Dari halaman:", Font = Theme.FontBody(9.5f), Location = new Point(20, 58), AutoSize = true });
            var numFrom = new NumericUpDown { Minimum = 1, Maximum = pages, Value = 1, Location = new Point(140, 56), Width = 100 };
            Theme.StyleUpDown(numFrom);

            dlg.Controls.Add(new Label { Text = "Sampai halaman:", Font = Theme.FontBody(9.5f), Location = new Point(20, 98), AutoSize = true });
            var numTo = new NumericUpDown { Minimum = 1, Maximum = pages, Value = pages, Location = new Point(140, 96), Width = 100 };
            Theme.StyleUpDown(numTo);

            var btnSplit = Theme.CreateButton("Pisahkan halaman", true, Theme.ACCENT, 40, 380);
            btnSplit.Location = new Point(20, 152);
            btnSplit.Click += (s, e) =>
            {
                int f = (int)numFrom.Value;
                int t = (int)numTo.Value;
                if (f > t) { Theme.Toast(dlg, "Rentang halaman tidak valid"); return; }
                string outPdf = AppStorage.NewOut($"pisah_{f}-{t}", "pdf");
                if (!Ui.Busy(dlg, "Memisahkan halaman PDF…", _ =>
                {
                    try { PdfToolsX.SplitLossless(pdfPath, f, t, outPdf); } catch (PdfException) { PdfEngine.Split(pdfPath, f, t, outPdf); }
                })) return;
                AppStorage.AddRecent(outPdf);
                AppStorage.SetLastJob("Pisah PDF", outPdf);
                dlg.Close();
                ShowOperationResultDialog("PDF berhasil dipisah", outPdf);
                RenderCurrentTab();
            };

            dlg.Controls.AddRange(new Control[] { numFrom, numTo, btnSplit });
            ShowScaledDialog(dlg);
        }

        // --- 3. Susun & Hapus Halaman PDF ---
        private void OrganizePdfFlow()
        {
            using var ofd = new OpenFileDialog { Title = "Pilih berkas PDF untuk disusun", Filter = "Berkas PDF (*.pdf)|*.pdf" };
            if (ofd.ShowDialog(this) != DialogResult.OK) return;

            string pdfPath = ofd.FileName;
            if (!PdfEngine.EnsureUnlocked(this, pdfPath)) return;
            int total = PdfEngine.PageCount(pdfPath);
            var pageOrder = Enumerable.Range(0, total).ToList();
            var rotations = new Dictionary<int, int>();

            using var dlg = new Form
            {
                Text = "Kelola & susun ulang halaman PDF",
                Size = new Size(540, 440),
                StartPosition = FormStartPosition.CenterParent,
                FormBorderStyle = FormBorderStyle.FixedDialog,
                MaximizeBox = false,
                MinimizeBox = false,
                BackColor = Theme.SURFACE
            };

            dlg.Controls.Add(new Label { Text = $"Susun urutan, putar 90°, atau hapus halaman ({Path.GetFileName(pdfPath)}):", Font = Theme.FontLabel(9.5f), Location = new Point(20, 16), AutoSize = true });
            var lb = new ListBox { Location = new Point(20, 44), Size = new Size(480, 250), Font = Theme.FontBody(10f) };

            void RefreshItems()
            {
                lb.Items.Clear();
                for (int i = 0; i < pageOrder.Count; i++)
                {
                    int orig = pageOrder[i];
                    int rot = rotations.TryGetValue(orig, out int r) ? r : 0;
                    lb.Items.Add($"Urutan {i + 1}  ←  halaman asli #{orig + 1}" + (rot > 0 ? $" (Putar {rot}°)" : ""));
                }
            }
            RefreshItems();

            var bUp = Theme.CreateButton("↑ Naik", false, Theme.TEXT, 34, 85);
            bUp.Location = new Point(20, 306);
            bUp.Click += (s, e) =>
            {
                int i = lb.SelectedIndex;
                if (i > 0) { (pageOrder[i - 1], pageOrder[i]) = (pageOrder[i], pageOrder[i - 1]); RefreshItems(); lb.SelectedIndex = i - 1; }
            };

            var bDown = Theme.CreateButton("↓ Turun", false, Theme.TEXT, 34, 85);
            bDown.Location = new Point(112, 306);
            bDown.Click += (s, e) =>
            {
                int i = lb.SelectedIndex;
                if (i >= 0 && i < pageOrder.Count - 1) { (pageOrder[i + 1], pageOrder[i]) = (pageOrder[i], pageOrder[i + 1]); RefreshItems(); lb.SelectedIndex = i + 1; }
            };

            var bRot = Theme.CreateButton("↻ Putar 90°", false, Theme.ACCENT, 34, 105);
            bRot.Location = new Point(204, 306);
            bRot.Click += (s, e) =>
            {
                int i = lb.SelectedIndex;
                if (i >= 0)
                {
                    int orig = pageOrder[i];
                    rotations[orig] = ((rotations.TryGetValue(orig, out int r) ? r : 0) + 90) % 360;
                    RefreshItems();
                    lb.SelectedIndex = i;
                }
            };

            var bDel = Theme.CreateButton("Hapus halaman", false, Theme.RED, 34, 105);
            bDel.Location = new Point(316, 306);
            bDel.Click += (s, e) =>
            {
                int i = lb.SelectedIndex;
                if (i >= 0 && pageOrder.Count > 1) { pageOrder.RemoveAt(i); RefreshItems(); }
            };

            var bSave = Theme.CreateButton("Simpan PDF baru", true, Theme.ACCENT, 40, 480);
            bSave.Location = new Point(20, 350);
            bSave.Click += (s, e) =>
            {
                string outPdf = AppStorage.NewOut("susun_" + AppStorage.BaseName(Path.GetFileName(pdfPath)), "pdf");
                if (!Ui.Busy(dlg, "Menyusun halaman PDF…", _ =>
                {
                    try { PdfToolsX.OrganizeLossless(pdfPath, pageOrder, rotations, outPdf); }
                    catch (PdfException) { PdfEngine.OrganizePdf(pdfPath, pageOrder, rotations, outPdf); }
                })) return;
                AppStorage.AddRecent(outPdf);
                AppStorage.SetLastJob("Susun PDF", outPdf);
                dlg.Close();
                ShowOperationResultDialog("PDF berhasil disusun ulang", outPdf);
                RenderCurrentTab();
            };

            dlg.Controls.AddRange(new Control[] { lb, bUp, bDown, bRot, bDel, bSave });
            ShowScaledDialog(dlg);
        }

        // --- 4. Sedot Foto PDF ---
        private void ExtractPdfImagesFlow()
        {
            using var ofd = new OpenFileDialog { Title = "Pilih PDF untuk diekstrak gambarnya", Filter = "Berkas PDF (*.pdf)|*.pdf" };
            if (ofd.ShowDialog(this) != DialogResult.OK) return;
            if (!PdfEngine.EnsureUnlocked(this, ofd.FileName)) return;
            string path = ofd.FileName;
            var (ok, count) = Ui.Busy(this, "Mengambil gambar asli di PDF…",
                progress => PdfToolsX.ExtractEmbeddedImages(path, AppStorage.PicturesDir, AppStorage.BaseName(path), progress));
            if (ok) ShowExportedImages(count, "gambar dari PDF");
        }

        // --- 5. Kompres PDF Target SSCASN / CPNS ---
        private void CompressPdfFlow()
        {
            using var ofd = new OpenFileDialog { Title = "Pilih berkas PDF untuk dikompres", Filter = "Berkas PDF (*.pdf)|*.pdf" };
            if (ofd.ShowDialog(this) == DialogResult.OK)
                CompressPdfFlowForFile(ofd.FileName);
        }

        private void CompressPdfFlowForFile(string pdfPath)
        {
            if (!PdfEngine.EnsureUnlocked(this, pdfPath)) return;
            long before = new FileInfo(pdfPath).Length;

            // Batas unggah berbeda di tiap seleksi (SSCASN/CPNS, BUMN, kampus) dan bisa berubah tiap tahun:
            // pilihan umum ditambah ukuran sendiri. Pilihan terakhir diingat.
            int[] presets = { 200, 500, 1000, 2000 };
            const int Custom = 4, NoTarget = 5;
            int last = AppStorage.Config.CompressTargetKb;
            int found = Array.IndexOf(presets, last);
            int initial = last <= 0 ? NoTarget : found >= 0 ? found : Custom;

            using var d = new Dlg("Kompres PDF", $"{Path.GetFileName(pdfPath)} • {AppStorage.FmtSize(before)}", 480);
            var target = d.Choice("Ukuran hasil", new[]
            {
                "Maksimal 200 KB", "Maksimal 500 KB", "Maksimal 1 MB", "Maksimal 2 MB", "Ukuran lain…", "Tanpa target, pilih tingkat kompresi"
            }, initial);
            var customLabel = d.Label("Ukuran maksimal (KB)");
            var custom = d.Number("", 30, 100_000, last > 0 ? last : 300);
            // berkas yang sudah memenuhi batas tidak berubah sama sekali: beri tahu sebelum pengguna menekan Kompres
            var alreadyUnder = d.Label("", color: Theme.AMBER, top: 0);
            var levelLabel = d.Label("Tingkat kompresi");
            var level = d.Choice("", new[] { "Ringan, kualitas terjaga", "Sedang", "Tinggi, ukuran terkecil" }, Math.Clamp(AppStorage.Config.CompressLevel, 0, 2));
            d.Label("Batas ukuran unggah bisa berbeda di tiap seleksi. Periksa pengumuman resminya, lalu pilih atau isi ukurannya.", top: 8);
            int? LimitOf(int i) => i == NoTarget ? null : i == Custom ? (int)custom.Value : presets[Math.Clamp(i, 0, presets.Length - 1)];
            bool Under(int? kb) => kb is int k && before <= k * 1000L;
            void Sync()
            {
                int i = target.SelectedIndex;
                customLabel.Visible = custom.Visible = i == Custom;
                levelLabel.Visible = level.Visible = i == NoTarget;
                int? kb = LimitOf(i);
                alreadyUnder.Visible = Under(kb);
                if (kb is int limit)
                    alreadyUnder.Text = $"Berkas ini sudah di bawah {LimitText(limit)}, jadi tidak perlu dikompres. Pilih batas yang lebih kecil bila perlu.";
                d.Refit();
            }
            target.SelectedIndexChanged += (s, e) => Sync();
            custom.ValueChanged += (s, e) => Sync();
            // disembunyikan saat Load (setelah semua isian punya handle): isian yang handle-nya baru dibuat belakangan
            // bisa berpindah urutan di FlowLayoutPanel, mis. kotak angka muncul di atas labelnya
            d.Load += (s, e) => Sync();

            d.Action("Kompres", true, () =>
            {
                int i = target.SelectedIndex;
                int? limitKb = LimitOf(i);
                int lvl = Math.Clamp(level.SelectedIndex, 0, 2);
                AppStorage.Config.CompressTargetKb = limitKb ?? 0;
                AppStorage.Config.CompressLevel = lvl;
                AppStorage.SaveConfig();
                d.Close();
                // hasilnya akan sama persis dengan berkas asli: jangan buat salinan kembar di Hasil olahan
                if (Under(limitKb))
                {
                    Theme.Toast(this, $"{Path.GetFileName(pdfPath)} sudah di bawah {LimitText(limitKb!.Value)}. Berkas tidak diubah.");
                    return;
                }

                // Portal unggah menghitung 1 KB sebagai 1000 atau 1024 byte. Target dihitung dengan 1000 byte
                // supaya hasilnya lolos di keduanya (mesin kompres memakai 1 KB = 1024 byte).
                int? engineKb = limitKb is int kb ? Math.Max(1, (int)(kb * 1000L / 1024)) : null;
                string outPdf = AppStorage.NewOut("kompres", "pdf");
                if (!Ui.Busy(this, "Mengompres PDF…", progress =>
                {
                    if (engineKb is int ekb) PdfEngine.CompressToTarget(pdfPath, ekb, outPdf, progress);
                    else PdfEngine.Compress(pdfPath, lvl, outPdf, progress);
                })) return;

                long after = new FileInfo(outPdf).Length;
                AppStorage.AddRecent(outPdf);
                AppStorage.SetLastJob("Kompres PDF", outPdf);
                string detail = $"Sebelum: {AppStorage.FmtSize(before)}  →  Sesudah: {AppStorage.FmtSize(after)}";
                if (limitKb is int limit && after > limit * 1000L)
                    detail += $"\nUkuran terkecil masih di atas batas {LimitText(limit)}. Coba pisah PDF menjadi beberapa berkas.";
                else if (after == before) detail += "\nUkuran asli dipertahankan.";
                ShowOperationResultDialog("Hasil kompresi PDF", outPdf, detail);
                RenderCurrentTab();
            });
            d.Action("Batal", false, d.Close, Theme.TEXT);
            d.ShowDialog(this);

            static string LimitText(int kb) => kb >= 1000 && kb % 1000 == 0 ? $"{kb / 1000} MB" : $"{kb} KB";
        }

        // --- 7. Konversi Massal (Batch) ---
        private void BatchImagesToPdfFlow()
        {
            using var ofd = new OpenFileDialog
            {
                Title = "Pilih foto-foto untuk dijadikan PDF terpisah",
                Multiselect = true,
                Filter = "Gambar (*.jpg;*.jpeg;*.png;*.bmp)|*.jpg;*.jpeg;*.png;*.bmp"
            };
            if (ofd.ShowDialog(this) != DialogResult.OK || ofd.FileNames.Length == 0) return;
            var paths = ofd.FileNames;
            var (ok, n) = Ui.Busy(this, "Mengonversi gambar ke PDF…", progress => PdfEngine.BatchImagesToIndividualPdf(paths, progress));
            if (!ok) return;
            Msg.Saved(this, "Konversi massal selesai", $"{n} foto menjadi {n} berkas PDF terpisah di:\n{AppStorage.OutDir}", AppStorage.OutDir);
            RenderCurrentTab();
        }

        // --- 8. Kompres Foto Galeri ---
        private void CompressGalleryImagesFlow()
        {
            using var ofd = new OpenFileDialog
            {
                Title = "Pilih foto untuk dikompres",
                Multiselect = true,
                Filter = "Gambar (*.jpg;*.jpeg;*.png)|*.jpg;*.jpeg;*.png"
            };
            if (ofd.ShowDialog(this) != DialogResult.OK || ofd.FileNames.Length == 0) return;

            var (count, saved) = PdfEngine.CompressGalleryImages(ofd.FileNames, 1600, 75);
            Msg.Saved(this, "Kompres foto selesai", $"{count} foto dikompres ke:\n{AppStorage.PicturesDir}\n\nHemat ruang penyimpanan: {AppStorage.FmtSize(saved)}", AppStorage.PicturesDir);
        }

        // --- 9. Pindai & Buat QR Code ---
        private void ShowQrManagerDialog()
        {
            using var dlg = new Form
            {
                Text = "Kode QR & barcode (standar ISO/IEC 18004)",
                Size = new Size(560, 560),
                StartPosition = FormStartPosition.CenterParent,
                FormBorderStyle = FormBorderStyle.FixedDialog,
                MaximizeBox = false,
                MinimizeBox = false,
                BackColor = Theme.SURFACE
            };

            var pad = new Panel { Dock = DockStyle.Fill, Padding = new Padding(22) };

            var btnScanImg = Theme.CreateButton("Pindai kode QR dari gambar…", false, Theme.TEAL, 40, 500);
            btnScanImg.Location = new Point(20, 16);
            btnScanImg.Click += (s, e) =>
            {
                using var ofd = new OpenFileDialog { Title = "Pilih gambar kode QR", Filter = "Gambar (*.png;*.jpg;*.jpeg;*.bmp)|*.png;*.jpg;*.jpeg;*.bmp" };
                if (ofd.ShowDialog(dlg) == DialogResult.OK)
                {
                    using var bmp = PdfEngine.Decode(ofd.FileName, 1600);
                    var res = QrManager.ScanAll(bmp);
                    if (res.Count == 0)
                        Msg.Show(dlg, "Kode QR tidak terdeteksi pada gambar tersebut.", "Hasil pindai QR", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    else
                    {
                        string all = string.Join("\n\n", res.Select(r => $"{r.Format}:\n{r.Text}"));
                        Clipboard.SetText(res[0].Text);
                        Msg.Show(dlg, $"Hasil Pindai ({res.Count} kode) — telah disalin ke Clipboard:\n\n{all}", "Hasil pindai QR", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                }
            };
            pad.Controls.Add(btnScanImg);

            pad.Controls.Add(new Label { Text = "Buat kode QR baru (pratinjau langsung):", Font = Theme.FontLabel(10f), Location = new Point(20, 70), AutoSize = true });

            var pbQr = new PictureBox
            {
                Location = new Point(140, 96),
                Size = new Size(260, 260),
                SizeMode = PictureBoxSizeMode.Zoom,
                BackColor = Theme.SURFACE,
                BorderStyle = BorderStyle.FixedSingle
            };
            pad.Controls.Add(pbQr);

            var lblStatus = new Label
            {
                Text = "Ketik teks atau link di bawah untuk melihat pratinjau QR.",
                Font = Theme.FontBody(9f),
                ForeColor = Theme.MUTED,
                Location = new Point(20, 364),
                AutoSize = true
            };
            pad.Controls.Add(lblStatus);

            var txtQr = new TextBox
            {
                Text = "https://github.com/MeledakCik/DepupOffice",
                Font = Theme.FontBody(10.5f),
                Location = new Point(20, 390),
                Width = 500
            };
            pad.Controls.Add(txtQr);

            Bitmap? currentQrBmp = null;
            void UpdateQrPreview()
            {
                string t = txtQr.Text.Trim();
                if (string.IsNullOrEmpty(t))
                {
                    pbQr.Image = null;
                    lblStatus.Text = "Ketik sesuatu untuk membuat kode QR.";
                    return;
                }
                if (QrManager.IsTextTooLong(t))
                {
                    lblStatus.Text = "Teks terlalu panjang (maksimal 1.200 byte).";
                    return;
                }
                currentQrBmp?.Dispose();
                currentQrBmp = QrManager.GenerateQr(t, 520, 520);
                pbQr.Image = currentQrBmp;
                lblStatus.Text = $"✓ Kode QR siap dipindai • {System.Text.Encoding.UTF8.GetByteCount(t)} byte";
            }
            txtQr.TextChanged += (s, e) => UpdateQrPreview();
            UpdateQrPreview();

            var btnSavePng = Theme.CreateButton("Simpan PNG", true, Theme.ACCENT, 40, 500);
            btnSavePng.Location = new Point(20, 434);
            btnSavePng.Click += (s, e) =>
            {
                if (currentQrBmp == null) return;
                string dst = Path.Combine(AppStorage.PicturesDir, $"QR_Code_{DateTimeOffset.UtcNow.ToUnixTimeMilliseconds()}.png");
                currentQrBmp.Save(dst, System.Drawing.Imaging.ImageFormat.Png);
                Msg.Saved(dlg, "Kode QR tersimpan", $"Disimpan di:\n{dst}", dst);
            };
            pad.Controls.Add(btnSavePng);

            dlg.FormClosed += (s, e) => currentQrBmp?.Dispose();
            dlg.Controls.Add(pad);
            ShowScaledDialog(dlg);
        }

        // --- 10. Kunci & Enkripsi ke Brankas ---
        private void LockFileIntoVaultFlow(string filePath)
        {
            string name = Path.GetFileName(filePath);
            // kunci Brankas hanya terbuka dengan PIN: minta (atau buat) PIN dulu, lalu enkripsi
            VaultSession? session;
            using (var vf = new VaultForm($"Masukkan PIN untuk mengunci “{name}” ke Brankas"))
            {
                if (vf.ShowDialog(this) != DialogResult.OK) return;
                session = vf.TakeSession();
            }
            if (session == null) return;
            VaultForm.LockedOriginal? locked;
            using (session)
            {
                Exception? error = null;
                (_, locked) = Ui.Busy<VaultForm.LockedOriginal?>(this, $"Mengenkripsi “{name}” ke Brankas…", _ =>
                {
                    try { return VaultForm.LockIntoVault(session, filePath); }
                    catch (Exception ex) { error = ex; return null; }
                });
                if (error != null)
                {
                    Msg.Show(this, $"\"{name}\" tidak bisa dikunci ke Brankas.\n\n{error.Message}", "Brankas", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }
            }
            if (locked == null) return;
            Theme.Toast(this, $"✓ “{name}” terenkripsi ke Brankas (AES-256-GCM).");
            VaultForm.OfferDeleteOriginals(this, new[] { locked });
            RenderCurrentTab();
        }

        // --- 11. Gambar ke PDF ---
        private void ImagesToSinglePdfFlow()
        {
            using var ofd = new OpenFileDialog
            {
                Title = "Pilih 1 atau lebih gambar untuk dijadikan 1 PDF",
                Multiselect = true,
                Filter = "Gambar (*.jpg;*.jpeg;*.png;*.bmp)|*.jpg;*.jpeg;*.png;*.bmp"
            };
            if (ofd.ShowDialog(this) != DialogResult.OK || ofd.FileNames.Length == 0) return;
            string outPdf = AppStorage.NewOut("gambar_gabung", "pdf");
            var paths = ofd.FileNames;
            if (!Ui.Busy(this, "Menggabungkan gambar ke PDF…", progress => PdfEngine.ImagesToPdf(paths, outPdf, progress: progress))) return;
            AppStorage.AddRecent(outPdf);
            AppStorage.SetLastJob("Gambar ke PDF", outPdf);
            ShowOperationResultDialog($"PDF dibuat dari {ofd.FileNames.Length} gambar", outPdf);
            RenderCurrentTab();
        }

        // --- 12. Ekstrak TTD Transparan ---
        private void ExtractTransparentSignatureFlow()
        {
            using var ofd = new OpenFileDialog
            {
                Title = "Pilih foto tanda tangan / stempel di atas kertas putih",
                Filter = "Gambar (*.jpg;*.jpeg;*.png;*.bmp)|*.jpg;*.jpeg;*.png;*.bmp"
            };
            if (ofd.ShowDialog(this) != DialogResult.OK) return;

            using var raw = PdfEngine.Decode(ofd.FileName, 1200);
            using var trans = PdfEngine.ExtractTransparentSignature(raw);
            string dst = Path.Combine(AppStorage.PicturesDir, $"TTD_Transparan_{DateTimeOffset.UtcNow.ToUnixTimeMilliseconds()}.png");
            trans.Save(dst, System.Drawing.Imaging.ImageFormat.Png);
            Msg.Saved(this, "Tanda tangan transparan", $"Latar kertas putih dihapus. PNG transparan disimpan di:\n{dst}", dst);
        }

        // --- Tulis Teks Cepat jadi PDF ---
        private void QuickTextToPdfDialog()
        {
            using var dlg = new Form
            {
                Text = "Tulis teks jadi PDF (A4 rapi)",
                Size = new Size(560, 460),
                StartPosition = FormStartPosition.CenterParent,
                FormBorderStyle = FormBorderStyle.FixedDialog,
                MaximizeBox = false,
                MinimizeBox = false,
                BackColor = Theme.SURFACE
            };

            var txtTitle = new TextBox { PlaceholderText = "Judul dokumen (opsional)", Location = new Point(20, 20), Width = 500, Font = Theme.FontHead(12f) };
            var txtBody = new TextBox { Multiline = true, ScrollBars = ScrollBars.Vertical, PlaceholderText = "Ketik isi dokumen atau catatan di sini...", Location = new Point(20, 62), Size = new Size(500, 280), Font = Theme.FontBody(10.5f) };
            var btnCreate = Theme.CreateButton("Buat PDF", true, Theme.INDIGO, 42, 500);
            btnCreate.Location = new Point(20, 356);
            btnCreate.Click += (s, e) =>
            {
                if (string.IsNullOrWhiteSpace(txtBody.Text)) { Theme.Toast(dlg, "Teks masih kosong"); return; }
                string ttl = txtTitle.Text.Trim();
                string content = string.IsNullOrEmpty(ttl) ? txtBody.Text : $"{ttl}\n\n{txtBody.Text}";
                string outPdf = AppStorage.NewOut(AppStorage.BaseName(string.IsNullOrEmpty(ttl) ? "catatan" : ttl), "pdf");
                PdfEngine.TextToPdf(content, outPdf);
                AppStorage.AddRecent(outPdf);
                AppStorage.SetLastJob("Teks ke PDF", outPdf);
                dlg.Close();
                ShowOperationResultDialog("PDF berhasil dibuat dari teks", outPdf);
                RenderCurrentTab();
            };

            dlg.Controls.AddRange(new Control[] { txtTitle, txtBody, btnCreate });
            ShowScaledDialog(dlg);
        }

        // --- Bubuhkan Tanda Tangan ke PDF ---
        private void SignExistingPdfFlow()
        {
            using var ofd = new OpenFileDialog { Title = "Pilih PDF untuk ditandatangani", Filter = "Berkas PDF (*.pdf)|*.pdf" };
            if (ofd.ShowDialog(this) == DialogResult.OK)
                SignPdfForFile(ofd.FileName);
        }

        private void SignPdfForFile(string pdfPath)
        {
            if (!PdfEngine.EnsureUnlocked(this, pdfPath)) return;
            int pages = PdfEngine.PageCount(pdfPath);
            using var dlg = new Form
            {
                Text = "Bubuhkan tanda tangan digital ke PDF",
                Size = new Size(480, 410),
                StartPosition = FormStartPosition.CenterParent,
                FormBorderStyle = FormBorderStyle.FixedDialog,
                MaximizeBox = false,
                MinimizeBox = false,
                BackColor = Theme.SURFACE
            };

            dlg.Controls.Add(new Label { Text = "Gambar tanda tangan di kotak putih:", Location = new Point(20, 16), AutoSize = true, Font = Theme.FontLabel(9.5f) });
            var pad = new SignaturePadControl { Location = new Point(20, 42), Size = new Size(420, 170) };

            var btnClear = Theme.CreateButton("Bersihkan", false, Theme.TEXT, 30, 100);
            btnClear.Location = new Point(20, 220);
            btnClear.Click += (s, e) => pad.Clear();

            dlg.Controls.Add(new Label { Text = $"Halaman (1-{pages}):", Location = new Point(20, 264), AutoSize = true, Font = Theme.FontLabel(9.5f) });
            var numPage = new NumericUpDown { Minimum = 1, Maximum = pages, Value = pages, Location = new Point(145, 262), Width = 80 };
            Theme.StyleUpDown(numPage);

            dlg.Controls.Add(new Label { Text = "Posisi:", Location = new Point(240, 264), AutoSize = true, Font = Theme.FontLabel(9.5f) });
            var cmbPos = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Location = new Point(295, 260), Width = 145 };
            cmbPos.Items.AddRange(new object[] { "Kiri", "Tengah", "Kanan" });
            cmbPos.SelectedIndex = 2;

            var btnApply = Theme.CreateButton("Tempel tanda tangan", true, Theme.TEAL, 40, 420);
            btnApply.Location = new Point(20, 310);
            btnApply.Click += (s, e) =>
            {
                using var sig = pad.ToBitmap();
                if (sig == null) { Theme.Toast(dlg, "Tanda tangan masih kosong"); return; }
                string outPdf = AppStorage.NewOut("ttd_" + AppStorage.BaseName(Path.GetFileName(pdfPath)), "pdf");
                int page = (int)numPage.Value, position = cmbPos.SelectedIndex;
                if (!Ui.Busy(dlg, "Menempelkan tanda tangan…", _ => PdfEngine.Sign(pdfPath, sig, page, position, outPdf))) return;
                AppStorage.AddRecent(outPdf);
                AppStorage.SetLastJob("Tanda tangan PDF", outPdf);
                dlg.Close();
                ShowOperationResultDialog("Tanda tangan berhasil ditempel", outPdf);
                RenderCurrentTab();
            };

            var btnLib = Theme.CreateButton("Pustaka tanda tangan…", false, Theme.ACCENT, 30, 150);
            btnLib.Location = new Point(290, 220);
            btnLib.Click += (s, e) =>
            {
                using var sig = Ui.PickStamp(dlg, "Pilih tanda tangan / stempel");
                if (sig == null) return;
                string outPdf = AppStorage.NewOut("ttd_" + AppStorage.BaseName(Path.GetFileName(pdfPath)), "pdf");
                int page = (int)numPage.Value, position = cmbPos.SelectedIndex;
                if (!Ui.Busy(dlg, "Menempelkan tanda tangan…", _ => PdfEngine.Sign(pdfPath, sig, page, position, outPdf))) return;
                AppStorage.AddRecent(outPdf);
                AppStorage.SetLastJob("Tanda tangan PDF", outPdf);
                dlg.Close();
                ShowOperationResultDialog("Tanda tangan berhasil ditempel", outPdf);
                RenderCurrentTab();
            };
            dlg.Controls.AddRange(new Control[] { pad, btnClear, btnLib, numPage, cmbPos, btnApply });
            ShowScaledDialog(dlg);
        }

        // --- Modal Hasil Olahan (ResultSheet di Ui.kt) ---
        private void ShowOperationResultDialog(string title, string filePath, string extraInfo = "")
        {
            var file = new FileInfo(filePath);
            using var dialog = new Dlg(title, "", 520);
            dialog.Label(file.Name, bold: true);
            dialog.Label(AppStorage.FmtSize(file.Length));
            if (!string.IsNullOrWhiteSpace(extraInfo))
                dialog.Label(extraInfo, top: 10);

            var saveCopy = dialog.SmallButton("Simpan salinan", () =>
            {
                string destination = AppStorage.SaveToDownloads(filePath);
                Theme.Toast(dialog, $"Salinan tersimpan di {destination}");
            });
            var reveal = dialog.SmallButton("Lihat di Explorer", () =>
            {
                ShellOpen.Reveal(filePath);
            });
            dialog.Row(saveCopy, reveal);
            dialog.Action("Buka dokumen", true, () => { dialog.Close(); OpenDocument(filePath); });
            dialog.Action("Simpan ke Brankas", false, () => { dialog.Close(); LockFileIntoVaultFlow(filePath); });
            dialog.ShowDialog(this);
        }

        // --- Manajer Folder DepupOffice (showFolderExplorerSheet di MainActivity.kt) ---
        private void ShowFolderExplorerDialog(string initialCategory = "SEMUA")
        {
            string activeFilter = initialCategory;

            using var dlg = new Form
            {
                Text = $"Folder DepupOffice — {AppStorage.OutDir}",
                Size = new Size(760, 580),
                StartPosition = FormStartPosition.CenterParent,
                BackColor = Theme.BG
            };

            var topPanel = new Panel { Dock = DockStyle.Top, Height = 56, BackColor = Theme.SURFACE, Padding = new Padding(16, 10, 16, 10) };
            var chipsFlow = new FlowLayoutPanel { Dock = DockStyle.Fill, FlowDirection = FlowDirection.LeftToRight };
            topPanel.Controls.Add(chipsFlow);

            var listFlow = new FlowLayoutPanel
            {
                Dock = DockStyle.Fill,
                FlowDirection = FlowDirection.TopDown,
                WrapContents = false,
                AutoScroll = true,
                Padding = new Padding(16)
            };

            void RenderFolderList()
            {
                var allFiles = AppStorage.GetOutFiles(includeImages: true);
                foreach (Control control in chipsFlow.Controls.Cast<Control>().ToArray()) control.Dispose();
                string[] cats = { "SEMUA", "PDF", "Word", "Excel", "Gambar" };
                foreach (string cat in cats)
                {
                    string cName = cat;
                    int count = cName switch
                    {
                        "PDF" => allFiles.Count(f => AppStorage.TypeBadgeOf(AppStorage.MimeByName(f.Name), f.Name).Label == "PDF"),
                        "Word" => allFiles.Count(f => AppStorage.TypeBadgeOf(AppStorage.MimeByName(f.Name), f.Name).Label == "DOCX"),
                        "Excel" => allFiles.Count(f => AppStorage.TypeBadgeOf(AppStorage.MimeByName(f.Name), f.Name).Label == "XLSX"),
                        "Gambar" => allFiles.Count(f => AppStorage.TypeBadgeOf(AppStorage.MimeByName(f.Name), f.Name).Label == "IMG"),
                        _ => allFiles.Count
                    };
                    bool sel = string.Equals(cName, activeFilter, StringComparison.OrdinalIgnoreCase);
                    var b = Theme.CreateButton($"{cName} ({count})", sel, Theme.ACCENT, 34);
                    b.Click += (s, e) => { activeFilter = cName; RenderFolderList(); };
                    chipsFlow.Controls.Add(b);
                }

                var filtered = allFiles.Where(f =>
                {
                    string lbl = AppStorage.TypeBadgeOf(AppStorage.MimeByName(f.Name), f.Name).Label;
                    return activeFilter switch
                    {
                        "PDF" => lbl == "PDF",
                        "Word" => lbl == "DOCX",
                        "Excel" => lbl == "XLSX",
                        "Gambar" => lbl == "IMG",
                        _ => true
                    };
                }).ToList();

                listFlow.SuspendLayout();
                listFlow.Controls.Clear();

                if (filtered.Count == 0)
                {
                    var empty = new CardPanel { Width = 690, Height = 70 };
                    empty.Controls.Add(new Label
                    {
                        Text = $"Belum ada berkas kategori {activeFilter} di folder Documents\\DepupOffice.",
                        Font = Theme.FontBody(10f),
                        ForeColor = Theme.MUTED,
                        Location = new Point(18, 24),
                        AutoSize = true
                    });
                    listFlow.Controls.Add(empty);
                }
                else
                {
                    foreach (var f in filtered)
                    {
                        FileInfo fi = f;
                        string mime = AppStorage.MimeByName(fi.Name);
                        var (lbl, fg, bg) = AppStorage.TypeBadgeOf(mime, fi.Name);

                        var row = new CardPanel { Width = 690, Height = 64, Margin = new Padding(0, 0, 0, 8) };
                        row.Controls.Add(new Label
                        {
                            Text = lbl,
                            Font = Theme.FontLabel(9f),
                            ForeColor = fg,
                            BackColor = bg,
                            TextAlign = ContentAlignment.MiddleCenter,
                            Size = new Size(46, 38),
                            Location = new Point(12, 13)
                        });
                        row.Controls.Add(new Label
                        {
                            Text = fi.Name,
                            Font = Theme.FontLabel(10f),
                            ForeColor = Theme.TEXT,
                            Location = new Point(70, 12),
                            AutoSize = true
                        });
                        row.Controls.Add(new Label
                        {
                            Text = $"{AppStorage.FmtSize(fi.Length)} • {fi.LastWriteTime:dd MMM yyyy HH:mm}",
                            Font = Theme.FontBody(8.5f),
                            ForeColor = Theme.MUTED,
                            Location = new Point(70, 34),
                            AutoSize = true
                        });

                        var bOpen = Theme.CreateButton("Buka", true, Theme.ACCENT, 30, 68);
                        bOpen.Location = new Point(445, 17);
                        bOpen.Click += (s, e) => { dlg.Close(); OpenDocument(fi.FullName); };

                        var bEdit = Theme.CreateButton("Edit", false, Theme.TEAL, 30, 68);
                        bEdit.Location = new Point(518, 17);
                        bEdit.Click += (s, e) => { dlg.Close(); EditDocument(fi.FullName); };

                        var bDel = Theme.CreateButton("Hapus", false, Theme.RED, 30, 76);
                        bDel.Location = new Point(592, 17);
                        bDel.Click += (s, e) =>
                        {
                            if (Msg.Show(dlg, $"Pindahkan \"{fi.Name}\" ke Recycle Bin?\nBerkas masih bisa dipulihkan dari Recycle Bin selama belum dikosongkan.",
                                    "Hapus berkas", MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes) return;
                            try
                            {
                                if (!RecycleBin.MoveFile(fi.FullName, dlg.Handle)) return;
                                RenderFolderList();
                                RenderCurrentTab();
                                Theme.Toast(dlg, $"\"{fi.Name}\" dipindahkan ke Recycle Bin.");
                            }
                            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
                            {
                                Msg.Show(dlg, $"Berkas tidak bisa dihapus: {ex.Message}", "Hapus berkas", MessageBoxButtons.OK, MessageBoxIcon.Error);
                            }
                        };

                        row.Controls.AddRange(new Control[] { bOpen, bEdit, bDel });
                        listFlow.Controls.Add(row);
                    }
                }
                listFlow.ResumeLayout();
            }

            RenderFolderList();
            dlg.Controls.Add(listFlow);
            dlg.Controls.Add(topPanel);
            ShowScaledDialog(dlg);
        }

        private void ShowSearchDialog()
        {
            SelectTab(0);
            _searchBox.Input.Focus();
        }

        // --- Kebijakan privasi, tautan donasi Saweria, dan dialog Tentang ---
        private void OpenPrivacyPolicyForm()
        {
            using var form = new PrivacyPolicyForm();
            form.ShowDialog(this);
        }

        private void ShowDonationDialog()
        {
            PrivacyManager.OpenSaweriaDonation();
        }

        /// <summary>
        /// Dialog di jendela utama ditulis dalam piksel 96 DPI. Di layar 125% / 150% / 200% huruf ikut membesar,
        /// jadi ukuran & posisi kontrol diskalakan juga agar teks tidak terpotong.
        /// </summary>
        private void ShowScaledDialog(Form dlg)
        {
            if (Math.Abs(Theme.Scale - 1f) > 0.01f)
            {
                dlg.AutoScaleMode = AutoScaleMode.None;
                dlg.Scale(new SizeF(Theme.Scale, Theme.Scale));
            }
            dlg.ShowDialog(this);
        }

        /// <summary>
        /// Tentang aplikasi. Memakai Dlg agar tinggi & lebar mengikuti isi dan skala layar
        /// (dulu 560×360 px tetap sehingga tombolnya terpotong di skala 150%).
        /// </summary>
        private void ShowAboutDialog()
        {
            using var dlg = new Dlg("Tentang Depup Office", "Versi " + Theme.AppVersion, 560);
            dlg.Label(PrivacyManager.ComplianceSummaryText, false, Theme.TEXT, 0);
            dlg.Label($"•  Email developer: {PrivacyManager.DeveloperEmail}\n" +
                      $"•  Donasi resmi: {PrivacyManager.OfficialSaweriaUrl}\n" +
                      $"•  Kebijakan privasi: {PrivacyManager.OfficialPrivacyUrl}\n" +
                      $"•  Salinan offline: {PrivacyManager.GetPrivacyHtmlPath()}", false, Theme.MUTED, 8);
            bool openPrivacy = false;
            dlg.Action("Dukung developer", true, PrivacyManager.OpenSaweriaDonation, Theme.RED);
            dlg.Action("Kirim email", false, PrivacyManager.OpenDeveloperEmail, Theme.TEAL);
            dlg.Action("Kebijakan privasi", false, () => { openPrivacy = true; dlg.Close(); });
            dlg.AcceptButton = null;   // Enter tidak boleh membuka situs donasi
            dlg.ShowDialog(this);
            if (openPrivacy) OpenPrivacyPolicyForm();
        }
    }
}
