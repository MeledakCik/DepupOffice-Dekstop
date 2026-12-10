using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Windows.Forms;
using DepupOfficeDesktop.Controls;
using DepupOfficeDesktop.Core;

namespace DepupOfficeDesktop.Forms
{
    /// <summary>Opsi Reader: mode aman Dokumen Terlindungi (tangkapan layar diblokir, izin cetak/salin/ekspor).</summary>
    public sealed class ViewerOptions
    {
        public bool Secure;
        /// <summary>Teks label mode aman (null = label Dokumen Terlindungi).</summary>
        public string? SecureLabel;
        public string? DisplayName;
        public bool AllowPrint = true, AllowCopy = true;
        /// <summary>Ekspor PDF asli dengan password guru/pemilik (null = tombol disembunyikan).</summary>
        public Action<IWin32Window>? ExportOriginal;
        /// <summary>Dokumen Terlindungi v3: hapus kode akses yang diingat di komputer ini.</summary>
        public Action<IWin32Window>? ForgetAccessCode;
        public Func<string, bool, Task<bool>>? BookmarkChanged;
        public Func<string, Task<bool>>? Rename;
        public Action? OnClosed;
        /// <summary>
        /// Pratinjau dari editor: berkasnya salinan sementara, jadi Edit, Tandai, Ubah nama, dan Tampilkan di folder tidak
        /// ditawarkan (suntingan di salinan itu tidak akan sampai ke dokumen aslinya).
        /// </summary>
        public bool Preview;
        /// <summary>Buka lembar cetak sekali begitu dokumen selesai dimuat (Ctrl+P di editor).</summary>
        public bool PrintOnOpen;
    }

    /// <summary>
    /// Porting dari ViewerActivity.kt:
    /// Pembaca dokumen multi-format (.pdf, .docx, .xlsx, .pptx, .csv, .txt, gambar) dengan satu bilah alat:
    /// nomor halaman yang bisa diketik, zoom (pas lebar / pas halaman), 4 warna kertas (Siang, Malam, Sepia, Hijau lembut),
    /// penanda, bacakan, cetak, tanda tangan PDF, dan tombol Edit di tempat yang sama untuk semua jenis berkas.
    /// </summary>
    public partial class ViewerForm : Form
    {
        internal event Action? DocumentReady;
        private readonly ViewerOptions _opt;
        private readonly bool _isPptx;
        private readonly string _filePath;
        private readonly string _fileName;
        private readonly string _mime;
        private readonly bool _isPdf;

        private PagedDocument? _pagedDocument;
        private PagedReaderCanvas? _pagedCanvas;
        private readonly CancellationTokenSource _readerLifetime = new();
        private Task<(PdfOpenStatus Status, PagedDocument? Document)>? _documentLoad;
        private bool _closing;
        private Label? _pageMessage;
        private Button? _unlockButton;
        private readonly List<Control> _pageActions = new();
        private int PageCount => _pagedDocument?.Count ?? 0;
        private OfficeReader.Sheet? _spreadsheet;
        private DateTime _spreadsheetModified;
        private int _curPage = 0;
        private float _zoom = 1.0f;
        private int _paperTheme = 0; // 0 = Siang, 1 = Malam, 2 = Sepia, 3 = Eye-Care Hijau
        private bool _marked = false;

        private ToolbarStrip _bar = null!;
        private Label _lblName = null!;
        private Label _subLabel = null!;
        private Label _zoomLabel = null!;
        private TextBox _pageBox = null!;
        private Label _pageTotal = null!;
        private IconButton _btnBookmark = null!;
        private IconButton _btnTheme = null!;
        private IconButton _previousPage = null!;
        private IconButton _nextPage = null!;
        private IconButton _moreButton = null!;
        private ToolbarStrip.Item _pageItem = null!, _fitWidthItem = null!, _fitPageItem = null!, _themeItem = null!,
            _bookmarkItem = null!, _printItem = null!, _showItem = null!;
        private Panel _stagePanel = null!;
        private readonly ToolTip _tips = new() { ShowAlways = true };
        private bool _officeReady;
        private float _imageAspect;
        /// <summary>Lebar gambar pada zoom 100%: ukuran aslinya (piksel logis), sama artinya dengan 100% untuk halaman.</summary>
        private float _imageTrueWidth;
        private bool _imageFitted;

        private static int S(int px) => Theme.S(px);

        /// <summary>Form pemilik untuk dialog: saat tertanam di jendela utama, pakai jendela utamanya.</summary>
        private Form DlgOwner => TopLevelControl as Form ?? this;

        public ViewerForm(string filePath, ViewerOptions? options = null)
        {
            _opt = options ?? new ViewerOptions();
            _filePath = filePath;
            _fileName = _opt.DisplayName ?? Path.GetFileName(filePath);
            _isPptx = filePath.EndsWith(".pptx", StringComparison.OrdinalIgnoreCase);
            _mime = AppStorage.MimeByName(_fileName);
            _isPdf = _mime == AppStorage.MIME_PDF || _fileName.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase);

            _paperTheme = AppStorage.Config.PdfReaderTheme;
            _zoom = Math.Clamp(AppStorage.Config.PdfDefaultZoom, 0.5f, 2.5f);
            _marked = AppStorage.IsBookmarked(_filePath);
            _printPending = _opt.PrintOnOpen;

            Text = $"{_fileName} — {(_opt.Preview ? "Pratinjau" : "Pembaca")} — {Theme.AppName}";
            Size = new Size(1040, 780);
            MinimumSize = new Size(780, 560);
            StartPosition = FormStartPosition.CenterParent;
            BackColor = Theme.BG;

            BuildUi();
            if (_isPdf || _isPptx)
                ShowPageMessage("Membuka dokumen…");
        }

        private IntPtr _securedHwnd;

        protected override void OnLoad(EventArgs e)
        {
            base.OnLoad(e);
            if (_opt.Secure)
            {
                // Jendela tertanam: perlindungan dipasang di jendela tingkat-atas (jendela utama).
                var top = TopLevelControl as Form ?? this;
                if (SecureDisplay.Protect(top.Handle, true)) _securedHwnd = top.Handle;
            }
            if (_isPdf || _isPptx)
                _ = OpenPagesAsync();
            else
            {
                RenderStage();
                DocumentReady?.Invoke();
                if (!WebStageActive) PrintIfRequested();   // panggung web: menunggu halaman selesai dirender
            }
        }

        private bool _printPending;

        /// <summary>Ctrl+P di editor: lembar cetak dibuka sekali, setelah dokumen siap dicetak.</summary>
        private void PrintIfRequested()
        {
            if (!_printPending || IsDisposed) return;
            _printPending = false;
            BeginInvoke(new Action(() => { if (!IsDisposed && !_closing) PrintCurrentDocument(); }));
        }

        protected override void OnFormClosed(FormClosedEventArgs e)
        {
            _closing = true;
            _readerLifetime.Cancel();
            var document = _pagedDocument;
            var pending = _pagedCanvas?.PendingRender ?? Task.CompletedTask;
            ClearStage();
            if (_securedHwnd != IntPtr.Zero) SecureDisplay.Protect(_securedHwnd, false);
            _ = ReleasePagesAsync(pending, document);
            if (_opt.OnClosed != null)
            {
                // Do not leave the protected temporary file behind when the main message loop exits.
                // The open task runs on the thread pool and no page rendering reads the file after opening.
                try { _documentLoad?.GetAwaiter().GetResult(); }
                catch (Exception) { }
                _opt.OnClosed();
            }
            base.OnFormClosed(e);
        }

        private static async Task ReleasePagesAsync(Task rendering, PagedDocument? document)
        {
            try { await rendering.ConfigureAwait(false); }
            finally { document?.Dispose(); }
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing) { _readerLifetime.Dispose(); _findDelay.Dispose(); }
            base.Dispose(disposing);
        }

        private void StartSlideshow()
        {
            if (_pagedDocument == null) return;
            using var f = new SlideshowForm(_pagedDocument, _fileName, secure: _opt.Secure, start: _curPage);
            f.ShowDialog(DlgOwner);
        }

        private void BuildUi()
        {
            // ---- Satu bilah alat: kembali · nama berkas | halaman | zoom | alat baca | Lainnya · Edit ----
            _bar = new ToolbarStrip();
            _bar.Lead = Tool("back", "Kembali (Esc)", Close);

            var title = new Panel { Height = S(44), BackColor = Color.Transparent };
            _lblName = new Label
            {
                Text = _fileName, Font = Theme.FontHead(11.5f), ForeColor = Theme.TEXT, AutoEllipsis = true, UseMnemonic = false,
                Location = new Point(0, S(1)), Height = S(24)
            };
            _subLabel = new Label
            {
                Text = KindName(), Font = Theme.FontBody(9f), ForeColor = Theme.MUTED, AutoEllipsis = true, UseMnemonic = false,
                Location = new Point(0, S(25)), Height = S(19)
            };
            title.Controls.AddRange(new Control[] { _lblName, _subLabel });
            title.Resize += (s, e) => _lblName.Width = _subLabel.Width = title.ClientSize.Width;
            _tips.SetToolTip(_lblName, _fileName);
            _bar.Title = title;

            bool paged = _isPdf || _isPptx;
            string unit = _isPptx ? "slide" : "halaman";

            // Halaman: ‹ [ 3 ] / 12 ›  (nomor bisa diketik, Enter untuk lompat)
            _previousPage = Tool("up", $"{(_isPptx ? "Slide" : "Halaman")} sebelumnya (Page Up)", () => _pagedCanvas?.StepPage(-1));
            _nextPage = Tool("down", $"{(_isPptx ? "Slide" : "Halaman")} berikutnya (Page Down)", () => _pagedCanvas?.StepPage(1));
            _previousPage.Enabled = _nextPage.Enabled = false;
            _pageBox = new TextBox
            {
                BorderStyle = BorderStyle.None, TextAlign = HorizontalAlignment.Center, Font = Theme.FontLabel(10f),
                BackColor = Theme.SURFACE, ForeColor = Theme.TEXT, Width = S(38), Text = "1", MaxLength = 5,
                AccessibleName = $"Nomor {unit}"
            };
            var pageField = new FieldCapsule { Size = new Size(S(54), S(32)), Fill = Theme.SURFACE };
            pageField.Controls.Add(_pageBox);
            _pageBox.Location = new Point((pageField.Width - _pageBox.Width) / 2, (pageField.Height - _pageBox.Height) / 2);
            _pageBox.KeyPress += (s, e) => { if (!char.IsControl(e.KeyChar) && !char.IsDigit(e.KeyChar)) e.Handled = true; };
            _pageBox.KeyDown += (s, e) =>
            {
                if (e.KeyCode != Keys.Enter) return;
                e.SuppressKeyPress = true;
                if (int.TryParse(_pageBox.Text, out int p) && PageCount > 0) GoToPage(Math.Clamp(p, 1, PageCount) - 1);
                _pagedCanvas?.Focus();
                UpdatePageIndicator();
            };
            _pageBox.Enter += (s, e) => BeginInvoke(new Action(() => { if (!_pageBox.IsDisposed) _pageBox.SelectAll(); }));
            _pageBox.Leave += (s, e) => _pageBox.Text = (_curPage + 1).ToString(CultureInfo.InvariantCulture);
            _tips.SetToolTip(_pageBox, $"Ketik nomor {unit} lalu tekan Enter (Ctrl+G)");
            _pageTotal = new Label
            {
                AutoSize = false, Size = new Size(S(40), S(32)), TextAlign = ContentAlignment.MiddleLeft, Font = Theme.FontBody(10f),
                ForeColor = Theme.MUTED, Text = "/ –", Padding = new Padding(S(4), 0, 0, 0), UseMnemonic = false
            };
            _pageItem = _bar.Add(ToolbarStrip.Group(_previousPage, pageField, _pageTotal, _nextPage), 70);
            _pageItem.Shown = paged;

            // Zoom: − [100%] +   (klik persentase = pilihan ukuran)
            var zoomOut = Tool("zoom_out", "Perkecil (Ctrl −)", () => SetZoom(StepZoom(-1)));
            var zoomIn = Tool("zoom_in", "Perbesar (Ctrl +)", () => SetZoom(StepZoom(+1)));
            _zoomLabel = new Label
            {
                AutoSize = false, Size = new Size(S(54), S(32)), TextAlign = ContentAlignment.MiddleCenter, Font = Theme.FontLabel(10f),
                ForeColor = Theme.TEXT, Cursor = Cursors.Hand, UseMnemonic = false, AccessibleRole = AccessibleRole.ButtonDropDown,
                AccessibleName = "Ukuran tampilan"
            };
            _zoomLabel.Click += (s, e) => ShowZoomMenu(_zoomLabel);
            _tips.SetToolTip(_zoomLabel, "Pilih ukuran tampilan (Ctrl 0 = 100%)");
            UpdateZoomLabels();
            _bar.Add(ToolbarStrip.Group(zoomOut, _zoomLabel, zoomIn), 60, separatorBefore: paged);
            bool image = _mime.StartsWith("image/");
            _fitWidthItem = _bar.Add(Tool("fit_width", "Pas lebar", () => FitTo(page: false)), 30, menuText: "Pas lebar", menuIcon: "fit_width", menuAction: () => FitTo(page: false));
            _fitPageItem = _bar.Add(Tool("fit_page", "Pas satu halaman", () => FitTo(page: true)), 29, menuText: "Pas satu halaman", menuIcon: "fit_page", menuAction: () => FitTo(page: true));
            _fitWidthItem.Shown = paged || image || UseWebOffice;
            _fitPageItem.Shown = paged || image;

            // Alat baca
            var findItem = _bar.Add(Tool("search", "Cari (Ctrl+F)", ShowFindBar), 57, separatorBefore: true, menuText: "Cari…", menuIcon: "search", menuAction: ShowFindBar);
            findItem.Shown = FindSupported;
            _btnTheme = Tool("palette", "", () => ShowThemeMenu(_btnTheme));
            _themeItem = _bar.Add(_btnTheme, 55, separatorBefore: !FindSupported);
            UpdateThemeButton();
            _btnBookmark = Tool("bookmark_off", "", ToggleBookmark);
            _bookmarkItem = _bar.Add(_btnBookmark, 40, menuText: "", menuIcon: "bookmark", menuAction: ToggleBookmark);
            UpdateBookmarkButton();
            _bookmarkItem.Shown = !_opt.Preview;
            var voiceItem = _bar.Add(Tool("volume", "Bacakan", StartVoiceReader), 35, menuText: "Bacakan", menuIcon: "volume", menuAction: StartVoiceReader);
            _printItem = _bar.Add(Tool("print", "Cetak (Ctrl+P)", PrintCurrentDocument), 58, menuText: "Cetak", menuIcon: "print", menuAction: PrintCurrentDocument);
            _showItem = _bar.Add(Tool("play", "Putar presentasi (F5)", StartSlideshow), 34, menuText: "Putar presentasi", menuIcon: "play", menuAction: StartSlideshow);
            _showItem.Shown = paged;
            var signItem = _bar.Add(Tool("sign", "Tanda tangan", ShowSignDialog), 45, menuText: "Tanda tangan…", menuIcon: "sign", menuAction: ShowSignDialog);
            signItem.Shown = _isPdf;
            _moreButton = Tool("more", "Lainnya", () => ShowMoreMenu(_moreButton));
            var moreItem = _bar.Add(_moreButton, ToolbarStrip.Pinned);

            // Edit: tombol utama, selalu di ujung kanan untuk jenis berkas apa pun yang bisa disunting
            Control? editButton = null;
            if (EditAction() is { } edit)
            {
                var b = Theme.CreateButton(edit.Label, true, Theme.ACCENT, S(38));
                b.Margin = Padding.Empty;
                b.Width = TextRenderer.MeasureText(edit.Label, b.Font).Width + S(36);
                b.Click += (s, e) => edit.Run();
                _tips.SetToolTip(b, edit.Tip);
                _bar.Add(b, ToolbarStrip.Pinned, separatorBefore: true).Shown = !_opt.Secure;
                editButton = b;
            }

            if (paged)
            {
                _pageActions.AddRange(new[] { voiceItem.Control, _printItem.Control, _showItem.Control, signItem.Control, _moreButton });
                if (editButton != null) _pageActions.Add(editButton);
                foreach (var c in _pageActions) c.Enabled = false;
            }

            Panel? secureStrip = null;
            if (_opt.Secure)
            {
                // Dokumen Terlindungi: tanpa sunting/tanda tangan/ekspor; cetak & baca lantang mengikuti izin dokumen.
                signItem.Shown = _bookmarkItem.Shown = false;
                _printItem.Shown = _opt.AllowPrint;
                voiceItem.Shown = _opt.AllowCopy;
                moreItem.Shown = _opt.ExportOriginal != null || _opt.ForgetAccessCode != null;
                string label = (_opt.SecureLabel ?? "Dokumen Terlindungi · tangkapan & rekam layar diblokir" +
                                (_opt.AllowCopy ? "" : " · salin dinonaktifkan") + (_opt.AllowPrint ? "" : " · cetak dinonaktifkan"))
                               .Replace("🔒", "").Replace(" • ", " · ").Trim();
                secureStrip = new Panel { Dock = DockStyle.Top, Height = S(34), BackColor = Theme.RED_BG };
                int ic = S(16);
                var lockIcon = new IconGlyph("lock", Theme.RED) { Size = new Size(ic, ic), Location = new Point(S(18), (S(34) - ic) / 2) };
                var lockText = new Label
                {
                    Text = label, AutoSize = false, AutoEllipsis = true, Location = new Point(S(42), 0), Height = S(34),
                    Font = Theme.FontLabel(9f), ForeColor = Theme.RED, TextAlign = ContentAlignment.MiddleLeft, UseMnemonic = false
                };
                secureStrip.Resize += (s, e) => lockText.Width = Math.Max(S(40), secureStrip.ClientSize.Width - lockText.Left - S(12));
                _tips.SetToolTip(lockText, label);
                secureStrip.Controls.AddRange(new Control[] { lockIcon, lockText });
            }

            _stagePanel = new Panel
            {
                Dock = DockStyle.Fill,
                AutoScroll = true,
                Padding = new Padding(S(24)),
                BackColor = Theme.BG
            };

            // Urutan penambahan: yang paling akhir ditambahkan menempel paling atas.
            Controls.Add(_stagePanel);
            if (secureStrip != null) Controls.Add(secureStrip);
            Controls.Add(_bar);
        }

        /// <summary>Tombol ikon bilah alat; label = tooltip dan nama untuk pembaca layar.</summary>
        private IconButton Tool(string icon, string label, Action click)
        {
            var b = new IconButton(icon, Theme.TEXT, label, 20) { Size = new Size(S(38), S(38)) };
            b.Click += (s, e) => { if (b.Enabled) click(); };
            if (label.Length > 0) _tips.SetToolTip(b, label);
            return b;
        }

        private string KindName()
        {
            if (_isPdf) return "PDF";
            if (_isPptx) return "Presentasi";
            if (_mime == AppStorage.MIME_DOCX) return "Dokumen Word";
            if (_mime == AppStorage.MIME_XLSX) return "Spreadsheet Excel";
            if (_mime == "text/csv") return "Tabel CSV";
            if (_mime.StartsWith("image/")) return "Gambar " + Path.GetExtension(_fileName).TrimStart('.').ToUpperInvariant();
            return "Teks";
        }

        // ---------- Warna kertas ----------
        private static Color PaperSwatch(int t) => t switch
        {
            1 => Theme.NIGHT_BG,
            2 => Theme.SEPIA_BG,
            3 => Theme.EYECARE_GREEN_BG,
            _ => Color.White
        };

        private void UpdateThemeButton()
        {
            string tip = $"Warna kertas: {Theme.ReaderThemeName(_paperTheme)}";
            Color ink = _paperTheme switch { 1 => Theme.INDIGO, 2 => Theme.AMBER, 3 => Theme.TEAL, _ => Theme.TEXT };
            _btnTheme.SetIcon("palette", ink, tip);
            _tips.SetToolTip(_btnTheme, tip);
        }

        private void AddThemeItems(ToolStripItemCollection items, List<Image> owned)
        {
            for (int t = 0; t < 4; t++)
            {
                int theme = t;
                var swatch = new Bitmap(S(16), S(16));
                using (var g = Graphics.FromImage(swatch))
                {
                    g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
                    using var fill = new SolidBrush(PaperSwatch(t));
                    using var edge = new Pen(Theme.LINE_STRONG);
                    g.FillEllipse(fill, 1, 1, swatch.Width - 3, swatch.Height - 3);
                    g.DrawEllipse(edge, 1, 1, swatch.Width - 3, swatch.Height - 3);
                }
                owned.Add(swatch);
                var it = new ToolStripMenuItem(Theme.ReaderThemeName(t), swatch) { Checked = _paperTheme == t };
                it.Click += (s, e) => SetPaperTheme(theme);
                items.Add(it);
            }
        }

        private void ShowThemeMenu(Control anchor)
        {
            var m = new ContextMenuStrip { Font = Theme.FontBody(10f) };
            var owned = new List<Image>();
            m.Items.Add(new ToolStripLabel("Warna kertas") { ForeColor = Theme.MUTED, Font = Theme.FontLabel(9f) });
            AddThemeItems(m.Items, owned);
            ShowMenu(m, anchor, owned);
        }

        private void SetPaperTheme(int t)
        {
            if (t == _paperTheme) return;
            _paperTheme = t;
            AppStorage.Config.PdfReaderTheme = t;
            AppStorage.SaveConfig();
            UpdateThemeButton();
            RenderStage();
        }

        /// <summary>Tampilkan menu di bawah <paramref name="anchor"/> (rata kanan bila tombolnya di sisi kanan) lalu buang setelah ditutup.</summary>
        private void ShowMenu(ContextMenuStrip m, Control anchor, List<Image>? owned = null)
        {
            m.Closed += (s, e) => BeginInvoke(new Action(() =>
            {
                m.Dispose();
                if (owned != null) foreach (var i in owned) i.Dispose();
            }));
            bool rightSide = anchor.PointToScreen(Point.Empty).X > PointToScreen(Point.Empty).X + Width / 2;
            if (rightSide) m.Show(anchor, new Point(anchor.Width, anchor.Height + S(2)), ToolStripDropDownDirection.BelowLeft);
            else m.Show(anchor, new Point(0, anchor.Height + S(2)));
        }

        // ---------- Penanda ----------
        private async void ToggleBookmark()
        {
            if (!_btnBookmark.Enabled) return;
            _btnBookmark.Enabled = false;
            try
            {
                _marked = _opt.BookmarkChanged == null ? !_marked : await _opt.BookmarkChanged(_filePath, !_marked);
                AppStorage.SetBookmark(_filePath, _marked);
                if (IsDisposed) return;
                UpdateBookmarkButton();
                Theme.Toast(DlgOwner, _marked ? "Dokumen ditandai" : "Tanda dihapus");
            }
            catch (Exception ex) { if (!IsDisposed) Ui.ShowError(DlgOwner, ex); }
            finally { if (!IsDisposed) _btnBookmark.Enabled = true; }
        }

        private void UpdateBookmarkButton()
        {
            string tip = _marked ? "Hapus tanda" : "Tandai dokumen";
            _btnBookmark.SetIcon(_marked ? "bookmark" : "bookmark_off", _marked ? Theme.ACCENT_LIGHT : Theme.TEXT, tip);
            _btnBookmark.Fill = _marked ? Theme.BLUE_BG : null;
            _tips.SetToolTip(_btnBookmark, tip);
            _bookmarkItem.MenuText = tip;
        }

        // ---------- Edit & ekspor (satu tempat untuk semua jenis berkas) ----------
        private (string Label, string Tip, Action Run)? EditAction()
        {
            if (_opt.Preview) return null;   // salinan pratinjau: editor aslinya masih terbuka di belakang
            if (_isPdf) return ("Edit PDF", "Ubah teks, tambah gambar atau tanda tangan, tutup bagian rahasia", EditThisPdf);
            if (_isPptx) return ("Edit presentasi", "Buka di Editor Presentasi", EditThisPresentation);
            if (_mime == AppStorage.MIME_DOCX) return ("Edit dokumen", "Buka di Editor Word", () => EditOffice(word: true));
            if (IsSpreadsheet) return ("Edit spreadsheet", "Buka di Editor Spreadsheet", () => EditOffice(word: false));
            return null;
        }

        private void EditOffice(bool word)
        {
            if (EditorWindows.Activate(_filePath)) return;
            OpenEditor(word ? new DocEditorForm(_filePath) : new SheetEditorForm(_filePath), () =>
            {
                // berkas disimpan di editor → tampilkan versi terbaru
                if (WebStageActive) BeginInvoke(new Action(ReloadOfficeStage));
                else RenderStage();
            });
        }

        /// <summary>
        /// Buka editor di jendela sendiri (Reader tetap bisa dipakai). Setiap kali berkas ini tersimpan ulang dari editor,
        /// <paramref name="reload"/> memuat versi terbarunya.
        /// </summary>
        private void OpenEditor(Form editor, Action reload)
        {
            var stamp = WriteStamp();
            void Changed()
            {
                if (IsDisposed || Disposing) return;
                var now = WriteStamp();
                if (now == stamp) return;
                stamp = now;
                reload();
            }
            if (DlgOwner is MainForm main) main.ShowEditor(editor, Changed);
            else EditorWindows.Show(editor, DlgOwner, Changed);
        }

        private DateTime WriteStamp()
        {
            try { return File.Exists(_filePath) ? File.GetLastWriteTimeUtc(_filePath) : default; }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { return default; }
        }

        private Action? ExportPdfAction()
        {
            if (_opt.Secure) return null;
            if (_isPptx) return ExportSlidesToPdf;
            if (UseWebOffice) return () => _ = ExportOfficeToPdfAsync();
            if (_mime == AppStorage.MIME_DOCX) return ExportDocxTextToPdf;
            return null;
        }

        private void ExportDocxTextToPdf()
        {
            string? path = PickPdfExportPath();
            if (path == null) return;
            string text = string.Join("\n\n", OfficeReader.ReadDocx(_filePath).Select(p => p.Text));
            if (Ui.Busy(DlgOwner, "Membuat PDF…", _ => PdfEngine.TextToPdf(text, path)))
                RecordPdfExport(path);
        }

        // ---------- Pintasan keyboard Reader ----------
        protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
        {
            switch (keyData)
            {
                case Keys.Control | Keys.P:
                    if (_printItem.Shown && _printItem.Control.Enabled) PrintCurrentDocument();
                    return true;
                case Keys.Control | Keys.Oemplus:
                case Keys.Control | Keys.Shift | Keys.Oemplus:
                case Keys.Control | Keys.Add:
                    SetZoom(StepZoom(+1));
                    return true;
                case Keys.Control | Keys.OemMinus:
                case Keys.Control | Keys.Subtract:
                    SetZoom(StepZoom(-1));
                    return true;
                case Keys.Control | Keys.D0:
                case Keys.Control | Keys.NumPad0:
                    SetZoom(1f);
                    return true;
                case Keys.Control | Keys.G:
                    if (_pageItem.OnBar && PageCount > 0) { _pageBox.Focus(); _pageBox.SelectAll(); return true; }
                    break;
                case Keys.Control | Keys.F:
                    if (FindSupported) { ShowFindBar(); return true; }
                    break;
                case Keys.F3:
                case Keys.Shift | Keys.F3:
                    if (FindBarVisible) { FindStep(keyData.HasFlag(Keys.Shift) ? -1 : +1); return true; }
                    break;
                case Keys.F5:
                    if (_showItem.Shown && _showItem.Control.Enabled) { StartSlideshow(); return true; }
                    break;
                case Keys.Escape:
                    if (FindBarVisible) { HideFindBar(); return true; }   // Esc pertama menutup pencarian, bukan Pembaca
                    if (_pageBox.Focused) { _pagedCanvas?.Focus(); return true; }
                    break;
            }
            return base.ProcessCmdKey(ref msg, keyData);
        }

        private Color GetPaperBackColor() => _paperTheme switch
        {
            1 => Theme.NIGHT_BG,
            2 => Theme.SEPIA_BG,
            3 => Theme.EYECARE_GREEN_BG,
            _ => Color.White
        };

        private Color GetPaperForeColor() => _paperTheme == 1 ? Color.White : Theme.PAPER_INK;

        private static readonly float[] ZoomSteps = { 0.25f, 0.33f, 0.5f, 0.67f, 0.75f, 0.8f, 0.9f, 1f, 1.1f, 1.25f, 1.5f, 1.75f, 2f, 2.5f, 3f, 4f };

        /// <summary>Langkah zoom berikutnya seperti di browser (…, 90%, 100%, 110%, 125%, …).</summary>
        private float StepZoom(int dir)
        {
            if (dir > 0)
            {
                foreach (var z in ZoomSteps) if (z > _zoom + 0.005f) return z;
                return ZoomSteps[^1];
            }
            for (int i = ZoomSteps.Length - 1; i >= 0; i--) if (ZoomSteps[i] < _zoom - 0.005f) return ZoomSteps[i];
            return ZoomSteps[0];
        }

        private void SetZoom(float z)
        {
            _zoom = Math.Clamp(z, 0.25f, 4f);
            if (WebStageActive) { UpdateZoomLabels(); _office!.Zoom = _zoom; return; }   // Word/Excel: zoom halus tanpa membangun ulang
            bool image = _mime.StartsWith("image/");
            _zoom = Math.Clamp(_zoom, image ? 0.05f : _isPdf || _isPptx ? 0.25f : 0.5f, _isPdf || _isPptx ? 3f : image ? 4f : 2.5f);
            UpdateZoomLabels();
            RenderStage();
        }

        private void UpdateZoomLabels()
        {
            _zoomLabel.Text = $"{(int)Math.Round(_zoom * 100)}%";
        }

        private void ShowZoomMenu(Control anchor)
        {
            var m = new ContextMenuStrip { Font = Theme.FontBody(10f) };
            foreach (int pct in new[] { 50, 75, 100, 125, 150, 200 })
            {
                var item = new ToolStripMenuItem($"{pct}%") { Checked = Math.Abs(_zoom * 100 - pct) < 0.5f };
                item.Click += (s, e) => SetZoom(pct / 100f);
                m.Items.Add(item);
            }
            if (_fitWidthItem.Shown)
            {
                m.Items.Add(new ToolStripSeparator());
                m.Items.Add("Pas lebar", null, (s, e) => FitTo(page: false));
            }
            if (_fitPageItem.Shown) m.Items.Add("Pas satu halaman", null, (s, e) => FitTo(page: true));
            ShowMenu(m, anchor);
        }

        /// <summary>Pas lebar / pas satu halaman untuk PDF, slide, gambar, dan Word/Excel (lebar saja).</summary>
        private async void FitTo(bool page)
        {
            if (_pagedCanvas != null)
            {
                SetZoom(page ? _pagedCanvas.FitPageZoom() : _pagedCanvas.FitWidthZoom());
                return;
            }
            if (WebStageActive)
            {
                _zoom = (float)await _office!.FitWidthAsync(allowGrow: true);
                if (!IsDisposed) UpdateZoomLabels();
                return;
            }
            if (_mime.StartsWith("image/") && _imageAspect > 0) SetZoom(ImageFitZoom(page));
        }

        /// <summary>Zoom agar gambar selebar (atau seutuhnya terlihat di) area baca.</summary>
        private float ImageFitZoom(bool page)
        {
            int scroll = SystemInformation.VerticalScrollBarWidth;
            float availW = _stagePanel.ClientSize.Width - _stagePanel.Padding.Horizontal - scroll;
            float availH = _stagePanel.ClientSize.Height - _stagePanel.Padding.Vertical;
            float unit = Math.Max(1f, _imageTrueWidth);
            float zoom = availW / unit;
            if (page) zoom = Math.Min(zoom, availH / (unit * _imageAspect));
            return Math.Max(0.05f, zoom);
        }

        /// <summary>Ukuran piksel asli berkas gambar (hanya membaca kepala berkas); null bila tidak terbaca.</summary>
        private static Size? ImagePixelSize(string path)
        {
            try
            {
                using var fs = File.OpenRead(path);
                using var img = Image.FromStream(fs, false, false);
                return img.Size;
            }
            catch (Exception ex) when (ex is ArgumentException or IOException or UnauthorizedAccessException or OutOfMemoryException) { return null; }
        }

        // ---------- Word/Excel lewat WebView2 (tata letak halaman, tabel, gambar seperti Android) ----------
        private OfficeWebView? _office;
        private Control? _officeHost;
        private bool WebStageActive => _office != null && !_office.IsDisposed && _officeHost != null && _stagePanel.Controls.Contains(_officeHost);
        private bool UseWebOffice => (_mime == AppStorage.MIME_DOCX || _mime == AppStorage.MIME_XLSX) && OfficeWebView.RuntimeAvailable();
        private bool IsSpreadsheet => _mime == AppStorage.MIME_XLSX || _mime == "text/csv";

        private OfficeReader.Sheet? ReadSpreadsheet()
        {
            DateTime modified = File.GetLastWriteTimeUtc(_filePath);
            if (_spreadsheet == null || modified != _spreadsheetModified)
            {
                _spreadsheet = _mime == "text/csv" ? OfficeReader.ReadCsv(_filePath) : OfficeReader.ReadXlsx(_filePath);
                _spreadsheetModified = modified;
            }
            return _spreadsheet;
        }

        private void ReloadOfficeStage()
        {
            if (IsDisposed || _officeHost == null) return;
            _stagePanel.Controls.Remove(_officeHost);
            _officeHost.Dispose();
            _officeHost = null; _office = null;
            RenderStage();
        }

        /// <summary>Panggung WebView: penampil Word/Excel. Dokumen dirender di thread latar agar UI tetap responsif.</summary>
        private Control BuildOfficeStage(bool isWord)
        {
            var host = new Panel { Dock = DockStyle.Fill, BackColor = Theme.BG };
            var office = new OfficeWebView { Dock = DockStyle.Fill, AllowCopy = !_opt.Secure || _opt.AllowCopy };
            _office = office;
            _officeReady = false;

            office.ZoomChanged += z => { if (IsDisposed) return; _zoom = (float)z; UpdateZoomLabels(); };
            office.DocumentReady += async n =>
            {
                if (IsDisposed) return;
                _officeReady = true;
                office.ApplyPaperTheme(_paperTheme);
                if (n > 0) _subLabel.Text = $"{KindName()} · {n} halaman";
                if (isWord)
                {
                    // halaman lebih lebar dari layar (mis. lanskap): perkecil agar pas lebar; selain itu pakai zoom bawaan
                    double fit = await office.FitWidthAsync();
                    _zoom = (float)Math.Min(fit, _zoom);
                    office.Zoom = _zoom;
                }
                else office.Zoom = _zoom;
                UpdateZoomLabels();
                PrintIfRequested();
            };
            host.Controls.Add(office);
            _officeHost = host;

            string path = _filePath, title = _fileName;
            _ = Task.Run(() => isWord ? Core.Office.DocxHtml.Render(path, title) : Core.Office.XlsxHtml.Render(path, title))
                .ContinueWith(t =>
                {
                    if (office.IsDisposed) { if (t.Status == TaskStatus.RanToCompletion) t.Result.Dispose(); return; }
                    office.BeginInvoke(new Action(async () =>
                    {
                        if (office.IsDisposed) { if (t.Status == TaskStatus.RanToCompletion) t.Result.Dispose(); return; }
                        if (t.Status == TaskStatus.RanToCompletion) await office.LoadAsync(t.Result);
                        else office.ShowMessage("Dokumen tidak dapat dibaca.\n" + (t.Exception?.GetBaseException().Message ?? ""));
                    }));
                });
            return host;
        }

        /// <summary>Ekspor Word/Excel yang tampil ke PDF (tata letak halaman asli, teks tetap bisa dicari).</summary>
        private async Task ExportOfficeToPdfAsync()
        {
            if (!WebStageActive || !_officeReady) { Theme.Toast(DlgOwner, "Tunggu sampai dokumen selesai dimuat."); return; }
            var office = _office!;
            string? path = PickPdfExportPath();
            if (path == null) return;
            string staged = path + "." + Guid.NewGuid().ToString("N") + ".tmp";
            try
            {
                if (await office.SaveAsPdfAsync(staged))
                {
                    File.Move(staged, path, overwrite: true);
                    if (!_closing) RecordPdfExport(path);
                }
                else if (!_closing) Theme.Toast(DlgOwner, "PDF gagal diekspor.");
            }
            catch (Exception ex) { if (!_closing) Ui.ShowError(DlgOwner, ex); }
            finally
            {
                try { if (File.Exists(staged)) File.Delete(staged); } catch { }
            }
        }

        private string? PickPdfExportPath()
        {
            using var dialog = new SaveFileDialog
            {
                Title = "Ekspor ke PDF", Filter = Ui.FilterPdf, DefaultExt = "pdf", AddExtension = true,
                InitialDirectory = AppStorage.OutDir, FileName = AppStorage.SuggestedName(Path.GetFileNameWithoutExtension(_fileName)) + ".pdf"
            };
            return dialog.ShowDialog(DlgOwner) == DialogResult.OK ? dialog.FileName : null;
        }

        private void RecordPdfExport(string path)
        {
            AppStorage.AddRecent(path);
            AppStorage.SetLastJob("Office ke PDF", path);
            if (!_closing) Msg.Saved(DlgOwner, "PDF tersimpan", path, path);
        }

        private void ExportSlidesToPdf()
        {
            if (_opt.Secure || _pagedDocument == null) return;
            string? path = PickPdfExportPath();
            if (path == null) return;
            if (Ui.Busy(DlgOwner, "Mengekspor slide ke PDF…", progress =>
                    PdfToolsX.ExportPresentation(_filePath, path, progress)))
                RecordPdfExport(path);
        }

        private void GoToPage(int pageIdx)
        {
            _pagedCanvas?.GoToPage(pageIdx);
        }

        private void UpdatePageIndicator()
        {
            if (!_pageBox.Focused) _pageBox.Text = (_curPage + 1).ToString(CultureInfo.InvariantCulture);
            _pageTotal.Text = $"/ {PageCount}";
            _pageTotal.Width = TextRenderer.MeasureText(_pageTotal.Text, _pageTotal.Font).Width + S(10);
            _previousPage.Enabled = _curPage > 0;
            _nextPage.Enabled = _curPage + 1 < PageCount;
            _subLabel.Text = $"{KindName()} · {PageCount} {(_isPptx ? "slide" : "halaman")}";
        }

        private void ShowPageMessage(string message, bool allowUnlock = false)
        {
            if (_pageMessage == null)
            {
                var box = new Panel { Dock = DockStyle.Top, Height = S(144), Padding = new Padding(S(18)) };
                _pageMessage = new Label
                {
                    Dock = DockStyle.Top, Height = S(58), Font = Theme.FontBody(11f), ForeColor = Theme.MUTED,
                    TextAlign = ContentAlignment.MiddleLeft, UseMnemonic = false
                };
                _unlockButton = Theme.CreateButton("Masukkan password", true, Theme.ACCENT, S(42), S(200));
                _unlockButton.Location = new Point(S(18), S(88));
                _unlockButton.Click += (s, e) => _ = OpenPagesAsync(askPassword: true);
                box.Controls.AddRange(new Control[] { _unlockButton, _pageMessage });
                _stagePanel.Controls.Add(box);
            }
            _pageMessage.Text = message;
            _unlockButton!.Visible = allowUnlock;
        }

        private async Task OpenPagesAsync(bool askPassword = false)
        {
            try
            {
                if (askPassword && !PdfEngine.EnsureUnlocked(DlgOwner, _filePath)) return;
                ShowPageMessage("Membuka dokumen…");
                var token = _readerLifetime.Token;
                _documentLoad = Task.Run(() => PagedDocument.Open(_filePath, token), token);
                var (status, document) = await _documentLoad;
                if (_closing || IsDisposed) { document?.Dispose(); return; }
                if (document is not { Count: > 0 })
                {
                    document?.Dispose();
                    bool locked = status is PdfOpenStatus.PasswordRequired or PdfOpenStatus.WrongPassword;
                    ShowPageMessage(locked
                        ? "PDF ini memerlukan password."
                        : "Dokumen tidak dapat ditampilkan. Periksa format dan kondisi berkas.", locked);
                    if (locked) _unlockButton?.Focus();
                    return;
                }

                _pagedDocument = document;
                ClearStage();
                _stagePanel.Padding = Padding.Empty;
                _stagePanel.AutoScroll = false;
                _pagedCanvas = new PagedReaderCanvas(document, _zoom, _paperTheme) { Dock = DockStyle.Fill };
                _pagedCanvas.PageChanged += page => { _curPage = page; UpdatePageIndicator(); };
                _stagePanel.Controls.Add(_pagedCanvas);
                // 100% = ukuran asli halaman; halaman yang lebih lebar dari jendela dibuka pas lebar, tanpa gulir mendatar
                _stagePanel.PerformLayout();
                if (_pagedCanvas.FitWidthZoom() is var fit && fit < _zoom) SetZoom(fit);
                foreach (var button in _pageActions) button.Enabled = true;
                UpdatePageIndicator();
                DocumentReady?.Invoke();
                PrintIfRequested();
            }
            catch (OperationCanceledException) when (_closing) { }
            catch (Exception ex)
            {
                if (!_closing && !IsDisposed) ShowPageMessage($"Dokumen gagal dibuka. {ex.Message}");
            }
        }

        private Bitmap ApplyThemeToPage(Bitmap src)
        {
            using var tint = PagedReaderCanvas.CreatePaperTint(_paperTheme);
            if (tint == null) return src;
            var result = new Bitmap(src.Width, src.Height, PixelFormat.Format32bppArgb);
            using var graphics = Graphics.FromImage(result);
            graphics.DrawImage(src, new Rectangle(Point.Empty, src.Size), 0, 0, src.Width, src.Height, GraphicsUnit.Pixel, tint);
            return result;
        }

        /// <summary>
        /// Kosongkan panggung DAN buang kontrol + gambar bertemanya. Controls.Clear() saja tidak membuang apa pun, sehingga
        /// tiap ganti zoom/tema dulu membocorkan satu salinan bitmap per halaman.
        /// </summary>
        private void ClearStage()
        {
            var old = _stagePanel.Controls.Cast<Control>().ToList();
            _stagePanel.Controls.Clear();
            void Dispose(Control c)
            {
                foreach (var ch in c.Controls.Cast<Control>().ToList()) Dispose(ch);
                if (c is PictureBox pb && pb.Image is { } img)
                {
                    pb.Image = null;
                    img.Dispose();
                }
                c.Dispose();
            }
            foreach (var c in old) Dispose(c);
            _pageMessage = null;
            _unlockButton = null;
        }

        private void RenderStage()
        {
            if (_isPdf || _isPptx)
            {
                _pagedCanvas?.SetAppearance(_zoom, _paperTheme);
                UpdateZoomLabels();
                return;
            }
            if (WebStageActive)
            {
                // Word/Excel di WebView: ganti tema tanpa memuat ulang dokumen
                _office!.ApplyPaperTheme(_paperTheme);
                UpdateZoomLabels();
                return;
            }
            _stagePanel.SuspendLayout();
            ClearStage();

            if (UseWebOffice)
            {
                _stagePanel.Padding = Padding.Empty;
                _stagePanel.AutoScroll = false;
                _stagePanel.Controls.Add(BuildOfficeStage(_mime == AppStorage.MIME_DOCX));
            }
            else if (_mime.StartsWith("image/"))
            {
                var raw = PdfEngine.Decode(_filePath, 2200);
                if (_imageTrueWidth <= 0)
                {
                    // 100% = ukuran asli gambar (bukan hasil kecilkan Decode); sisi terpanjang dipakai agar rotasi EXIF tidak mengacaukannya
                    var natural = ImagePixelSize(_filePath) ?? raw.Size;
                    float k = Math.Max(natural.Width, natural.Height) / (float)Math.Max(1, Math.Max(raw.Width, raw.Height));
                    _imageTrueWidth = raw.Width * (k > 0 ? k : 1f) * DeviceDpi / 96f;
                }
                var themed = ApplyThemeToPage(raw);
                if (!ReferenceEquals(themed, raw)) raw.Dispose();   // tema Siang: raw dipakai langsung & dibuang oleh ClearStage
                _imageAspect = (float)themed.Height / Math.Max(1, themed.Width);
                if (!_imageFitted && _stagePanel.ClientSize.Width > 100 && _stagePanel.ClientSize.Height > 100)
                {
                    // gambar yang lebih besar dari jendela dibuka utuh terlihat; yang kecil tampil seukuran aslinya (zoom awal)
                    _imageFitted = true;
                    float fit = ImageFitZoom(page: true);
                    if (fit < _zoom) { _zoom = fit; UpdateZoomLabels(); }
                }
                int w = (int)(_imageTrueWidth * _zoom);
                int h = (int)(_imageAspect * w);
                var pb = new PictureBox
                {
                    Image = themed,
                    SizeMode = PictureBoxSizeMode.Zoom,
                    Size = new Size(w, h),
                    BackColor = GetPaperBackColor(),
                    BorderStyle = BorderStyle.FixedSingle
                };
                _stagePanel.Controls.Add(pb);
            }
            else if (IsSpreadsheet)
            {
                var sheet = ReadSpreadsheet();
                var host = new Panel { Dock = DockStyle.Fill };
                _subLabel.Text = $"{KindName()} · {sheet?.Name ?? "Lembar 1"} · {sheet?.Rows.Count ?? 0} baris";

                var dgv = new DataGridView
                {
                    Dock = DockStyle.Fill, ReadOnly = true, VirtualMode = true,
                    AllowUserToAddRows = false, AllowUserToDeleteRows = false,
                    BackgroundColor = GetPaperBackColor(), ForeColor = GetPaperForeColor(),
                    Font = Theme.FontBody(10f * _zoom),
                    RowHeadersVisible = false, AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.None
                };
                dgv.DefaultCellStyle.BackColor = GetPaperBackColor();
                dgv.DefaultCellStyle.ForeColor = GetPaperForeColor();
                dgv.RowTemplate.Height = Math.Max(S(24), (int)(S(27) * _zoom));
                if (sheet is { Rows.Count: > 0 })
                {
                    int cols = Math.Clamp(sheet.Rows.Max(row => row.Count), 1, 16_384);
                    for (int column = 0; column < cols; column++)
                        dgv.Columns.Add(new DataGridViewTextBoxColumn
                        {
                            HeaderText = XlsxWriter.ColumnName(column),
                            Width = Math.Max(S(64), (int)(S(136) * _zoom)),
                            SortMode = DataGridViewColumnSortMode.NotSortable
                        });
                    dgv.CellValueNeeded += (s, e) =>
                    {
                        var row = sheet.Rows[e.RowIndex];
                        if (e.ColumnIndex < row.Count) e.Value = row[e.ColumnIndex];
                    };
                    dgv.RowCount = sheet.Rows.Count;
                }

                host.Controls.Add(dgv);
                _stagePanel.Controls.Add(host);
            }
            else if (_mime == AppStorage.MIME_DOCX)
            {
                var paras = OfficeReader.ReadDocx(_filePath);
                var card = new CardPanel
                {
                    Width = (int)(S(820) * _zoom),
                    AutoSize = true,
                    BackColor = GetPaperBackColor(),
                    Padding = new Padding(S(32))
                };
                var flow = new FlowLayoutPanel
                {
                    Dock = DockStyle.Top,
                    FlowDirection = FlowDirection.TopDown,
                    WrapContents = false,
                    AutoSize = true
                };

                foreach (var p in paras)
                {
                    FontStyle fs = FontStyle.Regular;
                    if (p.Bold) fs |= FontStyle.Bold;
                    if (p.Italic) fs |= FontStyle.Italic;
                    var lbl = new Label
                    {
                        Text = p.Text,
                        Font = Theme.FontBody(11f * _zoom, fs),
                        ForeColor = GetPaperForeColor(),
                        MaximumSize = new Size((int)(S(740) * _zoom), 0),
                        AutoSize = true,
                        Margin = new Padding(0, 0, 0, 12)
                    };
                    flow.Controls.Add(lbl);
                }
                card.Controls.Add(flow);
                _stagePanel.Controls.Add(card);
            }
            else
            {
                string txt = "";
                try { txt = File.ReadAllText(_filePath); } catch (Exception ex) { AppLog.Write("Teks berkas tidak bisa dibaca", ex); }
                var rtb = new RichTextBox
                {
                    Dock = DockStyle.Fill,
                    ReadOnly = true,
                    BackColor = GetPaperBackColor(),
                    ForeColor = GetPaperForeColor(),
                    Font = Theme.FontMono(10.5f * _zoom),
                    Text = txt,
                    BorderStyle = BorderStyle.None
                };
                _stagePanel.Controls.Add(rtb);
            }

            _stagePanel.ResumeLayout();
        }

        private async void StartVoiceReader()
        {
            string text = "";
            if (_isPptx)
            {
                try { text = string.Join("\n\n", PptxRenderer.SlideTexts(_filePath).Select((t, i) => $"Slide {i + 1}:\n{t}")); } catch (Exception ex) { AppLog.Write("Bacakan: teks slide tidak bisa dibaca", ex); }
            }
            else if (_isPdf && _pagedDocument is { } document)
            {
                var range = (First: _curPage, Last: _curPage);
                if (document.Count > 1)
                {
                    using var dialog = new Dlg("Bacakan PDF", "Pilih rentang halaman yang ingin didengar.", 435);
                    var first = dialog.Number("Mulai halaman", 1, document.Count, _curPage + 1);
                    var last = dialog.Number("Sampai halaman", 1, document.Count, Math.Min(document.Count, _curPage + 10));
                    dialog.Action("Baca", true, () =>
                    {
                        if (first.Value > last.Value) { Theme.Toast(dialog, "Halaman awal harus sebelum atau sama dengan halaman akhir."); return; }
                        range = ((int)first.Value - 1, (int)last.Value - 1);
                        dialog.DialogResult = DialogResult.OK;
                    });
                    dialog.Action("Batal", false, dialog.Close, Theme.TEXT);
                    if (dialog.ShowDialog(DlgOwner) != DialogResult.OK) return;
                }
                var (ok, result) = Ui.Busy(DlgOwner, "Membaca teks pada halaman terpilih…", progress =>
                {
                    PdfFile? file = null;
                    try { file = PdfToolsX.OpenPdf(_filePath); }
                    catch (PdfException) { }
                    if (file != null && !file.CanExtract) throw new InvalidOperationException("Pemilik PDF membatasi pengambilan teks.");
                    var originalPages = file?.Pages();
                    int count = range.Last - range.First + 1;
                    var pages = new List<string>();
                    string? ocrError = null;
                    for (int i = range.First; i <= range.Last; i++)
                    {
                        string pageText = file != null && originalPages != null && i < originalPages.Count
                            ? PdfLayout.ReadText(file, originalPages[i])
                            : "";
                        if (string.IsNullOrWhiteSpace(pageText) && ocrError == null)
                        {
                            using var bitmap = document.Render(i, 1700);
                            pageText = PdfEngine.RunOcr(bitmap).Text;
                            ocrError = PdfEngine.LastOcrError;
                        }
                        if (!string.IsNullOrWhiteSpace(pageText)) pages.Add($"Halaman {i + 1}:\n{pageText}");
                        progress(i - range.First + 1, count);
                    }
                    return (Text: string.Join("\n\n", pages), OcrError: ocrError);
                });
                if (!ok) return;
                if (string.IsNullOrWhiteSpace(result.Text))
                {
                    Theme.Toast(DlgOwner, result.OcrError ?? "Tidak ada teks yang dapat dibacakan.");
                    return;
                }
                text = result.Text;
            }
            else if (WebStageActive)
            {
                var office = _office!;
                try { text = await office.AllTextAsync(); }
                catch (Exception ex) { if (!_closing) Ui.ShowError(DlgOwner, ex); return; }
                if (_closing || IsDisposed) return;
            }
            else if (_mime == AppStorage.MIME_DOCX)
            {
                text = OfficeReader.ReadDocxText(_filePath);
            }
            else if (IsSpreadsheet)
            {
                var sh = ReadSpreadsheet();
                if (sh != null)
                    text = string.Join("\n", sh.Rows.Select((r, i) => $"Baris {i + 1}: " + string.Join(", ", r)));
            }
            else if (_mime.StartsWith("image/"))
            {
                var (ok, result) = Ui.Busy(DlgOwner, "Mengenali teks pada gambar…", _ =>
                {
                    using var bitmap = PdfEngine.Decode(_filePath, 2200);
                    return PdfEngine.RunOcr(bitmap).Text;
                });
                if (!ok) return;
                if (string.IsNullOrWhiteSpace(result))
                {
                    Theme.Toast(DlgOwner, PdfEngine.LastOcrError ?? "Tidak ada teks yang dapat dibacakan.");
                    return;
                }
                text = result;
            }
            else
            {
                try { text = File.ReadAllText(_filePath); } catch (Exception ex) { AppLog.Write("Bacakan: teks berkas tidak bisa dibaca", ex); }
            }

            VoiceReaderManager.ShowVoiceReaderDialog(DlgOwner, _fileName, text);
        }

        private void PrintCurrentDocument()
        {
            if (_opt.Secure && !_opt.AllowPrint) { Theme.Toast(DlgOwner, "Pemilik dokumen menonaktifkan cetak."); return; }
            if (_pagedDocument is { } paged)
            {
                try { PrintHelper.PrintDocumentPages(DlgOwner, paged, _fileName); }
                catch (Exception ex) { Ui.ShowError(DlgOwner, ex); }
            }
            else if (WebStageActive)
                _office!.Print();   // cetak sesuai tata letak halaman asli (tabel, gambar, header/footer)
            else if (_mime == AppStorage.MIME_DOCX)
                PrintHelper.PrintText(DlgOwner, _fileName, OfficeReader.ReadDocxText(_filePath));
            else if (IsSpreadsheet && ReadSpreadsheet() is { } sheet)
                PrintHelper.PrintSpreadsheet(DlgOwner, _fileName, sheet.Rows, sheet.BoldRows);
            else if (_mime.StartsWith("image/"))
            {
                using var bmp = PdfEngine.Decode(_filePath, 1800);
                PrintHelper.PrintBitmap(DlgOwner, bmp, _fileName);
            }
            else
            {
                string txt = File.Exists(_filePath) ? File.ReadAllText(_filePath) : _fileName;
                PrintHelper.PrintText(DlgOwner, _fileName, txt);
            }
        }

        /// <summary>Sunting .pptx di Editor Presentasi; bila berkas ini disimpan ulang, Reader memuat versi terbaru.</summary>
        private void EditThisPresentation()
        {
            if (EditorWindows.Activate(_filePath)) return;
            var editor = new SlideEditorForm(_filePath);
            editor.FormClosed += (_, _) =>
            {
                // disimpan ke berkas lain: Reader tetap menampilkan berkas ini, jadi beri tahu di mana salinannya
                if (IsDisposed || Disposing || editor.SavedPath is not { } saved) return;
                if (!string.Equals(saved, _filePath, StringComparison.OrdinalIgnoreCase))
                    Theme.Toast(DlgOwner, $"Tersimpan sebagai salinan: {Path.GetFileName(saved)}");
            };
            OpenEditor(editor, ReloadPages);
        }

        private void EditThisPdf()
        {
            if (EditorWindows.Activate(_filePath)) return;
            var editor = new PdfEditorForm(_filePath, DlgOwner);
            if (!editor.Ready)
            {
                editor.Dispose();
                return;
            }
            // Editor memberi tahu lokasi simpan sendiri. Bila berkas ini yang ditimpa, Reader memuat versi terbarunya.
            OpenEditor(editor, ReloadPages);
        }

        /// <summary>Muat ulang PDF/slide setelah berkasnya disimpan ulang oleh editor.</summary>
        private void ReloadPages()
        {
            var old = _pagedDocument;
            var pending = _pagedCanvas?.PendingRender ?? Task.CompletedTask;
            _pagedDocument = null;
            _pagedCanvas = null;
            ClearStage();
            _stagePanel.Padding = new Padding(S(24));
            _stagePanel.AutoScroll = true;
            foreach (var c in _pageActions) c.Enabled = false;
            _ = ReleasePagesAsync(pending, old);
            _ = OpenPagesAsync();
        }

        private void ShowSignDialog()
        {
            using var dlg = new Form
            {
                Text = "Bubuhkan tanda tangan",
                Size = new Size(480, 380),
                StartPosition = FormStartPosition.CenterParent,
                FormBorderStyle = FormBorderStyle.FixedDialog,
                MaximizeBox = false,
                MinimizeBox = false,
                BackColor = Theme.SURFACE
            };

            var lbl = new Label
            {
                Text = $"Gambar tanda tangan untuk halaman {_curPage + 1} dari {PageCount}",
                Font = Theme.FontLabel(10f),
                Location = new Point(20, 16),
                AutoSize = true
            };

            var pad = new SignaturePadControl { Location = new Point(20, 44), Size = new Size(420, 170) };

            var lblPos = new Label { Text = "Posisi", Font = Theme.FontLabel(9.5f), Location = new Point(20, 228), AutoSize = true };
            var cmbPos = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Location = new Point(80, 224), Width = 150 };
            cmbPos.Items.AddRange(new object[] { "Kiri bawah", "Tengah bawah", "Kanan bawah" });
            cmbPos.SelectedIndex = 2;

            var btnClear = Theme.CreateButton("Bersihkan", false, Theme.TEXT, 36, 110);
            btnClear.Location = new Point(20, 274);
            btnClear.Click += (s, e) => pad.Clear();

            var btnApply = Theme.CreateButton("Tempel tanda tangan ke PDF", true, Theme.TEAL, 36, 300);
            btnApply.Location = new Point(140, 274);
            btnApply.Click += (s, e) =>
            {
                using var sigBmp = pad.ToBitmap();
                if (sigBmp == null)
                {
                    Theme.Toast(dlg, "Tanda tangan masih kosong");
                    return;
                }
                string outPdf = AppStorage.NamedOut("TTD_" + AppStorage.BaseName(_fileName), "pdf");
                int page = _curPage + 1, position = cmbPos.SelectedIndex;
                if (!Ui.Busy(dlg, "Menempelkan tanda tangan…", _ => PdfEngine.Sign(_filePath, sigBmp, page, position, outPdf))) return;
                AppStorage.AddRecent(outPdf);
                AppStorage.SetLastJob("Tanda tangan PDF", outPdf);
                dlg.Close();
                Msg.Saved(DlgOwner, "Tanda tangan ditempel", $"Disimpan di:\n{outPdf}", outPdf);
            };

            // Pustaka TTD & stempel tersimpan (atau buat & simpan yang baru)
            var btnLib = Theme.CreateButton("Dari pustaka…", false, Theme.ACCENT, 36, 140);
            btnLib.Location = new Point(300, 220);
            btnLib.Click += (s, e) =>
            {
                using var sig = Ui.PickStamp(dlg, "Pilih tanda tangan / stempel");
                if (sig == null) return;
                string outPdf = AppStorage.NamedOut("TTD_" + AppStorage.BaseName(_fileName), "pdf");
                int page = _curPage + 1, position = cmbPos.SelectedIndex;
                if (!Ui.Busy(dlg, "Menempelkan tanda tangan…", _ => PdfEngine.Sign(_filePath, sig, page, position, outPdf))) return;
                AppStorage.AddRecent(outPdf);
                AppStorage.SetLastJob("Tanda tangan PDF", outPdf);
                dlg.Close();
                Msg.Saved(DlgOwner, "Tanda tangan ditempel", $"Disimpan di:\n{outPdf}", outPdf);
            };

            dlg.Controls.AddRange(new Control[] { lbl, pad, lblPos, cmbPos, btnLib, btnClear, btnApply });
            Theme.ScaleRawDialog(dlg);
            dlg.ShowDialog(DlgOwner);
        }

        private void ShowMoreMenu(Control anchor)
        {
            var menu = new ContextMenuStrip { Font = Theme.FontBody(10f) };
            var owned = new List<Image>();
            Image? Ico(string? name)
            {
                if (name == null || !DepupIcons.Has(name)) return null;
                var b = DepupIcons.Render(name, S(18), Theme.TEXT);
                owned.Add(b);
                return b;
            }
            ToolStripMenuItem Add(string text, string? icon, Action act)
            {
                var it = new ToolStripMenuItem(text, Ico(icon), (s, e) => act());
                menu.Items.Add(it);
                return it;
            }
            void Sep() { if (menu.Items.Count > 0 && menu.Items[menu.Items.Count - 1] is not ToolStripSeparator) menu.Items.Add(new ToolStripSeparator()); }

            // tombol yang tidak muat di bilah (jendela sempit) muncul di sini, urutannya sama dengan di bilah
            foreach (var it in _bar.Overflow) Add(it.MenuText!, it.MenuIcon, it.MenuAction!);
            if (_themeItem.Shown && !_themeItem.OnBar)
            {
                var sub = new ToolStripMenuItem("Warna kertas", Ico("palette"));
                AddThemeItems(sub.DropDownItems, owned);
                menu.Items.Add(sub);
            }

            Sep();
            if (_opt.Secure)
            {
                if (_opt.ExportOriginal != null) Add("Ekspor PDF asli…", "lock", () => _opt.ExportOriginal(DlgOwner));
                if (_opt.ForgetAccessCode != null) Add("Lupakan kode akses di PC ini", "close", () => _opt.ForgetAccessCode(DlgOwner));
            }
            else
            {
                if (ExportPdfAction() is { } export) Add("Ekspor ke PDF…", "pdf", export).Enabled = !WebStageActive || _officeReady;
                if (_isPdf && PageCount > 0)
                    Add("Ambil gambar di dalam PDF…", "image", () =>
                    {
                        var (ok, n) = Ui.Busy(DlgOwner, "Mengambil gambar asli di PDF…",
                            progress => PdfToolsX.ExtractEmbeddedImages(_filePath, AppStorage.PicturesDir, AppStorage.BaseName(_fileName), progress));
                        if (!ok) return;
                        if (n > 0) Msg.Saved(DlgOwner, "Gambar tersimpan", $"{n} gambar disimpan di folder Gambar.", AppStorage.PicturesDir);
                        else Theme.Toast(DlgOwner, "Tidak ada gambar tertanam yang dapat disimpan.");
                    });
                if (!_opt.Preview)
                {
                    Sep();
                    Add("Ubah nama…", "edit", RenameThisFile);
                    Add("Tampilkan di folder", "folder", () => ShellOpen.Reveal(_filePath));
                }
            }
            if (menu.Items.Count > 0 && menu.Items[menu.Items.Count - 1] is ToolStripSeparator last) menu.Items.Remove(last);
            ShowMenu(menu, anchor, owned);
        }

        private async void RenameThisFile()
        {
            if (_opt.Rename != null)
            {
                if (await _opt.Rename(_filePath) && !IsDisposed) Close();
                return;
            }
            string? input = PromptInput("Ubah nama berkas", _fileName, "Nama baru", Path.GetFileNameWithoutExtension(_fileName));
            if (!string.IsNullOrWhiteSpace(input))
            {
                string? renamed = AppStorage.RenameFile(_filePath, input);
                if (renamed != null) Close();
                else Theme.Toast(this, "Nama tidak dapat disimpan. Periksa nama atau pilih nama lain.");
            }
        }

        /// <summary>Satu isian teks (sama dengan dialog Ubah nama di jendela utama). null = dibatalkan.</summary>
        private string? PromptInput(string title, string subtitle, string label, string defaultVal)
        {
            using var d = new Dlg(title, subtitle, 460);
            var txt = d.Field(label, defaultVal);
            string? result = null;
            d.Action("Simpan", true, () => { result = txt.Text.Trim(); d.Close(); });
            d.Action("Batal", false, d.Close, Theme.TEXT);
            d.Shown += (s, e) => { txt.Focus(); txt.SelectAll(); };
            d.ShowDialog(DlgOwner);
            return result;
        }
    }
}
