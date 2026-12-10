using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using DepupOfficeDesktop.Controls;
using DepupOfficeDesktop.Core;
using DepupOfficeDesktop.Core.Office;

namespace DepupOfficeDesktop.Forms
{
    // Editor Word: pita dan menunya. Bagian lain kelas ini ada di DocEditorForm*.cs.
    public partial class DocEditorForm
    {
        // ================================================================ UI (pita gaya Microsoft Word)
        private readonly ToolTip _tips = new();
        private OfficeRibbon _ribbon = null!;
        private OfficeStatusBar _statusBar = null!;
        private readonly Dictionary<string, OfficeButton> _marks = new();

        /// <summary>Tombol pita: aksi lalu fokus kembali ke paragraf (pilihan teks tetap).</summary>
        private OfficeButton Btn(string glyph, string label, string tip, Action act, OfficeButtonKind kind = OfficeButtonKind.Small, bool menu = false)
        {
            var b = new OfficeButton(glyph, label, tip, kind) { DropDown = menu };
            b.Click += (s, e) => { act(); if (!menu) _current?.Focus(); };
            _tips.SetToolTip(b, tip);
            return b;
        }

        private OfficeButton IconBtn(string glyph, string tip, Action act, bool menu = false) => Btn(glyph, "", tip, act, OfficeButtonKind.Icon, menu);

        // ---- galeri gaya: ubin bergaya pratinjau + menu semua gaya
        private readonly Dictionary<StdStyle, OfficeButton> _styleTiles = new();
        private OfficeButton? _styleMore;
        private StdStyle _caretStyle;

        /// <summary>Huruf pratinjau tiap gaya di pita & menu (meniru tampilan gayanya di dokumen).</summary>
        private static Font StylePreviewFont(StdStyle s) => s switch
        {
            StdStyle.Title => Theme.FontBody(10.5f),
            StdStyle.Subtitle => Theme.FontBody(9f, FontStyle.Italic),
            StdStyle.H1 => Theme.FontBody(10f, FontStyle.Bold),
            StdStyle.H2 => Theme.FontBody(9.25f, FontStyle.Bold),
            StdStyle.H3 => Theme.FontBody(9f, FontStyle.Bold),
            StdStyle.Quote => Theme.FontBody(9f, FontStyle.Italic),
            _ => Theme.FontBody(9f),
        };

        private OfficeButton StyleTile(StdStyle s)
        {
            string label = StdStyles.Label(s);
            var b = Btn("", label, "Gaya " + label, () => ApplyStyle(s));
            b.Font = StylePreviewFont(s);
            b.Size = b.GetPreferredSize(Size.Empty);
            b.Checked = s == _caretStyle;
            _styleTiles[s] = b;
            return b;
        }

        private void ShowStyleMenu()
        {
            var m = new ContextMenuStrip();
            foreach (StdStyle s in Enum.GetValues(typeof(StdStyle)))
            {
                var st = s;
                m.Items.Add(new ToolStripMenuItem(StdStyles.Label(st), null, (_, _) => { ApplyStyle(st); _current?.Focus(); })
                {
                    Font = StylePreviewFont(st), Checked = st == _caretStyle
                });
            }
            m.Closed += (s, e) => BeginInvoke(new Action(m.Dispose));
            var anchor = _styleMore ?? (Control)this;
            m.Show(anchor, new Point(0, anchor.Height));
        }

        /// <summary>Sorot ubin gaya paragraf di kursor; gaya di luar ubin tampil di tombol "Gaya lain".</summary>
        private void MarkStyle(StdStyle s)
        {
            _caretStyle = s;
            foreach (var (k, b) in _styleTiles) if (!b.IsDisposed) b.Checked = k == s;
            if (_styleMore is { IsDisposed: false } more)
            {
                bool other = !_styleTiles.ContainsKey(s);
                more.Text = other ? StdStyles.Label(s) : "Gaya lain";
                more.Checked = other;
            }
        }

        private OfficeButton Mark(string key, OfficeButton b) { _marks[key] = b; return b; }

        private void BuildUi()
        {
            int S(int v) => Theme.S(v);
            // ---- bilah judul: Kembali · W · Simpan/Urungkan/Ulangi · judul · Pratinjau · Simpan
            _titleLbl = new Label { AutoSize = true, Font = Theme.FontHead(12f), ForeColor = Theme.TEXT, UseMnemonic = false };
            var top = new OfficeHeader(OfficeApp.Word, _titleLbl, Close);
            top.AddQuick("save", "Simpan (Ctrl+S)", () => Save());
            _undoBtn = top.AddQuick("undo", "Urungkan (Ctrl+Z)", Undo);
            _redoBtn = top.AddQuick("redo", "Ulangi (Ctrl+Y)", Redo);
            PaintUndo();
            top.AddAction("Pratinjau / PDF", "Pratinjau cetak & ekspor PDF", false, PreviewDoc);
            top.AddAction("Simpan", "Simpan (Ctrl+S)", true, () => Save());

            // ---- kotak pilihan huruf & ukuran (tetap hidup di tab Beranda)
            _cmbFont = new ComboBox { DropDownStyle = ComboBoxStyle.DropDown, Width = S(150), Font = Theme.FontBody(9f), FlatStyle = FlatStyle.System, AccessibleName = "Jenis huruf" };
            _cmbFont.Items.AddRange(new object[] { "Calibri", "Arial", "Times New Roman", "Cambria", "Georgia", "Verdana", "Tahoma", "Segoe UI", "Garamond", "Book Antiqua", "Century Gothic", "Comic Sans MS", "Courier New", "Bookman Old Style" });
            _cmbFont.SelectionChangeCommitted += (s, e) => { if (_cmbFont.SelectedItem is string f) ApplyChar(c => c with { Font = f }); _current?.Focus(); };
            _cmbFont.KeyDown += (s, e) => { if (e.KeyCode == Keys.Enter) { e.SuppressKeyPress = true; var f = _cmbFont.Text.Trim(); if (f.Length > 0) ApplyChar(c => c with { Font = f }); _current?.Focus(); } };
            _cmbSize = new ComboBox { DropDownStyle = ComboBoxStyle.DropDown, Width = S(54), Font = Theme.FontBody(9f), FlatStyle = FlatStyle.System, AccessibleName = "Ukuran huruf" };
            _cmbSize.Items.AddRange(new object[] { "8", "9", "10", "10.5", "11", "12", "14", "16", "18", "20", "24", "28", "36", "48", "72" });
            void SetSize() { if (double.TryParse(_cmbSize.Text.Replace(',', '.'), System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out var pt) && pt >= 1 && pt <= 400) ApplyChar(c => c with { Sz = (int)Math.Round(pt * 2) }); }
            _cmbSize.SelectionChangeCommitted += (s, e) => BeginInvoke(new Action(() => { SetSize(); _current?.Focus(); }));
            _cmbSize.KeyDown += (s, e) => { if (e.KeyCode == Keys.Enter) { e.SuppressKeyPress = true; SetSize(); _current?.Focus(); } };

            _ribbon = new OfficeRibbon(OfficeApp.Word, new[] { "Beranda", "Sisipkan", "Tata letak", "Tinjau", "Tampilan" }, BuildRibbonTab);
            _ribbon.FileMenuRequested += _ => ShowFileMenu();
            _ribbon.TabChanged += _ => SyncToolbar();

            // ---- status: halaman · kata · zoom
            _statusBar = new OfficeStatusBar(OfficeApp.Word, zoom: true, min: 50, max: 250);
            _statusBar.ZoomChanged += pct => SetZoom(pct / 100f);
            _statusLbl = _statusBar.LeftLabel;

            // ---- kertas: hanya blok di sekitar layar yang dibuatkan kontrol, dokumen ratusan halaman tetap ringan
            _vp = new DocViewport(Units, MakeUnitControl, EstimateUnit) { Dock = DockStyle.Fill, BackColor = Theme.CANVAS };
            Theme.DarkScrollbars(_vp);
            _vp.Keep = c => c.ContainsFocus || (_current is { IsDisposed: false } cur && c.Contains(cur));
            _vp.Removing += c => { if (_current != null && (ReferenceEquals(c, _current) || c.Contains(_current))) _current = null; };
            _vp.EmptyClick += OnPaperClick;
            HookHeaderFooter();
            // paragraf raksasa: kotaknya setinggi layar, jadi ikut berubah saat jendela diubah ukurannya
            _vp.Resize += (s, e) => { foreach (var c in _vp.LiveControls()) if (c is ParaHost { Box: { Windowed: true } b }) b.RefitWindow(); };

            Controls.Add(_vp);
            Controls.Add(_statusBar);
            if (_recovered != null)
            {
                _recoveredNotice = AutoRecover.RecoveredNotice(_recovered, _savePath);
                Controls.Add(_recoveredNotice);
            }
            Controls.Add(_ribbon);
            Controls.Add(top);
            UpdateTitle();
        }

        private void BuildRibbonTab(int tab, OfficeRibbonPage page)
        {
            switch (tab)
            {
                case 0:   // Beranda
                    page.Group("Papan klip")
                        .Large(Btn("paste", "Tempel", "Tempel (Ctrl+V)", () => { if (_current != null) PasteText(_current); }, OfficeButtonKind.Large))
                        .Stack(Btn("cut", "Potong", "Potong (Ctrl+X)", () => { if (_current is { } b && b.SelectionLength > 0) { TypingSnapshot(); b.Cut(); MarkDirty(); } }),
                               Btn("copy", "Salin", "Salin (Ctrl+C)", () => { if (_current is { } b && b.SelectionLength > 0) b.Copy(); }),
                               Btn("format_clear", "Hapus format", "Hapus format karakter", () => ApplyChar(_ => CharFmt.EMPTY)));
                    var color = IconBtn("font_color", "Warna teks", PickColor, menu: true); color.Swatch = Color.FromArgb(0xC0, 0, 0);
                    var hl = IconBtn("highlight", "Warna stabilo", PickHighlight, menu: true); hl.Swatch = Color.FromArgb(0xFF, 0xE6, 0x00);
                    page.Group("Font").Rows(
                        new Control[] { _cmbFont, _cmbSize, IconBtn("font_grow", "Perbesar huruf (Ctrl+])", () => StepFont(1)), IconBtn("font_shrink", "Perkecil huruf (Ctrl+[)", () => StepFont(-1)), IconBtn("case", "Ubah huruf besar/kecil", CaseMenu, menu: true) },
                        new Control[]
                        {
                            Mark("b", IconBtn("bold", "Tebal (Ctrl+B)", () => ToggleChar(c => c.B == true, (c, v) => c with { B = v }))),
                            Mark("i", IconBtn("italic", "Miring (Ctrl+I)", () => ToggleChar(c => c.I == true, (c, v) => c with { I = v }))),
                            Mark("u", IconBtn("underline", "Garis bawah (Ctrl+U)", () => ToggleChar(c => c.U == true, (c, v) => c with { U = v }))),
                            Mark("s", IconBtn("strike", "Coret", () => ToggleChar(c => c.S == true, (c, v) => c with { S = v }))),
                            Mark("sub", IconBtn("subscript", "Subskrip (H₂O)", () => ToggleChar(c => c.Va == 2, (c, v) => c with { Va = v ? 2 : 0 }))),
                            Mark("sup", IconBtn("superscript", "Superskrip (x²)", () => ToggleChar(c => c.Va == 1, (c, v) => c with { Va = v ? 1 : 0 }))),
                            color, hl,
                        });
                    page.Group("Paragraf").Rows(
                        new Control[]
                        {
                            Mark("bul", IconBtn("list_bullet", "Daftar poin", () => ToggleList(true))),
                            Mark("num", IconBtn("list_number", "Daftar nomor", () => ToggleList(false))),
                            IconBtn("indent_dec", "Kurangi indentasi", () => Indent(-1)),
                            IconBtn("indent_inc", "Tambah indentasi", () => Indent(1)),
                            IconBtn("line_spacing", "Spasi baris & paragraf", LineSpacingMenu, menu: true),
                        },
                        new Control[]
                        {
                            Mark("a0", IconBtn("align_left", "Rata kiri (Ctrl+L)", () => ApplyPara(p => p with { Align = 0 }))),
                            Mark("a1", IconBtn("align_center", "Rata tengah (Ctrl+E)", () => ApplyPara(p => p with { Align = 1 }))),
                            Mark("a2", IconBtn("align_right", "Rata kanan (Ctrl+R)", () => ApplyPara(p => p with { Align = 2 }))),
                            Mark("a3", IconBtn("align_justify", "Rata kiri-kanan (Ctrl+J)", () => ApplyPara(p => p with { Align = 3 }))),
                        });
                    // galeri gaya seperti Word: tiap ubin digambar dengan gayanya sendiri, gaya di kursor disorot
                    _styleTiles.Clear();
                    _styleMore = Btn("", "Gaya lain", "Semua gaya paragraf", ShowStyleMenu, menu: true);
                    page.Group("Gaya").Rows(
                        new Control[] { StyleTile(StdStyle.Normal), StyleTile(StdStyle.H1), StyleTile(StdStyle.H2) },
                        new Control[] { StyleTile(StdStyle.Title), _styleMore });
                    MarkStyle(_caretStyle);
                    page.Group("Pengeditan").Stack(
                        Btn("find", "Cari", "Cari (Ctrl+F)", () => ShowFindReplace(false)),
                        Btn("replace", "Ganti", "Ganti (Ctrl+H)", () => ShowFindReplace(true)));
                    break;
                case 1:   // Sisipkan
                    page.Group("Halaman").Large(Btn("page_break", "Pemisah\nhalaman", "Sisipkan pemisah halaman (Ctrl+Enter)", InsertPageBreak, OfficeButtonKind.Large));
                    page.Group("Tabel").Large(Btn("table", "Tabel", "Sisipkan tabel", InsertTable, OfficeButtonKind.Large));
                    page.Group("Ilustrasi")
                        .Large(Btn("image", "Gambar", "Sisipkan gambar dari berkas", InsertImage, OfficeButtonKind.Large))
                        .Large(Btn("sign", "Tanda\ntangan", "Sisipkan tanda tangan / stempel dari pustaka", InsertSignature, OfficeButtonKind.Large));
                    page.Group("Tautan").Large(Btn("link", "Tautan", "Sisipkan atau ubah tautan web / email (Ctrl+K)", () => LinkDialog(), OfficeButtonKind.Large));
                    page.Group("Header & footer")
                        .Large(Btn("header_footer", "Header &\nfooter", "Teks di bagian atas dan bawah setiap halaman", () => HeaderFooterDialog(), OfficeButtonKind.Large))
                        .Large(Btn("page_number", "Nomor\nhalaman", "Tambahkan nomor halaman", PageNumberMenu, OfficeButtonKind.Large, menu: true));
                    break;
                case 2:   // Tata letak
                    page.Group("Pengaturan halaman")
                        .Large(Btn("margins", "Margin", "Margin halaman", MarginMenu, OfficeButtonKind.Large, menu: true))
                        .Large(Btn("orientation", "Orientasi", "Potret atau lanskap", OrientationMenu, OfficeButtonKind.Large, menu: true))
                        .Large(Btn("page", "Ukuran", "Ukuran kertas", PaperMenu, OfficeButtonKind.Large, menu: true))
                        .Large(Btn("page_setup", "Atur\nhalaman", "Ukuran kertas, orientasi & margin", PageSetupDialog, OfficeButtonKind.Large))
                        .Large(Btn("page_break", "Pemisah", "Sisipkan pemisah halaman", InsertPageBreak, OfficeButtonKind.Large));
                    page.Group("Paragraf").Stack(
                        Btn("indent_inc", "Tambah indentasi", "Tambah indentasi", () => Indent(1)),
                        Btn("indent_dec", "Kurangi indentasi", "Kurangi indentasi", () => Indent(-1)),
                        Btn("line_spacing", "Spasi", "Spasi baris & paragraf", LineSpacingMenu, menu: true));
                    break;
                case 3:   // Tinjau
                    page.Group("Pemeriksaan").Large(Btn("word_count", "Jumlah\nkata", "Statistik dokumen", ShowWordCount, OfficeButtonKind.Large));
                    page.Group("Ucapan").Large(Btn("volume", "Bacakan", "Bacakan dokumen dengan suara", () =>
                        VoiceReaderManager.ShowVoiceReaderDialog(this, _displayName, string.Join("\n", _doc.AllParas().Select(p => p.Text))), OfficeButtonKind.Large));
                    page.Group("Lindungi").Large(Btn("lock", "Batasi\npengeditan", "Kunci dokumen (hanya-baca + password) atau lepas kunci", ProtectMenu, OfficeButtonKind.Large, menu: true));
                    break;
                default:  // Tampilan
                    page.Group("Zoom")
                        .Large(Btn("zoom_in", "Zoom", "Pilih tingkat zoom", ZoomMenu, OfficeButtonKind.Large, menu: true))
                        .Large(Btn("zoom_100", "100%", "Ukuran asli (100%)", () => SetZoom(1f), OfficeButtonKind.Large))
                        .Large(Btn("page", "Lebar\nhalaman", "Paskan lebar halaman dengan jendela", FitPageWidth, OfficeButtonKind.Large));
                    page.Group("Pratinjau").Large(Btn("preview", "Pratinjau\n& PDF", "Pratinjau cetak, cetak & ekspor PDF", PreviewDoc, OfficeButtonKind.Large));
                    break;
            }
        }

        private void ShowFileMenu()
        {
            var m = new ContextMenuStrip { Font = Theme.FontBody(10f) };
            m.Items.Add("Simpan\tCtrl+S", DepupIcons.Render("download", Theme.S(18), Theme.TEXT), (s, e) => Save());
            m.Items.Add("Simpan sebagai…\tCtrl+Shift+S", null, (s, e) => SaveAs());
            m.Items.Add("Cetak…\tCtrl+P", DepupIcons.Render("print", Theme.S(18), Theme.TEXT), (s, e) => PrintDoc());
            m.Items.Add("Pratinjau & ekspor PDF…", DepupIcons.Render("pdf", Theme.S(18), Theme.TEXT), (s, e) => PreviewDoc());
            m.Items.Add(new ToolStripSeparator());
            m.Items.Add("Pengaturan halaman…", null, (s, e) => PageSetupDialog());
            m.Items.Add(new ToolStripSeparator());
            m.Items.Add("Tutup", DepupIcons.Render("close", Theme.S(18), Theme.TEXT), (s, e) => Close());
            _ribbon.ShowFileMenu(m);
        }

        private void StepFont(int dir)
        {
            var b = _current; if (b == null) return;
            int[] steps = { 16, 18, 20, 21, 22, 24, 28, 32, 36, 40, 48, 56, 72, 96, 144 };
            int cur = b.EffectiveAtSelection().Sz ?? 22;
            int next = dir > 0 ? steps.FirstOrDefault(v => v > cur, Math.Min(800, cur + 8)) : steps.LastOrDefault(v => v < cur, Math.Max(2, cur - 2));
            ApplyChar(c => c with { Sz = next });
            SyncToolbar();
        }

        private void CaseMenu()
        {
            var m = new ContextMenuStrip();
            m.Items.Add("HURUF BESAR SEMUA", null, (s, e) => ChangeCase(true));
            m.Items.Add("huruf kecil semua", null, (s, e) => ChangeCase(false));
            m.Show(Cursor.Position);
        }

        private void ProtectMenu()
        {
            bool locked = _protectPw != null || (!_removeProtection && _savePath != null && DocxProtect.Of(_savePath) != null);
            if (locked) { _protectPw = null; _removeProtection = true; MarkDirty(); Theme.Toast(this, "Kunci dilepas saat dokumen disimpan"); }
            else LockDocument();
        }

        private void SetPage(Func<PageSetup, PageSetup> change)
        {
            Snapshot();
            _doc.Page = change(Page);
            MarkDirty();
            RebuildDocument(_current?.Para, _current?.SelectionStart ?? 0, keepHeights: 0);
        }

        private void MarginMenu()
        {
            var m = new ContextMenuStrip();
            foreach (var (label, v) in new[] { ("Normal (2,54 cm)", 1440), ("Sempit (1,27 cm)", 720), ("Sedang (1,9 cm)", 1080), ("Lebar (3,8 cm)", 2160), ("Standar Indonesia (2,5 cm)", 1417) })
            {
                var it = new ToolStripMenuItem(label) { Checked = Page.Top == v && Page.Left == v };
                it.Click += (s, e) => SetPage(p => p with { Top = v, Right = v, Bottom = v, Left = v });
                m.Items.Add(it);
            }
            m.Items.Add(new ToolStripSeparator());
            m.Items.Add("Margin khusus…", null, (s, e) => PageSetupDialog());
            m.Show(Cursor.Position);
        }

        private void OrientationMenu()
        {
            var m = new ContextMenuStrip();
            bool land = Page.W > Page.H;
            var p1 = new ToolStripMenuItem("Potret") { Checked = !land };
            p1.Click += (s, e) => { if (land) SetPage(p => p with { W = Math.Min(p.W, p.H), H = Math.Max(p.W, p.H), Landscape = false }); };
            var p2 = new ToolStripMenuItem("Lanskap") { Checked = land };
            p2.Click += (s, e) => { if (!land) SetPage(p => p with { W = Math.Max(p.W, p.H), H = Math.Min(p.W, p.H), Landscape = true }); };
            m.Items.AddRange(new ToolStripItem[] { p1, p2 });
            m.Show(Cursor.Position);
        }

        private void PaperMenu()
        {
            var m = new ContextMenuStrip();
            bool land = Page.W > Page.H;
            int sw = Math.Min(Page.W, Page.H), sh = Math.Max(Page.W, Page.H);
            foreach (var (label, w, h) in new[] { ("A4 (21 × 29,7 cm)", 11906, 16838), ("Letter (21,6 × 27,9 cm)", 12240, 15840), ("F4 / Folio (21,5 × 33 cm)", 11907, 18720), ("Legal (21,6 × 35,6 cm)", 12240, 20160) })
            {
                var it = new ToolStripMenuItem(label) { Checked = sw == w && sh == h };
                it.Click += (s, e) => SetPage(p => land ? p with { W = h, H = w } : p with { W = w, H = h });
                m.Items.Add(it);
            }
            m.Show(Cursor.Position);
        }

        private void ZoomMenu()
        {
            var m = new ContextMenuStrip();
            foreach (var z in new[] { 50, 75, 100, 125, 150, 200, 250 })
            {
                var it = new ToolStripMenuItem(z + "%") { Checked = Math.Abs(_zoom * 100 - z) < 1 };
                it.Click += (s, e) => SetZoom(z / 100f);
                m.Items.Add(it);
            }
            m.Items.Add(new ToolStripSeparator());
            m.Items.Add("Lebar halaman", null, (s, e) => FitPageWidth());
            m.Show(Cursor.Position);
        }

        private void FitPageWidth()
        {
            float avail = _vp.ClientSize.Width - Theme.S(48);
            float at1 = Page.W / 15f * (DeviceDpi / 96f);
            if (at1 > 0) SetZoom((float)Math.Round(avail / at1, 2));
        }

        private void ShowWordCount()
        {
            var paras = _doc.AllParas().ToList();
            int words = paras.Sum(p => CountWords(p.Text));
            int chars = paras.Sum(p => p.Text.Length);
            int noSpace = paras.Sum(p => p.Text.Count(c => !char.IsWhiteSpace(c)));
            int nonEmpty = paras.Count(p => p.Text.Trim().Length > 0);
            Msg.Show(this, $"Kata\t\t\t{words:N0}\nKarakter (tanpa spasi)\t{noSpace:N0}\nKarakter (dengan spasi)\t{chars:N0}\nParagraf\t\t\t{nonEmpty:N0}",
                "Jumlah kata", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }


        private PageSetup Page => _doc.Page ?? new PageSetup(11906, 16838, false, 1440, 1440, 1440, 1440);
        internal int TextWidthPx => Px(Page.TextWidth);

        private void SetPaper()
        {
            var pg = Page;
            _vp.SetPaper(Px(pg.W), Px(pg.H), Px(pg.Left), Px(pg.Top), Px(pg.Bottom));
        }
    }
}
