using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Windows.Forms;
using DepupOfficeDesktop.Controls;
using DepupOfficeDesktop.Core;

namespace DepupOfficeDesktop.Forms
{
    // Editor Spreadsheet: pita alat gaya Microsoft Excel. Bagian lain kelas ini ada di SheetEditorForm*.cs.
    public partial class SheetEditorForm
    {
        // ================= PITA ALAT (gaya Microsoft Excel) =================

        private OfficeRibbon _ribbon = null!;
        private OfficeButton? _boldTool, _italicTool, _underlineTool, _strikeTool, _fillTool, _borderTool, _mergeTool, _gridTool, _showAllTool;
        private OfficeButton[]? _alignTools;
        private readonly ToolTip _ribbonTips = new();
        private static readonly string[] RibbonTabNames = { "Beranda", "Sisipkan", "Rumus", "Data", "Tampilan" };
        internal Control ToolsRow => _ribbon.Body;
        internal int RibbonTab { get => _ribbon.SelectedIndex; set => _ribbon.SelectedIndex = value; }

        private Control BuildRibbon()
        {
            _ribbon = new OfficeRibbon(OfficeApp.Excel, RibbonTabNames, BuildTab) { AccessibleName = "Pita alat" };
            _ribbon.FileMenuRequested += _ => ShowFileMenu();
            _ribbon.TabChanged += _ => RefreshRibbon();
            return _ribbon;
        }

        private OfficeButton Tool(string? glyph, string label, string desc, Action onClick, OfficeButtonKind kind = OfficeButtonKind.Small, bool menu = false)
        {
            var b = new OfficeButton(glyph, label, desc, kind) { DropDown = menu };
            b.Click += (s, e) => { onClick(); if (!menu && !_docMode && !_formulaEt.Focused) _grid.Focus(); };
            _ribbonTips.SetToolTip(b, desc);
            return b;
        }

        private OfficeButton IconTool(string glyph, string desc, Action onClick, bool menu = false) => Tool(glyph, "", desc, onClick, OfficeButtonKind.Icon, menu);

        /// <summary>Isi pita per tab (dibangun sekali; Rebuild bila pengaturan berubah).</summary>
        private void BuildTab(int tab, OfficeRibbonPage page)
        {
            switch (tab)
            {
                case 0:   // Beranda
                    page.Group("Papan klip")
                        .Large(Tool("paste", "Tempel", "Tempel (Ctrl+V)", PasteAtActive, OfficeButtonKind.Large))
                        .Stack(Tool("cut", "Potong", "Potong (Ctrl+X)", () => CopySelection(cut: true)),
                               Tool("copy", "Salin", "Salin (Ctrl+C)", () => CopySelection()));
                    _boldTool = IconTool("bold", "Tebal (Ctrl+B)", ToggleBoldSelection);
                    _italicTool = IconTool("italic", "Miring (Ctrl+I)", ToggleItalicSelection);
                    _underlineTool = IconTool("underline", "Garis bawah (Ctrl+U)", ToggleUnderlineSelection);
                    _strikeTool = IconTool("strike", "Coret (Ctrl+5)", ToggleStrikeSelection);
                    _fillTool = IconTool("fill", "Warna isi sel", () => ShowFillMenu(_fillTool!), menu: true);
                    _fillTool.Swatch = Color.White;
                    _borderTool = IconTool("border", "Garis tepi sel", () => ShowBorderMenu(_borderTool!), menu: true);
                    _fontColorTool = IconTool("font_color", "Warna huruf", () => ShowFontColorMenu(_fontColorTool!), menu: true);
                    _fontColorTool.Swatch = Color.Black;
                    page.Group("Font").Rows(
                        new Control[]
                        {
                            FontNameBox(), FontSizeBox(),
                            IconTool("font_grow", "Perbesar huruf", () => StepFontSelection(+1)),
                            IconTool("font_shrink", "Perkecil huruf", () => StepFontSelection(-1)),
                        },
                        new Control[]
                        {
                            _boldTool, _italicTool, _underlineTool, _strikeTool, _borderTool, _fillTool, _fontColorTool,
                            IconTool("format_clear", "Hapus format (huruf, warna, perataan, format angka & garis tepi)", ClearFormatSelection)
                        });
                    _alignTools = new[]
                    {
                        IconTool("align_left", "Rata kiri (Ctrl+L)", () => SetAlignSelection(HAlign.LEFT)),
                        IconTool("align_center", "Rata tengah (Ctrl+E)", () => SetAlignSelection(HAlign.CENTER)),
                        IconTool("align_right", "Rata kanan (Ctrl+R)", () => SetAlignSelection(HAlign.RIGHT)),
                    };
                    _vAlignTools = new[]
                    {
                        IconTool("valign_top", "Rata atas", () => SetVAlignSelection(VAlign.TOP)),
                        IconTool("valign_middle", "Rata tengah (tegak)", () => SetVAlignSelection(VAlign.CENTER)),
                        IconTool("valign_bottom", "Rata bawah", () => SetVAlignSelection(VAlign.BOTTOM)),
                    };
                    _wrapTool = Tool("wrap_text", "Bungkus teks", "Bungkus teks: teks panjang tampil dalam beberapa baris di dalam sel, baris ikut meninggi", ToggleWrapSelection);
                    _mergeTool = Tool("merge", "Gabung & tengahkan", "Gabung & tengahkan sel terpilih, atau pisahkan sel gabungan (seret / Shift+klik untuk memilih)", () => ToggleMerge(SelRange()));
                    page.Group("Perataan").Rows(
                        new Control[] { _vAlignTools[0], _vAlignTools[1], _vAlignTools[2], _wrapTool },
                        new Control[] { _alignTools[0], _alignTools[1], _alignTools[2], _mergeTool });
                    page.Group("Angka").Rows(
                        new Control[] { NumFmtBox() },
                        new Control[]
                        {
                            IconTool("currency", "Format mata uang (Ctrl+Shift+4)", () => SetNumFmtSelection(SheetFormat.Currency(_currentCurrency))),
                            IconTool("percent", "Format persen (Ctrl+Shift+5)", () => SetNumFmtSelection(SheetFormat.Percent)),
                            IconTool("thousands", "Pemisah ribuan", ThousandsSelection),
                            IconTool("dec_inc", "Tambah desimal", () => AdjustDecimalsSelection(+1)),
                            IconTool("dec_dec", "Kurangi desimal", () => AdjustDecimalsSelection(-1)),
                        });
                    page.Group("Sel")
                        .Large(Tool("row_add", "Sisipkan", "Sisipkan baris atau kolom", () => ShowInsertMenu(), OfficeButtonKind.Large, menu: true))
                        .Large(Tool("row_del", "Hapus", "Hapus baris atau kolom terakhir", () => ShowDeleteMenu(), OfficeButtonKind.Large, menu: true))
                        .Large(Tool("col_width", "Format", "Tinggi baris, lebar kolom, pas otomatis, tampilkan baris/kolom tersembunyi", () => ShowFormatMenu(), OfficeButtonKind.Large, menu: true));
                    var edit = page.Group("Pengeditan");
                    if (AppStorage.Config.SheetAutoSum) edit.Large(Tool("sum", "Jumlah\notomatis", "Jumlah otomatis: SUM angka di atas sel aktif", AutoSumActive, OfficeButtonKind.Large));
                    edit.Large(Tool("sort_asc", "Urutkan &\nsaring", "Urutkan A ke Z / Z ke A, atau saring baris tabel", ShowSortFilterMenu, OfficeButtonKind.Large, menu: true));
                    edit.Large(Tool("trash", "Bersihkan", "Hapus isi sel terpilih (Delete)", ClearContentsSelection, OfficeButtonKind.Large));
                    edit.Large(Tool("find", "Cari &\nganti", "Cari (Ctrl+F) atau ganti (Ctrl+H) isi sel", ShowFindMenu, OfficeButtonKind.Large, menu: true));
                    break;
                case 1:   // Sisipkan
                    page.Group("Baris & kolom")
                        .Large(Tool("row_add", "Baris", "Tambah baris di akhir lembar", AddRow, OfficeButtonKind.Large))
                        .Large(Tool("col_add", "Kolom", "Tambah kolom di akhir lembar", AddColumn, OfficeButtonKind.Large))
                        .Stack(Tool("row_del", "Hapus baris", "Hapus baris terakhir", RemoveLastRow),
                               Tool("col_del", "Hapus kolom", "Hapus kolom terakhir", RemoveLastColumn));
                    page.Group("Templat").Large(Tool("sheet", "Templat", "Ganti isi dengan templat siap pakai", () =>
                    {
                        var m = new ContextMenuStrip();
                        AddTemplateItems(m.Items);
                        m.Closed += (s, e) => BeginInvoke(new Action(m.Dispose));
                        m.Show(Cursor.Position);
                    }, OfficeButtonKind.Large, menu: true));
                    break;
                case 2:   // Rumus
                    page.Group("Pustaka fungsi")
                        .Large(Tool("sum", "Jumlah\notomatis", "Jumlah otomatis: SUM angka di atas sel aktif", AutoSumActive, OfficeButtonKind.Large))
                        .Large(Tool("fx", "Sisipkan\nfungsi", "Sisipkan fungsi ke sel aktif", () => ShowFunctionMenu(FunctionGroups.SelectMany(g => g.Fns).ToArray()), OfficeButtonKind.Large, menu: true))
                        .Stack(FunctionGroups.Take(3).Select(g => (Control)Tool(null, g.Name, "Fungsi " + g.Name.ToLowerInvariant(), () => ShowFunctionMenu(g.Fns), menu: true)).ToArray())
                        .Stack(FunctionGroups.Skip(3).Select(g => (Control)Tool(null, g.Name, "Fungsi " + g.Name.ToLowerInvariant(), () => ShowFunctionMenu(g.Fns), menu: true)).ToArray());
                    break;
                case 3:   // Data
                    _filterTool = Tool("filter", "Saring", "Saring: tombol ▾ di judul kolom untuk memilih nilai yang ditampilkan (klik lagi untuk mematikan)", ToggleFilter, OfficeButtonKind.Large);
                    page.Group("Urutkan & saring")
                        .Large(Tool("sort_asc", "Urutkan\nA ke Z", "Urutkan tabel menurut kolom sel aktif, terkecil ke terbesar", () => SortSelection(false), OfficeButtonKind.Large))
                        .Large(Tool("sort_desc", "Urutkan\nZ ke A", "Urutkan tabel menurut kolom sel aktif, terbesar ke terkecil", () => SortSelection(true), OfficeButtonKind.Large))
                        .Large(_filterTool)
                        .Stack(Tool("close", "Hapus saringan", "Tampilkan lagi semua baris tabel yang disaring", ClearFilterCriteria),
                               Tool("rotate", "Terapkan ulang", "Saring lagi dengan isi terbaru (nilai berubah, baris baru di bawah tabel)", ReapplyFilter));
                    break;
                default:  // Tampilan
                    page.Group("Tampilan buku kerja")
                        .Large(Tool("sheet", "Normal", "Tampilan lembar (grid)", () => SetDocMode(false), OfficeButtonKind.Large))
                        .Large(Tool("doc", "Mode\ndokumen", "Pratinjau halaman A4 seperti hasil cetak", () => SetDocMode(true), OfficeButtonKind.Large));
                    _gridTool = Tool("grid", "Garis kisi", "Tampilkan / sembunyikan garis kisi (juga di halaman cetak)", ToggleGridlines);
                    page.Group("Tampilkan").Stack(_gridTool);
                    _showAllTool = Tool("col_add", "Tampilkan semua", "Tampilkan kolom yang disembunyikan", ShowAllColumns);
                    page.Group("Kolom").Stack(
                        Tool("col_width", "Lebar kolom…", "Atur lebar kolom terpilih (satuan karakter Excel)", AskColumnWidth),
                        Tool("autofit", "Pas otomatis", "Sesuaikan lebar kolom terpilih dengan isinya (atau klik dua kali garis batas judul kolom)", AutoFitSelection),
                        _showAllTool);
                    _showRowsTool = Tool("row_add", "Tampilkan semua", "Tampilkan baris yang disembunyikan", ShowAllRows);
                    page.Group("Baris").Stack(
                        Tool("row_height", "Tinggi baris…", "Atur tinggi baris terpilih dalam poin (0 menyembunyikan baris)", AskRowHeight),
                        Tool("autofit", "Pas otomatis", "Tinggi baris terpilih kembali mengikuti isinya (atau klik dua kali garis batas nomor baris)", AutoFitRowsSelection),
                        _showRowsTool);
                    page.Group("Jendela")
                        .Large(Tool("freeze", "Bekukan\npanel", "Bekukan baris atas, kolom pertama, atau baris & kolom sebelum sel aktif agar tetap tampil saat menggulir", ShowFreezeMenu, OfficeButtonKind.Large, menu: true));
                    page.Group("Lainnya")
                        .Large(Tool("volume", "Bacakan", "Bacakan isi tabel", () => VoiceReaderManager.ShowVoiceReaderDialog(this, SheetTitle(), GetReadableGridText()), OfficeButtonKind.Large))
                        .Large(Tool("tune", "Pengaturan", "Pengaturan Excel & CSV", ShowExcelSettingsDialog, OfficeButtonKind.Large));
                    break;
            }
        }

        private static readonly (string Name, string[] Fns)[] FunctionGroups =
        {
            ("Matematika", new[] { "SUM", "AVERAGE", "ROUND", "ABS", "PRODUCT", "SUMIF" }),
            ("Statistik", new[] { "COUNT", "COUNTA", "COUNTIF", "MAX", "MIN", "MEDIAN" }),
            ("Logika", new[] { "IF", "AND", "OR", "NOT", "IFERROR" }),
            ("Teks", new[] { "CONCAT", "LEFT", "RIGHT", "MID", "LEN", "UPPER", "LOWER", "TRIM" }),
            ("Pencarian", new[] { "VLOOKUP", "HLOOKUP", "INDEX", "MATCH" }),
            ("Tanggal", new[] { "TODAY", "NOW", "YEAR", "MONTH", "DAY" }),
        };

        private void ShowFunctionMenu(string[] fns)
        {
            var m = new ContextMenuStrip();
            foreach (var fn in fns.Distinct()) m.Items.Add(fn, null, (s, e) => InsertFunction(fn));
            m.Closed += (s, e) => BeginInvoke(new Action(m.Dispose));
            m.Show(Cursor.Position);
        }

        /// <summary>
        /// Sisipkan fungsi seperti Excel: dengan rentang terpilih, hasil =FUNGSI(rentang) ditaruh di bawah rentang;
        /// tanpa rentang, "=FUNGSI(" diketik di bilah rumus untuk dilengkapi.
        /// </summary>
        internal void InsertFunction(string fn)
        {
            if (_docMode || !_grid.EndEdit()) return;
            var rg = SelRange();
            bool noArgs = fn is "TODAY" or "NOW";
            if (!rg.IsSingle && !noArgs)
            {
                string arg = $"{XlsxWriter.ColumnName(rg.Left)}{rg.Top + 1}:{XlsxWriter.ColumnName(rg.Right)}{rg.Bottom + 1}";
                int r = rg.Bottom + 1, c = rg.Left;
                Edit(() => { EnsureCell(r, c); _matrix[r][c].ValStr = $"={fn}({arg})"; _activeRow = r; _activeCol = c; });
                return;
            }
            _formulaEt.Focus();
            _formulaEt.Text = noArgs ? $"={fn}()" : $"={fn}(";
            _formulaEt.SelectionStart = _formulaEt.TextLength;
        }

        private void ShowInsertMenu()
        {
            var m = new ContextMenuStrip();
            m.Items.Add("Sisipkan baris di akhir", null, (s, e) => AddRow());
            m.Items.Add("Sisipkan kolom di akhir", null, (s, e) => AddColumn());
            m.Closed += (s, e) => BeginInvoke(new Action(m.Dispose));
            m.Show(Cursor.Position);
        }

        private void ShowDeleteMenu()
        {
            var m = new ContextMenuStrip();
            m.Items.Add("Hapus baris terakhir", null, (s, e) => RemoveLastRow());
            m.Items.Add("Hapus kolom terakhir", null, (s, e) => RemoveLastColumn());
            m.Items.Add(new ToolStripSeparator());
            m.Items.Add("Hapus isi sel terpilih", null, (s, e) => ClearContentsSelection());
            m.Items.Add("Hapus format sel terpilih", null, (s, e) => ClearFormatSelection());
            m.Closed += (s, e) => BeginInvoke(new Action(m.Dispose));
            m.Show(Cursor.Position);
        }

        private void ShowFormatMenu()
        {
            var m = new ContextMenuStrip();
            m.Items.Add("Tinggi baris…", null, (s, e) => AskRowHeight());
            m.Items.Add("Pas otomatis tinggi baris", null, (s, e) => AutoFitRowsSelection());
            var rows = m.Items.Add("Tampilkan semua baris", null, (s, e) => ShowAllRows());
            rows.Enabled = _rowH.Values.Any(h => h <= 0f);
            m.Items.Add(new ToolStripSeparator());
            m.Items.Add("Lebar kolom…", null, (s, e) => AskColumnWidth());
            m.Items.Add("Pas otomatis lebar kolom", null, (s, e) => AutoFitSelection());
            var all = m.Items.Add("Tampilkan semua kolom", null, (s, e) => ShowAllColumns());
            all.Enabled = _colW.Values.Any(w => w <= 0f);
            m.Closed += (s, e) => BeginInvoke(new Action(m.Dispose));
            m.Show(Cursor.Position);
        }

        private void PrintSheet()
        {
            // halaman cetak = halaman Mode Dokumen (nilai, tebal, latar, garis kisi)
            if (!_grid.EndEdit()) return;
            PrintHelper.PrintSpreadsheet(this, SheetTitle(), PrintGrid(SheetTitle()), _currentGridlines);
        }

        private void ShowFileMenu()
        {
            var m = new ContextMenuStrip { Font = Theme.FontBody(10f) };
            m.Items.Add("Simpan\tCtrl+S", DepupIcons.Render("download", Theme.S(18), Theme.TEXT), (s, e) => Save());
            m.Items.Add("Simpan sebagai… (.xlsx / .csv)\tCtrl+Shift+S", null, (s, e) => SaveAs());
            m.Items.Add("Cetak…\tCtrl+P", DepupIcons.Render("print", Theme.S(18), Theme.TEXT), (s, e) => PrintSheet());
            m.Items.Add("Lembar baru\tShift+F11", null, (s, e) => AddSheet());
            var tpl = new ToolStripMenuItem("Templat", DepupIcons.Render("sheet", Theme.S(18), Theme.TEXT));
            AddTemplateItems(tpl.DropDownItems);
            m.Items.Add(tpl);
            m.Items.Add(new ToolStripSeparator());
            m.Items.Add("Pengaturan spreadsheet…", DepupIcons.Render("tune", Theme.S(18), Theme.TEXT), (s, e) => ShowExcelSettingsDialog());
            m.Items.Add(new ToolStripSeparator());
            m.Items.Add("Tutup", DepupIcons.Render("close", Theme.S(18), Theme.TEXT), (s, e) => Close());
            _ribbon.ShowFileMenu(m);
        }

        /// <summary>Tombol pita mengikuti sel aktif: tebal, perataan, warna isi, gabungan, format angka, garis kisi.</summary>
        private void RefreshRibbon()
        {
            if (_gridTool != null) _gridTool.Checked = _currentGridlines;
            if (_showAllTool != null) _showAllTool.Enabled = _colW.Values.Any(w => w <= 0f);
            if (_showRowsTool != null) _showRowsTool.Enabled = _rowH.Values.Any(h => h <= 0f);
            if (_filterTool != null) _filterTool.Checked = _filter != null;
            var cell = _activeRow < _matrix.Count && _activeCol < _matrix[_activeRow].Count ? _matrix[_activeRow][_activeCol] : null;
            if (_boldTool != null) _boldTool.Checked = cell?.IsBold == true;
            if (_italicTool != null) _italicTool.Checked = cell?.IsItalic == true;
            if (_underlineTool != null) _underlineTool.Checked = cell?.IsUnderline == true;
            if (_strikeTool != null) _strikeTool.Checked = cell?.IsStrike == true;
            if (_alignTools != null)
                for (int i = 0; i < 3; i++) _alignTools[i].Checked = cell?.Align == HAlign.LEFT + i;
            if (_fillTool != null) _fillTool.Swatch = cell?.BgColor ?? Color.White;
            if (_fontColorTool != null) _fontColorTool.Swatch = cell == null || cell.FontColor.IsEmpty ? Color.Black : cell.FontColor;
            if (_wrapTool != null) _wrapTool.Checked = cell?.Wrap == true;
            if (_vAlignTools != null)
                for (int i = 0; i < 3; i++) _vAlignTools[i].Checked = cell?.VertAlign == VAlign.TOP + i;
            if (_fontBox != null && !_fontBox.Focused)
            {
                string n = cell?.FontName ?? _bookFontName;
                if (_fontBox.Text != n) _fontBox.Text = n;
            }
            if (_sizeBox != null && !_sizeBox.Focused)
            {
                string z = (cell is { FontSize: > 0 } ? cell.FontSize : _bookFontSize).ToString("0.#", CultureInfo.InvariantCulture);
                if (_sizeBox.Text != z) _sizeBox.Text = z;
            }
            if (_mergeTool != null) _mergeTool.Checked = MergeAt(_activeRow, _activeCol) != null;
            if (_numFmtBox != null)
            {
                int kind = (int)SheetFormat.KindOf(cell?.NumFmt);
                if (_numFmtBox.SelectedIndex != kind) _numFmtBox.SelectedIndex = kind;
            }
        }
    }
}
