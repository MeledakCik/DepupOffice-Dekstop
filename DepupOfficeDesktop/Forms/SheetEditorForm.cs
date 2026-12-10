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
    public sealed class SheetCell
    {
        private string _val = "";
        /// <summary>Naik setiap isi sel mana pun berubah: hasil rumus yang tersimpan dibuang (lihat SheetEditorForm.Engine).</summary>
        internal static int Generation;
        public string ValStr
        {
            get => _val;
            set
            {
                string v = value ?? "";
                if (_val == v) return;
                _val = v;
                KeptFormula = null;   // isi diganti: rumus asal berkas tidak berlaku lagi
                Generation++;
            }
        }
        /// <summary>
        /// Rumus dari berkas .xlsx yang tidak dihitung mesin DepUp (rujukan lembar lain, fungsi yang belum ada), tanpa "=".
        /// Sel menampilkan nilai tersimpannya (<see cref="ValStr"/>) dan rumus ini ditulis lagi apa adanya saat disimpan.
        /// </summary>
        public string? KeptFormula { get; set; }
        public bool IsBold { get; set; }
        public bool IsItalic { get; set; }
        public bool IsUnderline { get; set; }
        public bool IsStrike { get; set; }
        /// <summary><see cref="HAlign"/>: otomatis / kiri / tengah / kanan.</summary>
        public int Align { get; set; }
        public Color BgColor { get; set; } = Color.White;
        /// <summary>Kode format angka Excel ("#,##0", "0%", "dd/mm/yyyy", "\"Rp\"#,##0", …); null = Umum.</summary>
        public string? NumFmt { get; set; }
        /// <summary>Garis tepi per sisi (<see cref="SheetBorder"/>); 0 = tanpa garis.</summary>
        public int Border { get; set; }
        /// <summary>Warna huruf; <see cref="Color.Empty"/> = otomatis (hitam).</summary>
        public Color FontColor { get; set; } = Color.Empty;
        /// <summary>Ukuran huruf (pt); 0 = ukuran bawaan buku kerja.</summary>
        public float FontSize { get; set; }
        /// <summary>Jenis huruf; null = huruf bawaan buku kerja.</summary>
        public string? FontName { get; set; }
        /// <summary>Teks terbungkus di dalam sel (baris ikut meninggi).</summary>
        public bool Wrap { get; set; }
        /// <summary><see cref="Core.VAlign"/>: otomatis / atas / tengah / bawah.</summary>
        public int VertAlign { get; set; }

        public SheetCell(string valStr = "", bool isBold = false, Color? bgColor = null)
        {
            ValStr = valStr;
            IsBold = isBold;
            BgColor = bgColor ?? Color.White;
        }

        public SheetCell Clone() => new(_val, IsBold, BgColor)
        {
            IsItalic = IsItalic, IsUnderline = IsUnderline, IsStrike = IsStrike, Align = Align, KeptFormula = KeptFormula, NumFmt = NumFmt, Border = Border,
            FontColor = FontColor, FontSize = FontSize, FontName = FontName, Wrap = Wrap, VertAlign = VertAlign
        };

        public FontStyle FontStyle =>
            (IsBold ? FontStyle.Bold : 0) | (IsItalic ? FontStyle.Italic : 0) | (IsUnderline ? FontStyle.Underline : 0) | (IsStrike ? FontStyle.Strikeout : 0);

        /// <summary>Gaya untuk .xlsx; latar putih = tanpa isi.</summary>
        public SheetStyle Style => new(IsBold, IsItalic, IsUnderline, IsStrike, Align,
            BgColor.A == 0 || BgColor.ToArgb() == Color.White.ToArgb() ? 0 : BgColor.ToArgb(), NumFmt, Border,
            FontColor.IsEmpty || FontColor.A == 0 ? 0 : unchecked((int)0xFF000000) | FontColor.ToArgb(), FontSize, FontName, Wrap, VertAlign);

        public void ApplyStyle(SheetStyle st)
        {
            IsBold = st.Bold; IsItalic = st.Italic; IsUnderline = st.Underline; IsStrike = st.Strike; Align = st.Align;
            BgColor = st.Fill == 0 ? Color.White : Color.FromArgb(st.Fill);
            NumFmt = st.NumFmt; Border = st.Border;
            FontColor = st.FontColor == 0 ? Color.Empty : Color.FromArgb(st.FontColor);
            FontSize = st.FontSize; FontName = st.FontName; Wrap = st.Wrap; VertAlign = st.VertAlign;
        }

        /// <summary>Hapus format: semua gaya (juga format angka &amp; garis tepi) kembali bawaan, isi tetap.</summary>
        public void ClearStyle() => ApplyStyle(SheetStyle.Default);
    }

    /// <summary>
    /// Porting dari SheetEditorActivity.kt:
    /// Editor Spreadsheet Excel (.xlsx & .csv) dengan dukungan Formula Bar (fx), evaluasi rumus rekursif
    /// (mesin rumus Android: SUM, IF, VLOOKUP, SUMIF, COUNTIF, teks, tanggal, dll.), semua lembar buku kerja (tab di bilah
    /// bawah), Urungkan/Ulangi per lembar, templat siap pakai, Voice Reader, Cetak, serta Simpan (Ctrl+S) dan Simpan
    /// Sebagai (.xlsx semua lembar / .csv lembar aktif).
    /// </summary>
    public partial class SheetEditorForm : Form, IEditorWindow
    {
        public const string TEMPLATE_INVOICE = "invoice";
        public const string TEMPLATE_PRESENSI = "presensi";
        public const string TEMPLATE_BLANK = "blank";

        private readonly string? _sourceFilePath;
        private readonly string? _templateKey;
        private string? _sourceName;
        /// <summary>Berkas tujuan Simpan (Ctrl+S); null = buku kerja baru atau format yang tidak ditimpa (Simpan → pilih nama).</summary>
        private string? _savePath;
        /// <summary>Nama buku kerja baru (dari templat) sampai disimpan.</summary>
        private string _newName = "Spreadsheet baru";
        /// <summary>Isi berkas asal yang tidak dipertahankan editor; tidak kosong = tanya dulu sebelum menimpa berkas itu.</summary>
        private readonly List<string> _lossy = new();
        private bool _overwriteApproved, _csvApproved;
        /// <summary>Pemisah kolom CSV asal (dipakai lagi saat menyimpan ke CSV); '\0' = ikut pengaturan.</summary>
        private char _csvSeparator;

        private Label _titleLbl = null!;
        private TextBox _formulaEt = null!;
        private Label _activeCellPill = null!;
        private DataGridView _grid = null!;

        private int _numCols = 4;
        private const int MaxColumns = 16_384;
        private readonly List<List<SheetCell>> _matrix = new();
        /// <summary>Sel gabungan (Android SheetData.merges): teks sel kiri-atas mengisi seluruh area.</summary>
        private readonly List<CellRange> _merges = new();
        /// <summary>Lebar kolom khusus dalam dp, satuan Android (0 = disembunyikan); kolom lain selebar bawaan 96 dp.</summary>
        private readonly Dictionary<int, float> _colW = new();
        /// <summary>Tinggi baris khusus dalam pt Excel (0 = disembunyikan); baris lain setinggi isinya.</summary>
        private readonly Dictionary<int, float> _rowH = new();
        /// <summary>Huruf bawaan buku kerja (sel tanpa jenis/ukuran sendiri); ditulis lagi apa adanya saat disimpan.</summary>
        private string _bookFontName = "Calibri";
        private float _bookFontSize = 11f;

        private int _activeRow = 0;
        private int _activeCol = 0;
        private bool _updatingUi = false;
        private bool _dirty;

        // ---------------- Urungkan / Ulangi (Android 4.4: SheetModel undo) ----------------
        private sealed record Snapshot(List<List<SheetCell>> Cells, int Cols, int Row, int Col, List<CellRange> Merges, Dictionary<int, float> ColW,
            Dictionary<int, float> RowH, SheetFilter? Filter);
        private const int MaxUndo = 100;
        private readonly List<Snapshot> _undo = new(), _redo = new();
        private (int, int)? _typingCell;
        private Control? _undoBtn, _redoBtn;

        private Snapshot TakeSnapshot() => new(
            _matrix.Select(r => r.Select(c => c.Clone()).ToList()).ToList(), _numCols, _activeRow, _activeCol,
            new List<CellRange>(_merges), new Dictionary<int, float>(_colW), new Dictionary<int, float>(_rowH), _filter?.Clone());

        private void Restore(Snapshot s)
        {
            _matrix.Clear();
            _matrix.AddRange(s.Cells.Select(r => r.Select(c => c.Clone()).ToList()));
            _numCols = s.Cols;
            _merges.Clear(); _merges.AddRange(s.Merges);
            _colW.Clear(); foreach (var kv in s.ColW) _colW[kv.Key] = kv.Value;
            _rowH.Clear(); foreach (var kv in s.RowH) _rowH[kv.Key] = kv.Value;
            _filter = s.Filter?.Clone();
            _activeRow = Math.Clamp(s.Row, 0, Math.Max(0, _matrix.Count - 1));
            _activeCol = Math.Clamp(s.Col, 0, Math.Max(0, _numCols - 1));
            _typingCell = null;
            MarkDirty();
            RenderGrid();
        }

        /// <summary>Simpan keadaan sebelum perubahan; perubahan baru menghapus riwayat Ulangi.</summary>
        private void PushUndo()
        {
            _undo.Add(TakeSnapshot());
            if (_undo.Count > MaxUndo) _undo.RemoveAt(0);
            _redo.Clear();
            PaintUndo();
        }

        internal bool CanUndo => _undo.Count > 0;
        internal bool CanRedo => _redo.Count > 0;

        internal void Undo()
        {
            if (_undo.Count == 0) return;
            _grid.EndEdit();
            _redo.Add(TakeSnapshot());
            var s = _undo[^1]; _undo.RemoveAt(_undo.Count - 1);
            Restore(s);
            PaintUndo();
        }

        internal void Redo()
        {
            if (_redo.Count == 0) return;
            _grid.EndEdit();
            _undo.Add(TakeSnapshot());
            var s = _redo[^1]; _redo.RemoveAt(_redo.Count - 1);
            Restore(s);
            PaintUndo();
        }

        private void PaintUndo()
        {
            if (_undoBtn != null) _undoBtn.Enabled = CanUndo && !_docMode;
            if (_redoBtn != null) _redoBtn.Enabled = CanRedo && !_docMode;
        }

        protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
        {
            // simpan & pindah lembar berlaku juga saat menyunting sel (isian dikunci dulu) dan di Mode Dokumen
            if (keyData == (Keys.Control | Keys.S)) { Save(); return true; }
            if (keyData == (Keys.Control | Keys.Shift | Keys.S)) { SaveAs(); return true; }
            if (keyData == (Keys.Control | Keys.P)) { PrintSheet(); return true; }
            if (keyData == (Keys.Control | Keys.F)) { ShowFindReplace(false); return true; }
            if (keyData == (Keys.Control | Keys.H)) { ShowFindReplace(true); return true; }
            if (keyData == (Keys.Control | Keys.PageDown)) { StepSheet(+1); return true; }
            if (keyData == (Keys.Control | Keys.PageUp)) { StepSheet(-1); return true; }
            if (keyData == (Keys.Shift | Keys.F11)) { AddSheet(); return true; }
            // di dalam kotak teks (bilah rumus / sel yang sedang disunting) Ctrl+Z tetap urungkan ketikan bawaan
            if (_docMode && keyData == Keys.Escape) { SetDocMode(false); return true; }
            if (_docMode && keyData is (Keys.Control | Keys.Z) or (Keys.Control | Keys.Y) or (Keys.Control | Keys.Shift | Keys.Z)) return true;
            bool inText = ActiveControl is TextBoxBase || _grid.IsCurrentCellInEditMode;
            if (!inText && keyData == (Keys.Control | Keys.Z)) { Undo(); return true; }
            if (!inText && (keyData == (Keys.Control | Keys.Y) || keyData == (Keys.Control | Keys.Shift | Keys.Z))) { Redo(); return true; }
            if (!_docMode && !inText && keyData == (Keys.Control | Keys.B)) { ToggleBoldSelection(); return true; }
            if (!_docMode && !inText && keyData == (Keys.Control | Keys.I)) { ToggleItalicSelection(); return true; }
            if (!_docMode && !inText && keyData == (Keys.Control | Keys.U)) { ToggleUnderlineSelection(); return true; }
            if (!_docMode && !inText && keyData == (Keys.Control | Keys.D5)) { ToggleStrikeSelection(); return true; }
            if (!_docMode && !inText && keyData == (Keys.Control | Keys.L)) { SetAlignSelection(HAlign.LEFT); return true; }
            if (!_docMode && !inText && keyData == (Keys.Control | Keys.E)) { SetAlignSelection(HAlign.CENTER); return true; }
            if (!_docMode && !inText && keyData == (Keys.Control | Keys.R)) { SetAlignSelection(HAlign.RIGHT); return true; }
            // format angka seperti Excel: Ctrl+Shift+$ mata uang, % persen, # tanggal, ! angka, ~ umum
            if (!_docMode && !inText && keyData == (Keys.Control | Keys.Shift | Keys.D4)) { SetNumFmtSelection(SheetFormat.Currency(_currentCurrency)); return true; }
            if (!_docMode && !inText && keyData == (Keys.Control | Keys.Shift | Keys.D5)) { SetNumFmtSelection(SheetFormat.Percent); return true; }
            if (!_docMode && !inText && keyData == (Keys.Control | Keys.Shift | Keys.D3)) { SetNumFmtSelection(SheetFormat.ShortDate); return true; }
            if (!_docMode && !inText && keyData == (Keys.Control | Keys.Shift | Keys.D1)) { SetNumFmtSelection(SheetFormat.Number); return true; }
            if (!_docMode && !inText && keyData == (Keys.Control | Keys.Shift | Keys.Oemtilde)) { SetNumFmtSelection(null); return true; }
            if (!_docMode && !inText && keyData == Keys.Delete && ActiveControl == _grid) { ClearContentsSelection(); return true; }
            if (!_docMode && !inText && ActiveControl == _grid)
            {
                if (keyData == (Keys.Control | Keys.C) || keyData == (Keys.Control | Keys.Insert)) { CopySelection(); return true; }
                if (keyData == (Keys.Control | Keys.X) || keyData == (Keys.Shift | Keys.Delete)) { CopySelection(cut: true); return true; }
                if (keyData == (Keys.Control | Keys.V) || keyData == (Keys.Shift | Keys.Insert)) { PasteAtActive(); return true; }
            }
            return base.ProcessCmdKey(ref msg, keyData);
        }

        private bool _currentGridlines;
        private string _currentCurrency;
        private readonly CultureInfo _idCulture = new("id-ID");

        public SheetEditorForm(string? filePath = null, string? templateKey = null, Recovery.Entry? recovered = null)
        {
            _sourceFilePath = filePath;
            _templateKey = templateKey;

            _currentGridlines = AppStorage.Config.SheetShowGridlines;
            _currentCurrency = AppStorage.Config.SheetCurrencySymbol;

            LoadInitialMatrix();
            // buku kerja hasil pemulihan: isi dari salinan sementara, tujuan Simpan dan peringatan menimpa dari berkas asli
            if (recovered != null)
            {
                _recovered = recovered;
                _sourceFilePath = recovered.OriginalPath;
                string? original = AutoRecover.UsableOriginal(recovered);
                _savePath = original != null && CanSaveInPlace(original) ? original : null;
                if (recovered.OriginalPath == null) _newName = AppStorage.BaseName(recovered.DisplayName);
                _lossy.Clear();
                _lossy.AddRange(recovered.Lossy);
                if (recovered.CsvSeparator is { Length: 1 } sep) _csvSeparator = sep[0];
                _dirty = true;
            }

            Text = "Editor Spreadsheet — " + Theme.AppName;
            Theme.SetDpi(DeviceDpi);   // seperti editor Word/Presentasi: ukuran jendela ikut skala layar (dulu 1020×720 px mentah)
            Size = new Size(Theme.S(1180), Theme.S(820));
            MinimumSize = new Size(Theme.S(780), Theme.S(520));
            StartPosition = FormStartPosition.CenterParent;
            BackColor = Theme.BG;

            BuildUi();
            SyncFormulaBar();
            RenderGrid();
            _recover = new AutoRecover(this, "xlsx", () => _dirty,
                p => XlsxWriter.WriteBook(p, Enumerable.Range(0, _pages.Count).Select(ExportPage).ToList(), _activePage, _bookFontName, _bookFontSize),
                e =>
                {
                    e.OriginalPath = _savePath ?? _sourceFilePath;
                    e.DisplayName = DocName;
                    e.Lossy = _lossy.ToList();
                    e.CsvSeparator = _csvSeparator == '\0' ? null : _csvSeparator.ToString();
                }, recovered);
        }

        private AutoRecover? _recover;
        private Recovery.Entry? _recovered;
        private NoticeBar? _recoveredNotice;

        // ================================================================ jendela editor (EditorWindows)
        private Action<string>? _documentSaved;
        string? IEditorWindow.DocumentPath => _savePath ?? _sourceFilePath;
        event Action<string>? IEditorWindow.DocumentSaved { add => _documentSaved += value; remove => _documentSaved -= value; }
        void IEditorWindow.FlushRecovery() => _recover?.Flush();

        private void LoadInitialMatrix()
        {
            if (!string.IsNullOrWhiteSpace(_sourceFilePath) && File.Exists(_sourceFilePath))
            {
                _sourceName = AppStorage.BaseName(Path.GetFileName(_sourceFilePath));
                string ext = Path.GetExtension(_sourceFilePath).ToLowerInvariant();
                List<OfficeReader.Sheet> sheets;
                if (ext is ".csv" or ".txt")
                {
                    var csv = OfficeReader.ReadCsv(_sourceFilePath);
                    _csvSeparator = csv.CsvSeparator;
                    sheets = new() { csv with { Name = Path.GetFileNameWithoutExtension(_sourceFilePath) } };
                }
                else
                {
                    // semua lembar dalam urutan tab Excel; isi yang tidak dipertahankan dicatat untuk peringatan simpan
                    var book = OfficeReader.ReadXlsxBook(_sourceFilePath) ?? throw new InvalidDataException("Spreadsheet tidak dapat dibaca.");
                    if (book.Sheets.Count == 0)
                        throw new InvalidDataException(book.Skipped.Count > 0 ? "Rentang spreadsheet terlalu besar untuk dibuka di editor." : "Spreadsheet tidak dapat dibaca.");
                    sheets = book.Sheets;
                    _bookFontName = book.FontName;
                    _bookFontSize = book.FontSize;
                    if (book.Skipped.Count > 0) _lossy.Add("lembar yang tidak bisa dibuka di editor: " + string.Join(", ", book.Skipped));
                    _lossy.AddRange(book.Unsupported);
                }
                foreach (var sheet in sheets)
                {
                    LoadSheet(sheet, csv: _csvSeparator != '\0');
                    _pages.Add(new SheetPage { Name = sheet.Name, Hidden = sheet.Hidden });
                    _activePage = _pages.Count - 1;
                    StashActive();
                }
                LoadPage(Math.Max(0, _pages.FindIndex(p => !p.Hidden)));
                // .xlsm/.xltx/.xls tidak pernah ditimpa dengan .xlsx biasa: Simpan → Simpan Sebagai
                _savePath = CanSaveInPlace(_sourceFilePath) ? _sourceFilePath : null;
                return;
            }

            _pages.Add(new SheetPage { Name = "Lembar1" });
            _activePage = 0;
            switch (_templateKey)
            {
                case TEMPLATE_INVOICE:
                    LoadInvoiceTemplate();
                    _newName = "Invoice";
                    return;
                case TEMPLATE_PRESENSI:
                    LoadPresensiTemplate();
                    _newName = "Rekap kehadiran";
                    return;
                case TEMPLATE_BLANK:
                    ResetLayout();
                    _matrix.Clear();
                    _numCols = 4;
                    for (int r = 0; r < 8; r++)
                        _matrix.Add(Enumerable.Range(0, _numCols).Select(_ => new SheetCell("")).ToList());
                    _newName = "Spreadsheet baru";
                    return;
            }

            SeedDefaultMatrix();
            _newName = "Laporan keuangan";
        }

        /// <summary>
        /// Isi satu lembar berkas ke editor: nilai, gaya, gabungan, lebar kolom, dan rumus asal yang dipertahankan.
        /// Baris pertama .xlsx tanpa gaya tidak lagi ditebalkan (itu mengubah berkas saat disimpan); CSV tetap.
        /// </summary>
        private void LoadSheet(OfficeReader.Sheet sheet, bool csv)
        {
            FillMatrix(sheet.Rows, csv ? sheet.BoldRows : new HashSet<int>());
            foreach (var ((sr, sc), st) in sheet.Styles)
                if (sr < _matrix.Count && sc < _matrix[sr].Count) _matrix[sr][sc].ApplyStyle(st);
            _merges.AddRange(sheet.Merges);
            foreach (var kv in sheet.ColW)
                if (Math.Abs(kv.Value - SheetUnits.DEFAULT_COL_W) >= 0.5f) _colW[kv.Key] = kv.Value;   // ≈ bawaan (8,43 karakter dibulatkan) = bawaan
            foreach (var m in sheet.Merges) if (m.Right + 1 > _numCols) _numCols = Math.Min(MaxColumns, m.Right + 1);
            foreach (var row in _matrix) while (row.Count < _numCols) row.Add(new SheetCell(""));
            foreach (var ((kr, kc), f) in sheet.KeptFormulas)
                if (kr < _matrix.Count && kc < _matrix[kr].Count) _matrix[kr][kc].KeptFormula = f;
            foreach (var kv in sheet.RowH)
                if (kv.Key < _matrix.Count) _rowH[kv.Key] = kv.Value;
            // saringan & panel beku dari berkas: baris yang tersaring di Excel tetap tersaring
            if (sheet.FilterRange is { } fr && fr.Top < _matrix.Count)
                _filter = new SheetFilter
                {
                    Range = fr with { Bottom = Math.Min(fr.Bottom, _matrix.Count - 1) },
                    Shown = sheet.FilterShown.ToDictionary(kv => kv.Key, kv => new HashSet<string>(kv.Value, StringComparer.OrdinalIgnoreCase)),
                    Hidden = new HashSet<int>(sheet.FilterHidden.Where(r => r < _matrix.Count))
                };
            _freezeRows = sheet.FreezeRows;
            _freezeCols = sheet.FreezeCols;
            _activeRow = _activeCol = 0;
        }

        /// <summary>Lembar baru/templat: tanpa sel gabungan, lebar kolom bawaan.</summary>
        private void ResetLayout() { _merges.Clear(); _colW.Clear(); _rowH.Clear(); _filter = null; _freezeRows = _freezeCols = 0; }

        private void FillMatrix(List<List<string>> rows, HashSet<int> boldRows)
        {
            ResetLayout();
            _matrix.Clear();
            int maxCols = rows.Count > 0 ? rows.Max(r => r.Count) : 4;
            if (maxCols > MaxColumns || rows.Count > 1_048_576 || Math.Max(1, rows.Count) * (long)maxCols > 2_000_000)
                throw new InvalidDataException("Rentang spreadsheet terlalu besar untuk dibuka di editor.");
            _numCols = Math.Max(2, maxCols);
            for (int r = 0; r < rows.Count; r++)
            {
                var row = rows[r];
                bool isBold = boldRows.Contains(r);
                var list = new List<SheetCell>(_numCols);
                for (int c = 0; c < _numCols; c++)
                {
                    string val = c < row.Count ? row[c] : "";
                    list.Add(new SheetCell(val, isBold, isBold ? Theme.SHEET_HEAD : Color.White));
                }
                _matrix.Add(list);
            }
            if (_matrix.Count == 0)
                _matrix.Add(Enumerable.Range(0, _numCols).Select(_ => new SheetCell("")).ToList());
        }

        private void SeedDefaultMatrix()
        {
            ResetLayout();
            _colW[0] = 160f; _colW[2] = 110f; _colW[3] = 120f;   // lebar templat Android
            _matrix.Clear();
            _numCols = 4;
            string[][] defaultRows =
            {
                new[] { "Produk", "Jumlah", "Harga Satuan", "Total" },
                new[] { "Depup Cloud Pro", "12", "120000", "=B2*C2" },
                new[] { "Lisensi PDF OCR", "8", "250000", "=B3*C3" },
                new[] { "Add-on e-Meterai", "15", "12500", "=B4*C4" },
                new[] { "Server Vault Storage", "4", "450000", "=B5*C5" },
                new[] { "TOTAL PENDAPATAN", "=SUM(B2:B5)", "-", "=SUM(D2:D5)" }
            };

            for (int r = 0; r < defaultRows.Length; r++)
            {
                var rList = new List<SheetCell>();
                Color bg = r == 0 ? Theme.SHEET_HEAD : (r == 5 ? Theme.SHEET_TOTAL : Color.White);
                bool bold = r == 0 || r == 5;
                foreach (string v in defaultRows[r])
                    rList.Add(new SheetCell(v, bold, bg));
                _matrix.Add(rList);
            }
            // harga & total dalam mata uang pilihan, tabel bergaris seperti laporan Excel
            string money = SheetFormat.Currency(_currentCurrency);
            for (int r = 1; r < _matrix.Count; r++) { _matrix[r][2].NumFmt = money; _matrix[r][3].NumFmt = money; }
            BorderAll(0, 0, _matrix.Count - 1, _numCols - 1);
        }

        private void LoadInvoiceTemplate()
        {
            ResetLayout();
            _colW[1] = 140f; _colW[2] = 100f; _colW[3] = 130f;
            _matrix.Clear();
            _numCols = 4;
            _matrix.Add(new List<SheetCell> { new("No Invoice", true, Theme.SHEET_HEAD), new("Klien", true, Theme.SHEET_HEAD), new("Jatuh Tempo", true, Theme.SHEET_HEAD), new("Total Tagihan", true, Theme.SHEET_HEAD) });
            // jatuh tempo = tanggal sungguhan (bisa dihitung & diurutkan), tagihan dalam mata uang pilihan
            var today = DateTime.Today;
            SheetCell Due(int days) => new(SheetFormat.ValueText(FormulaEngine.Serial(today.Year, today.Month, today.Day) + days)) { NumFmt = "d mmm yyyy" };
            _matrix.Add(new List<SheetCell> { new("INV-001"), new("PT Depup Tech"), Due(14), new("15000000") });
            _matrix.Add(new List<SheetCell> { new("INV-002"), new("CV Jaya Abadi"), Due(30), new("8500000") });
            _matrix.Add(new List<SheetCell> { new("TOTAL", true, Theme.SHEET_TOTAL), new("", false, Theme.SHEET_TOTAL), new("", false, Theme.SHEET_TOTAL), new("=SUM(D2:D3)", true, Theme.SHEET_TOTAL) });
            string money = SheetFormat.Currency(_currentCurrency);
            for (int r = 1; r < _matrix.Count; r++) _matrix[r][3].NumFmt = money;
            BorderAll(0, 0, _matrix.Count - 1, _numCols - 1);
        }

        private void LoadPresensiTemplate()
        {
            ResetLayout();
            _colW[0] = 140f; _colW[4] = 90f;
            _matrix.Clear();
            _numCols = 5;
            _matrix.Add(new List<SheetCell> { new("Nama Karyawan", true, Theme.SHEET_HEAD), new("Hadir", true, Theme.SHEET_HEAD), new("Izin", true, Theme.SHEET_HEAD), new("Status", true, Theme.SHEET_HEAD), new("Kehadiran", true, Theme.SHEET_HEAD) });
            // kehadiran = hadir ÷ (hadir + izin), tampil sebagai persen
            static SheetCell Rate(int row) => new($"=B{row}/(B{row}+C{row})") { NumFmt = SheetFormat.Percent };
            _matrix.Add(new List<SheetCell> { new("Budi Pratama"), new("22"), new("0"), new("Lengkap"), Rate(2) });
            _matrix.Add(new List<SheetCell> { new("Siti Aminah"), new("21"), new("1"), new("Izin Sakit"), Rate(3) });
            _matrix.Add(new List<SheetCell> { new("Andi Wijaya"), new("22"), new("0"), new("Lengkap"), Rate(4) });
            BorderAll(0, 0, _matrix.Count - 1, _numCols - 1);
        }

        private void BuildUi()
        {
            // Bilah judul seperti editor Word/Presentasi: Kembali · X · Simpan/Urungkan/Ulangi · nama berkas (● = belum disimpan) · Cetak · Simpan
            _titleLbl = new Label { AutoSize = true, Font = Theme.FontHead(12f), ForeColor = Theme.TEXT, UseMnemonic = false, AccessibleName = "Nama buku kerja" };
            var topBar = new OfficeHeader(OfficeApp.Excel, _titleLbl, () => { if (_docMode) SetDocMode(false); else Close(); });
            topBar.AddQuick("save", "Simpan (Ctrl+S)", () => Save());
            _undoBtn = topBar.AddQuick("undo", "Urungkan (Ctrl+Z)", Undo);
            _redoBtn = topBar.AddQuick("redo", "Ulangi (Ctrl+Y)", Redo);
            topBar.AddQuick("more", "Opsi lain", () => ShowMoreMenu(_redoBtn!));
            topBar.AddAction("Cetak", "Cetak spreadsheet (Ctrl+P)", false, PrintSheet);
            var btnSave = topBar.AddAction("Simpan", "Simpan buku kerja (Ctrl+S)", true, () => Save());
            btnSave.AccessibleName = "Simpan buku kerja";
            UpdateTitle();
            PaintUndo();

            // Bilah rumus: kapsul bergaris tepi (cincin hijau saat fokus) berisi nama sel, fx, isian
            var formulaBar = new Panel
            {
                Dock = DockStyle.Top,
                Height = Theme.S(46),
                BackColor = Theme.BG,
                Padding = new Padding(Theme.S(8), 0, Theme.S(8), Theme.S(6))
            };
            var cap = new FieldCapsule { Dock = DockStyle.Fill, FocusColor = Theme.TEAL, Padding = new Padding(Theme.S(5), 0, Theme.S(14), 0) };

            _activeCellPill = new Label
            {
                Text = "A1",
                Font = Theme.FontLabel(10f, FontStyle.Bold),
                ForeColor = Theme.TEAL,
                BackColor = Theme.TEAL_BG,
                TextAlign = ContentAlignment.MiddleCenter,
                Size = new Size(Theme.S(56), Theme.S(30)),
                AccessibleName = "Sel aktif"
            };
            var lblFx = new Label
            {
                Text = "fx",
                Font = Theme.FontLabel(10.5f, FontStyle.Bold | FontStyle.Italic),
                ForeColor = Theme.MUTED,
                BackColor = Theme.SURFACE,
                AutoSize = true
            };
            _formulaEt = new TextBox
            {
                Font = Theme.FontMono(10.5f),
                ForeColor = Theme.TEXT,
                BackColor = Theme.SURFACE,
                BorderStyle = BorderStyle.None,
                AccessibleName = "Isi sel atau rumus",
                PlaceholderText = "Masukkan teks, angka, atau rumus (=SUM(D2:D5), =IF(B2>100;\"Lulus\";\"Tidak\"), =VLOOKUP(…))"
            };
            cap.Controls.Add(_activeCellPill);
            cap.Controls.Add(lblFx);
            cap.Controls.Add(_formulaEt);
            cap.Resize += (s, e) =>
            {
                int h = cap.ClientSize.Height;
                _activeCellPill.Location = new Point(Theme.S(5), (h - _activeCellPill.Height) / 2);
                _activeCellPill.Region?.Dispose();
                using (var gp = Theme.RoundedRect(new Rectangle(0, 0, _activeCellPill.Width, _activeCellPill.Height), _activeCellPill.Height / 2))
                    _activeCellPill.Region = new Region(gp);
                lblFx.Location = new Point(_activeCellPill.Right + Theme.S(10), (h - lblFx.Height) / 2);
                int x = lblFx.Right + Theme.S(8);
                _formulaEt.SetBounds(x, (h - _formulaEt.PreferredHeight) / 2, Math.Max(10, cap.ClientSize.Width - x - cap.Padding.Right), _formulaEt.PreferredHeight);
            };
            _formulaEt.TextChanged += (s, e) =>
            {
                if (_updatingUi) return;
                // satu langkah urungkan per sel yang diketik di bilah rumus
                if (_typingCell != (_activeRow, _activeCol)) { PushUndo(); _typingCell = (_activeRow, _activeCol); }
                EnsureCell(_activeRow, _activeCol);
                _matrix[_activeRow][_activeCol].ValStr = CellInput(_matrix[_activeRow][_activeCol], _formulaEt.Text);
                MarkDirty();
                RefreshRowHeight(_activeRow);
                _grid.Invalidate();
            };
            formulaBar.Controls.Add(cap);

            // Pita alat (Android ribbon): tab Beranda/Sisipkan/Tampilan + kapsul alat berikon
            var gridToolBar = BuildRibbon();

            // DataGridView
            // tepi ke tepi seperti Android: grid langsung di bawah bilah alat, garis halus LINE
            var gridContainer = new Panel
            {
                Dock = DockStyle.Fill,
                Padding = new Padding(0, 1, 0, 0),
                BackColor = Theme.LINE
            };

            _grid = new DataGridView
            {
                Dock = DockStyle.Fill,
                BackgroundColor = Theme.SURFACE,
                BorderStyle = BorderStyle.None,
                GridColor = Theme.PAPER_LINE,   // sel = kertas putih di kedua tema: garis kisi tetap terang
                EnableHeadersVisualStyles = false,
                ColumnHeadersBorderStyle = DataGridViewHeaderBorderStyle.None,
                RowHeadersBorderStyle = DataGridViewHeaderBorderStyle.None,
                ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing,
                AllowUserToAddRows = false,
                AllowUserToDeleteRows = false,
                AllowUserToOrderColumns = false,
                VirtualMode = true,
                RowHeadersWidth = 54,
                ColumnHeadersHeight = 36,
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.None,
                SelectionMode = DataGridViewSelectionMode.CellSelect,
                MultiSelect = true,      // rentang untuk Gabung Sel / Lebar Kolom
                AllowUserToResizeColumns = true,
                AllowUserToResizeRows = true,   // seret batas bawah nomor baris = tinggi baris khusus
                Font = Theme.FontBody(10f)
            };
            _grid.RowTemplate.Height = Theme.S(32);
            // judul kolom/baris: SURFACE2 + teks MUTED; yang sedang dipilih jadi pil hijau lembut (Android SheetGridView)
            foreach (var hs in new[] { _grid.ColumnHeadersDefaultCellStyle, _grid.RowHeadersDefaultCellStyle })
            {
                hs.BackColor = Theme.SURFACE2;
                hs.ForeColor = Theme.MUTED;
                hs.SelectionBackColor = Theme.SURFACE2;
                hs.SelectionForeColor = Theme.MUTED;
                hs.Font = Theme.FontLabel(9f);
                hs.Alignment = DataGridViewContentAlignment.MiddleCenter;
            }
            _grid.DefaultCellStyle.SelectionBackColor = Theme.TEAL_BG;
            _grid.DefaultCellStyle.SelectionForeColor = Theme.PAPER_INK;
            _grid.DefaultCellStyle.Padding = new Padding(Theme.S(4), 0, Theme.S(4), 0);
            _grid.CellPainting += PaintSheetCell;
            _grid.CurrentCellChanged += (s, e) => _grid.Invalidate();
            _grid.CellValueNeeded += (s, e) =>
            {
                if (e.RowIndex >= 0 && e.ColumnIndex >= 0) e.Value = DisplayValue(e.RowIndex, e.ColumnIndex);
            };
            _grid.CellFormatting += (s, e) =>
            {
                if (e.RowIndex < 0 || e.RowIndex >= _matrix.Count || e.ColumnIndex < 0 || e.ColumnIndex >= _matrix[e.RowIndex].Count) return;
                var cell = _matrix[e.RowIndex][e.ColumnIndex];
                e.CellStyle!.BackColor = cell.BgColor;
                // satu sel: seleksi = bingkai hijau saja (Android); rentang: rona hijau tipis di atas latar sel, isi tetap terbaca
                e.CellStyle.SelectionBackColor = _multiSel ? TintTeal(cell.BgColor) : cell.BgColor;
                // [Red] dsb. dari format angka mengalahkan warna huruf sel (seperti Excel)
                var ink = FormatInk(e.RowIndex, e.ColumnIndex) ?? (cell.FontColor.IsEmpty ? Theme.PAPER_INK : cell.FontColor);
                e.CellStyle.SelectionForeColor = ink;
                e.CellStyle.ForeColor = ink;
                e.CellStyle.Font = CellFont(cell);
                e.CellStyle.Alignment = AlignOf(cell, e.RowIndex, e.ColumnIndex);
                e.CellStyle.WrapMode = cell.Wrap ? DataGridViewTriState.True : DataGridViewTriState.False;
            };
            _grid.RowHeightChanged += (s, e) =>
            {
                // tinggi baris diseret pemakai (tinggi yang dipasang editor sendiri diabaikan)
                if (_updatingUi || _applyingRows || e.Row.Index < 0) return;
                int r = e.Row.Index;
                float pt = Math.Clamp(PxToPt(e.Row.Height), 1f, 409f);
                if (_rowH.TryGetValue(r, out float old) && Math.Abs(old - pt) < 0.3f) return;
                PushUndo();
                EnsureCell(r, 0);
                _rowH[r] = pt;
                _rowPx[r] = e.Row.Height;
                MarkDirty();
                _grid.Invalidate();
            };
            _grid.CellMouseClick += (s, e) =>
            {
                // tombol ▾ saringan di sel judul tabel
                if (e.Button != MouseButtons.Left || !IsFilterHeader(e.RowIndex, e.ColumnIndex)) return;
                var cell = _grid.GetCellDisplayRectangle(e.ColumnIndex, e.RowIndex, false);
                var btn = FilterButtonRect(new Rectangle(0, 0, cell.Width, cell.Height));
                if (!btn.Contains(e.Location)) return;
                ShowFilterMenu(e.ColumnIndex, _grid.RectangleToScreen(cell));
            };
            _grid.RowDividerDoubleClick += (s, e) =>
            {
                // klik dua kali batas nomor baris: tinggi kembali mengikuti isi (seperti Excel)
                e.Handled = true;
                if (e.RowIndex < 0 || !_rowH.ContainsKey(e.RowIndex)) return;
                PushUndo();
                _rowH.Remove(e.RowIndex);
                MarkDirty();
                RenderGrid();
            };
            _grid.SelectionChanged += (s, e) =>
            {
                bool multi = _grid.GetCellCount(DataGridViewElementStates.Selected) > 1;
                if (multi != _multiSel) { _multiSel = multi; _grid.Invalidate(); }
                UpdateSelectionStats();
            };
            _grid.ColumnWidthChanged += (s, e) =>
            {
                if (_updatingUi) return;
                int c = e.Column.Index;
                float dp = PxToDp(e.Column.Width);
                if (c >= _numCols) EnsureCell(0, c);   // lebar kolom kosong di luar data ikut tersimpan
                if (Math.Abs(dp - ColDp(c)) < 0.5f) return;
                PushUndo();                       // keadaan sebelum seret (model belum berubah)
                SetColDp(c, dp);
                MarkDirty();
                ApplyRowHeights();                // teks terbungkus menyesuaikan lebar baru
                _grid.Invalidate();
            };
            _grid.ColumnDividerDoubleClick += (s, e) =>
            {
                // klik dua kali batas judul kolom: pas dengan isi (Android fitColumn; sel gabungan tidak dihitung)
                e.Handled = true;
                if (e.ColumnIndex < 0) return;
                PushUndo();
                SetColDp(e.ColumnIndex, FitColumnDp(e.ColumnIndex));
                MarkDirty();
                RenderGrid();
            };
            _grid.CellEnter += (s, e) =>
            {
                if (_updatingUi || e.RowIndex < 0 || e.ColumnIndex < 0) return;
                if (MergeAt(e.RowIndex, e.ColumnIndex) is { } mg && !mg.IsAnchor(e.RowIndex, e.ColumnIndex))
                {
                    // sel tertutup gabungan: pindah ke sel kiri-atasnya, atau melewatinya bila datang dari sel itu (panah)
                    var (tr, tc) = SkipCovered(mg, _activeRow, _activeCol, e.RowIndex, e.ColumnIndex);
                    BeginInvoke(new Action(() =>
                    {
                        if (tr < _grid.RowCount && tc < _grid.ColumnCount && !_grid.IsCurrentCellInEditMode)
                            _grid.CurrentCell = _grid.Rows[tr].Cells[tc];
                    }));
                    return;
                }
                _activeRow = e.RowIndex;
                _activeCol = e.ColumnIndex;
                _typingCell = null;
                SyncFormulaBar();
            };
            _grid.CellValuePushed += (s, e) =>
            {
                if (_updatingUi) return;
                string pushed = e.Value?.ToString() ?? "";
                bool exists = e.RowIndex < _matrix.Count && e.ColumnIndex < _matrix[e.RowIndex].Count;
                if ((exists ? EditText(_matrix[e.RowIndex][e.ColumnIndex]) : "") == pushed) return;   // tidak berubah: lembar tidak diperluas, rumus asal tetap
                PushUndo(); _typingCell = null;
                EnsureCell(e.RowIndex, e.ColumnIndex);
                _matrix[e.RowIndex][e.ColumnIndex].ValStr = CellInput(_matrix[e.RowIndex][e.ColumnIndex], pushed);
                MarkDirty();
            };
            _grid.CellEndEdit += (s, e) => { SyncFormulaBar(); if (e.RowIndex >= 0) RefreshRowHeight(e.RowIndex); _grid.Invalidate(); };
            _grid.EditingControlShowing += (s, e) =>
            {
                if (e.Control is TextBox editor && _grid.CurrentCell is { } cell)
                {
                    editor.Text = cell.RowIndex < _matrix.Count && cell.ColumnIndex < _matrix[cell.RowIndex].Count ? EditText(_matrix[cell.RowIndex][cell.ColumnIndex]) : "";
                    editor.SelectAll();
                }
            };

            gridContainer.Controls.Add(_grid);
            // jendela diperbesar: tambah kolom/baris kosong agar grid tetap penuh
            _grid.Resize += (s, e) =>
            {
                if (_updatingUi || _grid.Columns.Count == 0) return;
                if (ViewColumns() > _grid.ColumnCount || ViewRows() > _grid.RowCount) RenderGrid();
            };

            // Mode Dokumen: halaman A4 seperti hasil cetak/PDF (Android SheetDocView), menggantikan grid
            _docView = new SheetDocView { Dock = DockStyle.Fill, Visible = false };

            // bilah bawah: Sheet / Dokumen (Android: kontrol segmen kecil di kanan bilah bawah)
            var bottomBar = new Panel { Dock = DockStyle.Bottom, Height = Theme.S(40), BackColor = Theme.SURFACE, Padding = new Padding(Theme.S(8), Theme.S(4), Theme.S(12), Theme.S(4)) };
            bottomBar.Paint += (s, e) => { using var lp = new Pen(Theme.LINE); e.Graphics.DrawLine(lp, 0, 0, bottomBar.Width, 0); };
            _modeSeg = new Segmented
            {
                Items = new[] { "Lembar", "Dokumen" },
                Dock = DockStyle.Right,
                Width = Theme.S(176),
                TrackColor = Theme.SURFACE2,
                ThumbColor = Theme.TEAL,
                ThumbTextColor = Theme.ON_TEAL,
                Font = Theme.FontLabel(9.5f, FontStyle.Bold),
                AccessibleName = "Mode tampilan: Lembar atau Dokumen (pratinjau Word)"
            };
            int segText = _modeSeg.Items.Max(t => TextRenderer.MeasureText(t, _modeSeg.Font).Width);
            _modeSeg.Width = (segText + Theme.S(28)) * 2 + Theme.S(8);
            _modeSeg.Height = Theme.S(30);
            _modeSeg.SelectedChanged += i => SetDocMode(i == 1);
            _modeHint = new Label
            {
                Dock = DockStyle.Fill,
                ForeColor = Theme.MUTED,
                BackColor = Theme.SURFACE,
                Font = Theme.FontBody(9f),
                TextAlign = ContentAlignment.MiddleLeft,
                AutoEllipsis = true
            };
            // tab lembar seperti Excel: + lembar baru, ≡ daftar lembar, satu tab per lembar (klik kanan = menu lembar)
            _tabStrip = new FlowLayoutPanel
            {
                Dock = DockStyle.Left, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, WrapContents = false,
                BackColor = Theme.SURFACE, Padding = Padding.Empty, Margin = Padding.Empty,
                AccessibleName = "Lembar kerja", AccessibleRole = AccessibleRole.PageTabList
            };
            var tabGap = new Panel { Dock = DockStyle.Left, Width = Theme.S(16), BackColor = Theme.SURFACE };
            _modeHint.TextAlign = ContentAlignment.MiddleRight;
            _modeHint.Padding = new Padding(0, 0, Theme.S(16), 0);
            _modeHint.Text = "Siap";
            bottomBar.Controls.Add(_modeHint);
            bottomBar.Controls.Add(tabGap);
            bottomBar.Controls.Add(_tabStrip);
            bottomBar.Controls.Add(_modeSeg);
            // tab yang tidak muat terpotong (tidak menimpa Sheet/Dokumen); semua lembar tetap ada di daftar ≡
            bottomBar.Resize += (s, e) => _tabStrip.MaximumSize =
                new Size(Math.Max(Theme.S(160), bottomBar.ClientSize.Width - bottomBar.Padding.Horizontal - _modeSeg.Width - Theme.S(200)), 0);
            RenderTabs();

            _formulaBarV = formulaBar;
            _toolBarV = gridToolBar;
            _gridPane = gridContainer;

            Controls.Add(gridContainer);
            Controls.Add(_docView);
            Controls.Add(bottomBar);
            Controls.Add(formulaBar);
            // isi berkas yang belum bisa disunting: beri tahu sejak dibuka, bukan baru saat menyimpan
            if (_lossy.Count > 0)
            {
                _notice = new NoticeBar(LossyNotice());
                Controls.Add(_notice);
            }
            if (_recovered != null)
            {
                _recoveredNotice = AutoRecover.RecoveredNotice(_recovered, _savePath);
                Controls.Add(_recoveredNotice);
            }
            Controls.Add(gridToolBar);
            Controls.Add(topBar);
        }

        private NoticeBar? _notice;

        private string LossyNotice()
        {
            var shown = _lossy.Take(3).ToList();
            string list = string.Join(", ", shown) + (_lossy.Count > 3 ? $", dan {_lossy.Count - 3} hal lain" : "");
            return $"Buku kerja ini berisi hal yang belum bisa disunting di sini: {list}. Hal itu hilang bila berkas asli ditimpa; " +
                   "Anda akan ditanya dulu sebelum menyimpan, dan bisa memilih menyimpan salinan.";
        }
    }
}
