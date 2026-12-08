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

        public SheetCell(string valStr = "", bool isBold = false, Color? bgColor = null)
        {
            ValStr = valStr;
            IsBold = isBold;
            BgColor = bgColor ?? Color.White;
        }

        public SheetCell Clone() => new(_val, IsBold, BgColor) { IsItalic = IsItalic, IsUnderline = IsUnderline, IsStrike = IsStrike, Align = Align, KeptFormula = KeptFormula };

        public FontStyle FontStyle =>
            (IsBold ? FontStyle.Bold : 0) | (IsItalic ? FontStyle.Italic : 0) | (IsUnderline ? FontStyle.Underline : 0) | (IsStrike ? FontStyle.Strikeout : 0);

        /// <summary>Gaya untuk .xlsx; latar putih = tanpa isi.</summary>
        public SheetStyle Style => new(IsBold, IsItalic, IsUnderline, IsStrike, Align,
            BgColor.A == 0 || BgColor.ToArgb() == Color.White.ToArgb() ? 0 : BgColor.ToArgb());

        public void ApplyStyle(SheetStyle st)
        {
            IsBold = st.Bold; IsItalic = st.Italic; IsUnderline = st.Underline; IsStrike = st.Strike; Align = st.Align;
            BgColor = st.Fill == 0 ? Color.White : Color.FromArgb(st.Fill);
        }

        /// <summary>Hapus format: semua gaya kembali bawaan, isi tetap.</summary>
        public void ClearStyle() => ApplyStyle(SheetStyle.Default);
    }

    /// <summary>
    /// Porting dari SheetEditorActivity.kt:
    /// Editor Spreadsheet Excel (.xlsx & .csv) dengan dukungan Formula Bar (fx), evaluasi rumus rekursif
    /// (mesin rumus Android: SUM, IF, VLOOKUP, SUMIF, COUNTIF, teks, tanggal, dll.), semua lembar buku kerja (tab di bilah
    /// bawah), Urungkan/Ulangi per lembar, templat siap pakai, Voice Reader, Cetak, serta Simpan (Ctrl+S) dan Simpan
    /// Sebagai (.xlsx semua lembar / .csv lembar aktif).
    /// </summary>
    public class SheetEditorForm : Form, IEditorWindow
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

        private int _activeRow = 0;
        private int _activeCol = 0;
        private bool _updatingUi = false;
        private bool _dirty;

        // ---------------- Urungkan / Ulangi (Android 4.4: SheetModel undo) ----------------
        private sealed record Snapshot(List<List<SheetCell>> Cells, int Cols, int Row, int Col, List<CellRange> Merges, Dictionary<int, float> ColW);
        private const int MaxUndo = 100;
        private readonly List<Snapshot> _undo = new(), _redo = new();
        private (int, int)? _typingCell;
        private Control? _undoBtn, _redoBtn;

        private Snapshot TakeSnapshot() => new(
            _matrix.Select(r => r.Select(c => c.Clone()).ToList()).ToList(), _numCols, _activeRow, _activeCol,
            new List<CellRange>(_merges), new Dictionary<int, float>(_colW));

        private void Restore(Snapshot s)
        {
            _matrix.Clear();
            _matrix.AddRange(s.Cells.Select(r => r.Select(c => c.Clone()).ToList()));
            _numCols = s.Cols;
            _merges.Clear(); _merges.AddRange(s.Merges);
            _colW.Clear(); foreach (var kv in s.ColW) _colW[kv.Key] = kv.Value;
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

        // ---------------- Lembar buku kerja (tab di bilah bawah) ----------------

        /// <summary>
        /// Satu lembar buku kerja. Isi lembar aktif hidup di _matrix/_merges/_colW (dipakai seluruh editor); lembar lain
        /// disimpan di sini sampai dibuka lagi. Urungkan/Ulangi per lembar.
        /// </summary>
        private sealed class SheetPage
        {
            public string Name = "Lembar1";
            public bool Hidden;
            public List<List<SheetCell>> Matrix = new();
            public int Cols = 4;
            public List<CellRange> Merges = new();
            public Dictionary<int, float> ColW = new();
            public int Row, Col;
            public List<Snapshot> Undo = new(), Redo = new();
        }

        private readonly List<SheetPage> _pages = new();
        private int _activePage;
        private FlowLayoutPanel _tabStrip = null!;
        private readonly ToolTip _tabTips = new();

        internal int SheetCount => _pages.Count;
        internal int ActiveSheet => _activePage;
        internal string SheetName(int i) => _pages[i].Name;
        internal bool SheetHidden(int i) => _pages[i].Hidden;

        /// <summary>Isi lembar ke-i: lembar aktif dari editor, lembar lain dari simpanannya.</summary>
        private (List<List<SheetCell>> Matrix, int Cols, List<CellRange> Merges, Dictionary<int, float> ColW) PageView(int i) =>
            i == _activePage ? (_matrix, _numCols, _merges, _colW) : (_pages[i].Matrix, _pages[i].Cols, _pages[i].Merges, _pages[i].ColW);

        /// <summary>Simpan isi lembar aktif ke halamannya (sebelum pindah lembar).</summary>
        private void StashActive()
        {
            var p = _pages[_activePage];
            p.Matrix = new List<List<SheetCell>>(_matrix);
            p.Cols = _numCols;
            p.Merges = new List<CellRange>(_merges);
            p.ColW = new Dictionary<int, float>(_colW);
            p.Row = _activeRow; p.Col = _activeCol;
            p.Undo = new List<Snapshot>(_undo);
            p.Redo = new List<Snapshot>(_redo);
        }

        /// <summary>Jadikan lembar ke-i aktif: isinya pindah ke editor, simpanan halamannya dikosongkan.</summary>
        private void LoadPage(int i)
        {
            var p = _pages[i];
            _activePage = i;
            _numCols = Math.Max(1, p.Cols);
            _matrix.Clear(); _matrix.AddRange(p.Matrix);
            if (_matrix.Count == 0) _matrix.Add(Enumerable.Range(0, _numCols).Select(_ => new SheetCell("")).ToList());
            _merges.Clear(); _merges.AddRange(p.Merges);
            _colW.Clear(); foreach (var kv in p.ColW) _colW[kv.Key] = kv.Value;
            _activeRow = Math.Max(0, p.Row);
            _activeCol = Math.Clamp(p.Col, 0, MaxColumns - 1);
            _undo.Clear(); _undo.AddRange(p.Undo);
            _redo.Clear(); _redo.AddRange(p.Redo);
            p.Matrix = new(); p.Merges = new(); p.ColW = new(); p.Undo = new(); p.Redo = new();
            _typingCell = null;
            SheetCell.Generation++;   // mesin rumus: isi lain, hasil tembolok dibuang
        }

        /// <summary>Buka lembar ke-i (klik tab, Ctrl+PgUp/PgDn, daftar ≡).</summary>
        internal void SwitchSheet(int i)
        {
            if (i < 0 || i >= _pages.Count || i == _activePage || !_grid.EndEdit()) return;
            StashActive();
            LoadPage(i);
            AfterSheetChange(rebuildTabs: false);
        }

        private void AfterSheetChange(bool rebuildTabs)
        {
            _grid.ClearSelection();
            PaintUndo();
            RenderGrid();
            if (rebuildTabs) RenderTabs(); else RestyleTabs();
            UpdateSelectionStats();
        }

        /// <summary>Lembar tampak berikutnya/sebelumnya; lembar tersembunyi dilewati seperti Excel.</summary>
        private void StepSheet(int dir)
        {
            for (int i = _activePage + dir; i >= 0 && i < _pages.Count; i += dir)
                if (!_pages[i].Hidden) { SwitchSheet(i); return; }
        }

        /// <summary>Lembar kosong baru di kanan lembar aktif (Shift+F11).</summary>
        internal void AddSheet()
        {
            if (!_grid.EndEdit()) return;
            StashActive();
            var p = new SheetPage { Name = NewSheetName(), Cols = 4 };
            for (int r = 0; r < 8; r++) p.Matrix.Add(Enumerable.Range(0, 4).Select(_ => new SheetCell("")).ToList());
            _pages.Insert(_activePage + 1, p);
            LoadPage(_activePage + 1);
            MarkDirty();
            AfterSheetChange(rebuildTabs: true);
        }

        private string NewSheetName()
        {
            for (int n = _pages.Count + 1; ; n++)
            {
                string name = "Lembar" + n;
                if (!_pages.Any(p => p.Name.Equals(name, StringComparison.OrdinalIgnoreCase))) return name;
            }
        }

        /// <summary>Aturan nama lembar Excel; null = boleh dipakai.</summary>
        internal string? SheetNameProblem(string name, int self)
        {
            if (name.Length == 0) return "Nama lembar tidak boleh kosong.";
            if (name.Length > 31) return "Nama lembar maksimal 31 karakter.";
            if (name.IndexOfAny(new[] { '\\', '/', '*', '?', '[', ']', ':' }) >= 0) return "Nama lembar tidak boleh berisi \\ / * ? [ ] :";
            if (name.StartsWith('\'') || name.EndsWith('\'')) return "Nama lembar tidak boleh diawali atau diakhiri tanda petik (').";
            if (name.Equals("History", StringComparison.OrdinalIgnoreCase)) return "Nama “History” dipakai Excel sendiri. Pilih nama lain.";
            for (int i = 0; i < _pages.Count; i++)
                if (i != self && _pages[i].Name.Equals(name, StringComparison.OrdinalIgnoreCase)) return $"Sudah ada lembar bernama “{name}”.";
            return null;
        }

        private void RenameSheet(int i)
        {
            if (i < 0 || i >= _pages.Count) return;
            string value = _pages[i].Name;
            while (true)
            {
                string? name = Ui.AskText(this, "Ganti nama lembar", "Nama lembar (maks. 31 karakter)", value: value)?.Trim();
                if (name == null || name == _pages[i].Name) return;
                if (SheetNameProblem(name, i) is { } problem)
                {
                    Msg.Show(this, problem, "Ganti nama lembar", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    value = name;
                    continue;
                }
                RenameSheet(i, name);
                return;
            }
        }

        /// <summary>Ganti nama lembar; rumus asal Excel yang merujuknya (Lama!A1) ikut diperbarui seperti di Excel.</summary>
        internal void RenameSheet(int i, string name)
        {
            string old = _pages[i].Name;
            _pages[i].Name = name;
            ForEachKeptFormula(kf => FormulaRefs.RenameSheet(kf, old, name));
            MarkDirty();
            RenderTabs();
            RefreshDocIfShown();
        }

        private void ForEachKeptFormula(Func<string, string> change)
        {
            for (int i = 0; i < _pages.Count; i++)
                foreach (var row in PageView(i).Matrix)
                    foreach (var cell in row)
                        if (cell.KeptFormula is { } kf && kf.Contains('!')) cell.KeptFormula = change(kf);
        }

        private int NearestVisible(int from)
        {
            for (int d = 0; d < _pages.Count; d++)
            {
                if (from + d < _pages.Count && !_pages[from + d].Hidden) return from + d;
                if (from - d >= 0 && !_pages[from - d].Hidden) return from - d;
            }
            return Math.Clamp(from, 0, _pages.Count - 1);
        }

        /// <summary>Hapus lembar (tidak bisa diurungkan, seperti Excel); rujukan rumus ke lembar itu menjadi #REF!.</summary>
        internal void DeleteSheet(int i, bool ask = true)
        {
            if (i < 0 || i >= _pages.Count) return;
            if (_pages.Count == 1) { Theme.Toast(this, "Buku kerja perlu minimal satu lembar"); return; }
            if (!_pages[i].Hidden && _pages.Count(p => !p.Hidden) == 1) { Theme.Toast(this, "Minimal satu lembar harus tampak"); return; }
            if (ask && Msg.Show(this, $"Hapus lembar “{_pages[i].Name}”?\n\nIsinya tidak bisa dikembalikan dengan Urungkan.", "Hapus lembar",
                    MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2) != DialogResult.Yes) return;
            if (!_grid.EndEdit()) return;
            string name = _pages[i].Name;
            StashActive();
            _pages.RemoveAt(i);
            int next = _activePage > i ? _activePage - 1 : Math.Min(_activePage, _pages.Count - 1);
            if (_pages[next].Hidden) next = NearestVisible(next);
            _activePage = next;   // halaman yang dibuka sudah tersimpan: LoadPage memuatnya kembali
            LoadPage(next);
            ForEachKeptFormula(kf => FormulaRefs.DropSheet(kf, name));
            MarkDirty();
            AfterSheetChange(rebuildTabs: true);
        }

        internal void MoveSheet(int i, int dir)
        {
            int j = i + dir;
            if (i < 0 || i >= _pages.Count || j < 0 || j >= _pages.Count) return;
            (_pages[i], _pages[j]) = (_pages[j], _pages[i]);
            if (_activePage == i) _activePage = j; else if (_activePage == j) _activePage = i;
            MarkDirty();
            RenderTabs();
        }

        internal void ToggleSheetHidden(int i)
        {
            if (i < 0 || i >= _pages.Count) return;
            var p = _pages[i];
            if (!p.Hidden && _pages.Count(x => !x.Hidden) == 1) { Theme.Toast(this, "Minimal satu lembar harus tampak"); return; }
            p.Hidden = !p.Hidden;
            MarkDirty();
            if (p.Hidden && i == _activePage && NearestVisible(i) is int next && next != i)
            {
                StashActive();
                LoadPage(next);
                AfterSheetChange(rebuildTabs: true);
                return;
            }
            RenderTabs();
        }

        /// <summary>Bangun ulang tab lembar: + (lembar baru), ≡ (daftar semua lembar), lalu satu tab per lembar.</summary>
        private void RenderTabs()
        {
            if (_tabStrip == null) return;
            _tabStrip.SuspendLayout();
            var old = _tabStrip.Controls.Cast<Control>().ToList();
            _tabStrip.Controls.Clear();
            foreach (var c in old) c.Dispose();
            _tabStrip.Controls.Add(TabButton("+", "Lembar baru (Shift+F11)", _ => AddSheet()));
            if (_pages.Count > 1) _tabStrip.Controls.Add(TabButton("≡", "Semua lembar (Ctrl+PgUp / Ctrl+PgDn untuk berpindah)", ShowSheetList));
            for (int i = 0; i < _pages.Count; i++)
            {
                int idx = i;
                var tab = new Label
                {
                    AutoSize = false, AutoEllipsis = true, UseMnemonic = false, TextAlign = ContentAlignment.MiddleCenter,
                    BackColor = Theme.SURFACE, Margin = Padding.Empty, Cursor = Cursors.Hand, Tag = idx, AccessibleRole = AccessibleRole.PageTab
                };
                tab.Paint += (s, e) =>
                {
                    if (idx != _activePage) return;
                    using var b = new SolidBrush(Theme.TEAL);
                    e.Graphics.FillRectangle(b, Theme.S(8), tab.Height - Theme.S(3), tab.Width - Theme.S(16), Theme.S(3));
                };
                tab.MouseUp += (s, e) =>
                {
                    if (e.Button == MouseButtons.Right) ShowSheetMenu(idx, tab, e.Location);
                    else if (e.Button == MouseButtons.Left) SwitchSheet(idx);
                };
                tab.DoubleClick += (s, e) => BeginInvoke(new Action(() => RenameSheet(idx)));
                _tabStrip.Controls.Add(tab);
            }
            RestyleTabs();
            _tabStrip.ResumeLayout(true);
        }

        /// <summary>Tab mengikuti lembar aktif tanpa dibangun ulang (klik dua kali tetap mengenai tab yang sama).</summary>
        private void RestyleTabs()
        {
            if (_tabStrip == null) return;
            foreach (Control c in _tabStrip.Controls)
            {
                if (c is not Label { Tag: int i } tab || i >= _pages.Count) continue;
                var p = _pages[i];
                bool active = i == _activePage;
                tab.Text = p.Hidden ? p.Name + " (tersembunyi)" : p.Name;
                tab.Font = Theme.FontLabel(9.5f, active ? FontStyle.Bold : p.Hidden ? FontStyle.Italic : FontStyle.Regular);
                tab.ForeColor = active ? Theme.OnDark(Theme.TEAL) : Theme.MUTED;
                tab.AccessibleName = "Lembar " + p.Name + (active ? ", aktif" : "") + (p.Hidden ? ", tersembunyi" : "");
                tab.Size = new Size(Math.Min(Theme.S(170), TextRenderer.MeasureText(tab.Text, tab.Font).Width + Theme.S(28)), Theme.S(32));
                _tabTips.SetToolTip(tab, p.Name + " · klik kanan: menu lembar · klik dua kali: ganti nama");
                tab.Invalidate();
            }
        }

        private Label TabButton(string glyph, string tip, Action<Control> click)
        {
            var b = new Label
            {
                Text = glyph, AutoSize = false, Size = new Size(Theme.S(30), Theme.S(32)), TextAlign = ContentAlignment.MiddleCenter,
                Font = Theme.FontLabel(12f, FontStyle.Bold), ForeColor = Theme.MUTED, BackColor = Theme.SURFACE, Margin = Padding.Empty,
                Cursor = Cursors.Hand, UseMnemonic = false, AccessibleRole = AccessibleRole.PushButton, AccessibleName = tip
            };
            b.MouseEnter += (s, e) => b.ForeColor = Theme.OnDark(Theme.TEAL);
            b.MouseLeave += (s, e) => b.ForeColor = Theme.MUTED;
            b.MouseUp += (s, e) => { if (e.Button == MouseButtons.Left) BeginInvoke(new Action(() => click(b))); };
            _tabTips.SetToolTip(b, tip);
            return b;
        }

        private static string MenuText(string s) => s.Replace("&", "&&");

        private void ShowSheetList(Control anchor)
        {
            var m = new ContextMenuStrip { Font = Theme.FontBody(10f) };
            for (int i = 0; i < _pages.Count; i++)
            {
                int idx = i;
                var item = new ToolStripMenuItem(MenuText(_pages[i].Name + (_pages[i].Hidden ? " (tersembunyi)" : ""))) { Checked = i == _activePage };
                item.Click += (s, e) => SwitchSheet(idx);
                m.Items.Add(item);
            }
            m.Closed += (s, e) => BeginInvoke(new Action(m.Dispose));
            m.Show(anchor, new Point(0, -m.PreferredSize.Height));
        }

        private void ShowSheetMenu(int i, Control tab, Point at)
        {
            if (i >= _pages.Count) return;
            var p = _pages[i];
            var m = new ContextMenuStrip { Font = Theme.FontBody(10f) };
            m.Items.Add("Ganti nama…", null, (s, e) => RenameSheet(i));
            m.Items.Add("Lembar baru\tShift+F11", null, (s, e) => { SwitchSheet(i); AddSheet(); });
            m.Items.Add("Hapus lembar…", null, (s, e) => DeleteSheet(i)).Enabled = _pages.Count > 1;
            m.Items.Add(new ToolStripSeparator());
            m.Items.Add("Pindah ke kiri", null, (s, e) => MoveSheet(i, -1)).Enabled = i > 0;
            m.Items.Add("Pindah ke kanan", null, (s, e) => MoveSheet(i, +1)).Enabled = i < _pages.Count - 1;
            m.Items.Add(p.Hidden ? "Tampilkan lembar" : "Sembunyikan lembar", null, (s, e) => ToggleSheetHidden(i)).Enabled =
                p.Hidden || _pages.Count(x => !x.Hidden) > 1;
            m.Closed += (s, e) => BeginInvoke(new Action(m.Dispose));
            m.Show(tab, at);
        }

        protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
        {
            // simpan & pindah lembar berlaku juga saat menyunting sel (isian dikunci dulu) dan di Mode Dokumen
            if (keyData == (Keys.Control | Keys.S)) { Save(); return true; }
            if (keyData == (Keys.Control | Keys.Shift | Keys.S)) { SaveAs(); return true; }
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
                p => XlsxWriter.WriteBook(p, Enumerable.Range(0, _pages.Count).Select(ExportPage).ToList(), _activePage),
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
                    _newName = "Invoice_Kuitansi";
                    return;
                case TEMPLATE_PRESENSI:
                    LoadPresensiTemplate();
                    _newName = "Presensi_Daftar_Hadir";
                    return;
                case TEMPLATE_BLANK:
                    ResetLayout();
                    _matrix.Clear();
                    _numCols = 4;
                    for (int r = 0; r < 8; r++)
                        _matrix.Add(Enumerable.Range(0, _numCols).Select(_ => new SheetCell("")).ToList());
                    _newName = "Spreadsheet_Baru";
                    return;
            }

            SeedDefaultMatrix();
            _newName = "Laporan_Keuangan_Depup";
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
            _activeRow = _activeCol = 0;
        }

        /// <summary>Lembar baru/templat: tanpa sel gabungan, lebar kolom bawaan.</summary>
        private void ResetLayout() { _merges.Clear(); _colW.Clear(); }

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
                new[] { "Produk/Item", "Qty", "Harga Satuan", "Total (Rp)" },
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
        }

        private void LoadInvoiceTemplate()
        {
            ResetLayout();
            _colW[1] = 140f; _colW[3] = 130f;
            _matrix.Clear();
            _numCols = 4;
            _matrix.Add(new List<SheetCell> { new("No Invoice", true, Theme.SHEET_HEAD), new("Klien", true, Theme.SHEET_HEAD), new("Jatuh Tempo", true, Theme.SHEET_HEAD), new("Total Tagihan", true, Theme.SHEET_HEAD) });
            // angka ditulis dengan pemisah ribuan seperti hasil rumus (23.500.000), jadi satu kolom tampil seragam
            _matrix.Add(new List<SheetCell> { new("INV-001"), new("PT Depup Tech"), new("28 Okt 2026"), new("15.000.000") });
            _matrix.Add(new List<SheetCell> { new("INV-002"), new("CV Jaya Abadi"), new("30 Okt 2026"), new("8.500.000") });
            _matrix.Add(new List<SheetCell> { new("TOTAL", true, Theme.SHEET_TOTAL), new("", false, Theme.SHEET_TOTAL), new("", false, Theme.SHEET_TOTAL), new("=SUM(D2:D3)", true, Theme.SHEET_TOTAL) });
        }

        private void LoadPresensiTemplate()
        {
            ResetLayout();
            _colW[0] = 140f;
            _matrix.Clear();
            _numCols = 4;
            _matrix.Add(new List<SheetCell> { new("Nama Karyawan", true, Theme.SHEET_HEAD), new("Hadir", true, Theme.SHEET_HEAD), new("Izin", true, Theme.SHEET_HEAD), new("Status", true, Theme.SHEET_HEAD) });
            _matrix.Add(new List<SheetCell> { new("Budi Pratama"), new("22"), new("0"), new("Lengkap") });
            _matrix.Add(new List<SheetCell> { new("Siti Aminah"), new("21"), new("1"), new("Izin Sakit") });
            _matrix.Add(new List<SheetCell> { new("Andi Wijaya"), new("22"), new("0"), new("Lengkap") });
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
            topBar.AddAction("Cetak", "Cetak spreadsheet", false, PrintSheet);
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
                _matrix[_activeRow][_activeCol].ValStr = _formulaEt.Text;
                MarkDirty();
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
                AllowUserToResizeRows = false,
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
                e.CellStyle.SelectionForeColor = Theme.PAPER_INK;
                e.CellStyle.ForeColor = Theme.PAPER_INK;
                e.CellStyle.Font = Theme.FontBody(10f, cell.FontStyle);
                e.CellStyle.Alignment = AlignOf(cell, e.RowIndex, e.ColumnIndex);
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
                _matrix[e.RowIndex][e.ColumnIndex].ValStr = pushed;
                MarkDirty();
            };
            _grid.CellEndEdit += (s, e) => { SyncFormulaBar(); _grid.Invalidate(); };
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

        // ================= MODE DOKUMEN =================

        private SheetDocView _docView = null!;
        private Segmented _modeSeg = null!;
        private Label _modeHint = null!;
        private Control _formulaBarV = null!, _toolBarV = null!, _gridPane = null!;
        private bool _docMode;
        /// <summary>Pratinjau terakhir + kunci isinya: pindah bolak-balik tanpa perubahan memakai halaman yang sama.</summary>
        private (long Key, SheetLayout.Doc Doc)? _docCache;

        internal bool DocMode => _docMode;
        internal SheetDocView DocView => _docView;

        /// <summary>Judul cetak / Mode Dokumen / Bacakan: nama buku kerja, ditambah nama lembar bila lebih dari satu.</summary>
        private string SheetTitle()
        {
            string doc = Path.GetFileNameWithoutExtension(DocName);
            if (string.IsNullOrWhiteSpace(doc)) doc = "Spreadsheet";
            return _pages.Count > 1 ? $"{doc} – {_pages[_activePage].Name}" : doc;
        }

        /// <summary>Sidik isi yang tampak di halaman: nilai, gaya, jumlah kolom, judul, garis kisi.</summary>
        private long DocFingerprint()
        {
            var h = new HashCode();
            h.Add(_numCols); h.Add(_matrix.Count); h.Add(SheetTitle()); h.Add(_currentGridlines); h.Add(_currentCurrency);
            for (int r = 0; r < _matrix.Count; r++)
                for (int c = 0; c < Math.Min(_numCols, _matrix[r].Count); c++)
                {
                    var cell = _matrix[r][c];
                    h.Add(cell.ValStr); h.Add(cell.FontStyle); h.Add(cell.Align); h.Add(cell.BgColor.ToArgb());
                }
            foreach (var m in _merges) h.Add(m);
            foreach (var kv in _colW.OrderBy(k => k.Key)) { h.Add(kv.Key); h.Add(kv.Value); }
            return h.ToHashCode();
        }

        /// <summary>Isi lembar untuk Mode Dokumen/cetak: nilai tampilan, tebal, angka rata kanan, latar versi cetak.</summary>
        private SheetLayout.Grid PrintGrid(string name)
        {
            var rows = new List<IReadOnlyList<SheetLayout.Cell>>(_matrix.Count);
            for (int r = 0; r < _matrix.Count; r++)
            {
                var row = new List<SheetLayout.Cell>(_numCols);
                for (int c = 0; c < _numCols; c++)
                {
                    var cell = c < _matrix[r].Count ? _matrix[r][c] : null;
                    if (cell == null) { row.Add(new SheetLayout.Cell("")); continue; }
                    bool num = cell.ValStr.Length > 0 && CellResult(r, c) is double;
                    var mg = MergeAt(r, c);
                    var fill = SheetLayout.PrintFill(mg is { } m0 && m0.Top < _matrix.Count && m0.Left < _matrix[m0.Top].Count ? _matrix[m0.Top][m0.Left].BgColor : cell.BgColor);
                    var src = mg is { } m1 && m1.Top < _matrix.Count && m1.Left < _matrix[m1.Top].Count ? _matrix[m1.Top][m1.Left] : cell;
                    row.Add(new SheetLayout.Cell(DisplayValue(r, c), cell.IsBold, num, fill, src.Align, cell.IsItalic, cell.IsUnderline, cell.IsStrike));
                }
                rows.Add(row);
            }
            // lebar = lebar editor (dp × 0,75 → pt, seperti Android printGrid): yang muat di layar juga muat dicetak
            var widths = new float[_numCols];
            for (int c = 0; c < _numCols; c++) widths[c] = ColDp(c) * SheetUnits.PT_PER_DP;
            return new SheetLayout.Grid(name, rows, widths, new List<CellRange>(_merges));
        }

        /// <summary>Halaman A4 untuk isi saat ini (dari tembolok bila isinya belum berubah).</summary>
        internal SheetLayout.Doc CurrentDoc()
        {
            long key = DocFingerprint();
            if (_docCache is { } c && c.Key == key) return c.Doc;
            string title = SheetTitle();
            var doc = new SheetLayout.Doc(title, new[] { PrintGrid(title) }) { Gridlines = _currentGridlines };
            // pratinjau hanya pernah menampilkan dokumen tembolok: yang lama dilepas dulu baru dibuang
            if (_docCache is { } old)
            {
                if (ReferenceEquals(_docView.Doc, old.Doc)) _docView.Doc = null;
                old.Doc.Dispose();
            }
            _docCache = (key, doc);
            return doc;
        }

        /// <summary>Isi berubah saat Mode Dokumen tampil (templat, pengaturan): susun ulang halaman.</summary>
        private void RefreshDocIfShown()
        {
            if (!_docMode) return;
            var doc = CurrentDoc();
            if (!ReferenceEquals(_docView.Doc, doc)) _docView.Doc = doc; else _docView.Invalidate();
            _modeHint.Text = $"{doc.Count} halaman A4 · Ctrl+roda untuk memperbesar · Esc kembali ke lembar";
        }

        /// <summary>
        /// Sheet ⇄ Dokumen (Android setDocMode): bilah rumus &amp; pita alat disembunyikan, grid diganti halaman A4.
        /// Urungkan/Ulangi nonaktif selama pratinjau; Esc atau Kembali kembali ke Sheet.
        /// </summary>
        internal void SetDocMode(bool on)
        {
            if (on == _docMode) { _modeSeg.SelectedIndex = on ? 1 : 0; return; }
            if (on)
            {
                if (!_grid.EndEdit()) { _modeSeg.SelectedIndex = 0; return; }
                SheetLayout.Doc doc;
                try
                {
                    Cursor = Cursors.WaitCursor;
                    doc = CurrentDoc();
                }
                catch (Exception ex)
                {
                    _modeSeg.SelectedIndex = 0;
                    Theme.Toast(this, "Pratinjau dokumen gagal: " + ex.Message);
                    return;
                }
                finally { Cursor = Cursors.Default; }
                _docMode = true;
                SuspendLayout();
                if (!ReferenceEquals(_docView.Doc, doc)) _docView.Doc = doc;
                _formulaBarV.Visible = false;
                _toolBarV.Visible = false;
                _gridPane.Visible = false;
                _docView.Visible = true;
                ResumeLayout(true);
                _docView.Focus();
                _modeHint.Text = $"{doc.Count} halaman A4 · Ctrl+roda untuk memperbesar · Esc kembali ke lembar";
            }
            else
            {
                _docMode = false;
                SuspendLayout();
                _docView.Visible = false;
                _gridPane.Visible = true;
                _formulaBarV.Visible = true;
                _toolBarV.Visible = true;
                ResumeLayout(true);
                _grid.Focus();
                UpdateSelectionStats();
            }
            _modeSeg.SelectedIndex = on ? 1 : 0;
            PaintUndo();
        }

        protected override void OnFormClosed(FormClosedEventArgs e)
        {
            _recover?.Closed();
            _recover?.Dispose();
            _ribbonTips.Dispose();
            _tabTips.Dispose();
            if (_docView != null) _docView.Doc = null;
            _docCache?.Doc.Dispose();
            _docCache = null;
            base.OnFormClosed(e);
        }

        /// <summary>
        /// Judul kolom/baris (nomor baris digambar di sini, tanpa segitiga penanda WinForms) dan bingkai seleksi hijau
        /// 2px membulat dengan bulatan penarik, seperti SheetGridView Android.
        /// </summary>
        private void PaintSheetCell(object? sender, DataGridViewCellPaintingEventArgs e)
        {
            var g = e.Graphics!;
            var cur = _grid.CurrentCell;
            bool header = e.RowIndex < 0 || e.ColumnIndex < 0;
            if (header)
            {
                if (e.RowIndex < 0 && e.ColumnIndex < 0) { using var bb = new SolidBrush(Theme.SURFACE2); g.FillRectangle(bb, e.CellBounds); e.Handled = true; return; }
                bool active = cur != null && (e.RowIndex < 0 ? cur.ColumnIndex == e.ColumnIndex : cur.RowIndex == e.RowIndex);
                using (var bb = new SolidBrush(Theme.SURFACE2)) g.FillRectangle(bb, e.CellBounds);
                g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
                if (active)
                {
                    var pr = e.RowIndex < 0
                        ? Rectangle.Inflate(e.CellBounds, -Theme.S(2), -Theme.S(4))
                        : Rectangle.Inflate(e.CellBounds, -Theme.S(4), -Theme.S(2));
                    using var gp = Theme.RoundedRect(pr, Theme.S(8));
                    using var pb = new SolidBrush(Theme.TEAL_BG);
                    g.FillPath(pb, gp);
                }
                string text = e.RowIndex < 0 ? XlsxWriter.ColumnName(e.ColumnIndex) : (e.RowIndex + 1).ToString();
                TextRenderer.DrawText(g, text, Theme.FontLabel(9f, active ? FontStyle.Bold : FontStyle.Regular), e.CellBounds,
                    active ? Theme.TEAL : Theme.MUTED, TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding);
                if (e.RowIndex < 0)
                    using (var lp = new Pen(Theme.LINE))   // batas kolom: garis pendek di tengah
                        g.DrawLine(lp, e.CellBounds.Right - 1, e.CellBounds.Top + e.CellBounds.Height * 3 / 10, e.CellBounds.Right - 1, e.CellBounds.Top + e.CellBounds.Height * 7 / 10);
                e.Handled = true;
                return;
            }
            if (MergeAt(e.RowIndex, e.ColumnIndex) is { } merge) { PaintMergedPart(e, merge, cur); return; }
            if (cur == null || cur.RowIndex != e.RowIndex || cur.ColumnIndex != e.ColumnIndex) return;
            e.Paint(e.CellBounds, DataGridViewPaintParts.All & ~DataGridViewPaintParts.Focus);
            g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
            var box = new Rectangle(e.CellBounds.X, e.CellBounds.Y, e.CellBounds.Width - 2, e.CellBounds.Height - 2);
            using (var gp = Theme.RoundedRect(box, Theme.S(3)))
            using (var p = new Pen(Theme.TEAL, Math.Max(2f, 2f * Theme.Scale))) g.DrawPath(p, gp);
            float hr = Theme.S(4);
            using (var fill = new SolidBrush(Theme.TEAL)) g.FillEllipse(fill, box.Right - hr, box.Bottom - hr, hr * 2, hr * 2);
            using (var hole = new SolidBrush(Theme.SURFACE)) g.FillEllipse(hole, box.Right - hr * 0.45f, box.Bottom - hr * 0.45f, hr * 0.9f, hr * 0.9f);
            e.Handled = true;
        }

        /// <summary>Pastikan sel ada di model; mengetik di sel kosong di luar data memperluas lembar (seperti Excel).</summary>
        private void EnsureCell(int r, int c)
        {
            if (c >= _numCols && c < MaxColumns) _numCols = c + 1;
            while (_matrix.Count <= r)
                _matrix.Add(Enumerable.Range(0, _numCols).Select(_ => new SheetCell("")).ToList());
            while (_matrix[r].Count <= c)
                _matrix[r].Add(new SheetCell(""));
        }

        private void SyncFormulaBar()
        {
            _updatingUi = true;
            _formulaEt.Text = _activeRow < _matrix.Count && _activeCol < _matrix[_activeRow].Count ? EditText(_matrix[_activeRow][_activeCol]) : "";
            _activeCellPill.Text = $"{XlsxWriter.ColumnName(_activeCol)}{_activeRow + 1}";
            _updatingUi = false;
            RefreshRibbon();
        }

        // ================= PITA ALAT (gaya Microsoft Excel) =================

        private OfficeRibbon _ribbon = null!;
        private OfficeButton? _boldTool, _italicTool, _underlineTool, _strikeTool, _fillTool, _mergeTool, _gridTool, _showAllTool;
        private OfficeButton[]? _alignTools;
        private readonly ToolTip _ribbonTips = new();
        private static readonly string[] RibbonTabNames = { "Beranda", "Sisipkan", "Rumus", "Tampilan" };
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
                    page.Group("Papan Klip")
                        .Large(Tool("paste", "Tempel", "Tempel (Ctrl+V)", PasteAtActive, OfficeButtonKind.Large))
                        .Stack(Tool("cut", "Potong", "Potong (Ctrl+X)", () => CopySelection(cut: true)),
                               Tool("copy", "Salin", "Salin (Ctrl+C)", () => CopySelection()));
                    _boldTool = IconTool("bold", "Tebal (Ctrl+B)", ToggleBoldSelection);
                    _italicTool = IconTool("italic", "Miring (Ctrl+I)", ToggleItalicSelection);
                    _underlineTool = IconTool("underline", "Garis bawah (Ctrl+U)", ToggleUnderlineSelection);
                    _strikeTool = IconTool("strike", "Coret (Ctrl+5)", ToggleStrikeSelection);
                    _fillTool = IconTool("fill", "Warna isi sel", () => ShowFillMenu(_fillTool!), menu: true);
                    _fillTool.Swatch = Color.White;
                    page.Group("Font").Rows(
                        new Control[] { _boldTool, _italicTool, _underlineTool, _strikeTool },
                        new Control[] { _fillTool, IconTool("format_clear", "Hapus format (tebal, miring & warna isi)", ClearFormatSelection) });
                    _alignTools = new[]
                    {
                        IconTool("align_left", "Rata kiri (Ctrl+L)", () => SetAlignSelection(HAlign.LEFT)),
                        IconTool("align_center", "Rata tengah (Ctrl+E)", () => SetAlignSelection(HAlign.CENTER)),
                        IconTool("align_right", "Rata kanan (Ctrl+R)", () => SetAlignSelection(HAlign.RIGHT)),
                    };
                    _mergeTool = Tool("merge", "Gabung & Tengahkan", "Gabung & tengahkan sel terpilih, atau pisahkan sel gabungan (seret / Shift+klik untuk memilih)", () => ToggleMerge(SelRange()));
                    page.Group("Perataan").Rows(_alignTools, new Control[] { _mergeTool });
                    page.Group("Sel")
                        .Large(Tool("row_add", "Sisipkan", "Sisipkan baris atau kolom", () => ShowInsertMenu(), OfficeButtonKind.Large, menu: true))
                        .Large(Tool("row_del", "Hapus", "Hapus baris atau kolom terakhir", () => ShowDeleteMenu(), OfficeButtonKind.Large, menu: true))
                        .Large(Tool("col_width", "Format", "Lebar kolom, pas otomatis, tampilkan kolom", () => ShowFormatMenu(), OfficeButtonKind.Large, menu: true));
                    var edit = page.Group("Pengeditan");
                    if (AppStorage.Config.SheetAutoSum) edit.Large(Tool("sum", "Jumlah\notomatis", "Jumlah otomatis: SUM angka di atas sel aktif", AutoSumActive, OfficeButtonKind.Large));
                    edit.Large(Tool("trash", "Bersihkan", "Hapus isi sel terpilih (Delete)", ClearContentsSelection, OfficeButtonKind.Large));
                    break;
                case 1:   // Sisipkan
                    page.Group("Baris & Kolom")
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
                    page.Group("Pustaka Fungsi")
                        .Large(Tool("sum", "Jumlah\notomatis", "Jumlah otomatis: SUM angka di atas sel aktif", AutoSumActive, OfficeButtonKind.Large))
                        .Large(Tool("fx", "Sisipkan\nFungsi", "Sisipkan fungsi ke sel aktif", () => ShowFunctionMenu(FunctionGroups.SelectMany(g => g.Fns).ToArray()), OfficeButtonKind.Large, menu: true))
                        .Stack(FunctionGroups.Take(3).Select(g => (Control)Tool(null, g.Name, "Fungsi " + g.Name.ToLowerInvariant(), () => ShowFunctionMenu(g.Fns), menu: true)).ToArray())
                        .Stack(FunctionGroups.Skip(3).Select(g => (Control)Tool(null, g.Name, "Fungsi " + g.Name.ToLowerInvariant(), () => ShowFunctionMenu(g.Fns), menu: true)).ToArray());
                    break;
                default:  // Tampilan
                    page.Group("Tampilan Buku Kerja")
                        .Large(Tool("sheet", "Normal", "Tampilan lembar (grid)", () => SetDocMode(false), OfficeButtonKind.Large))
                        .Large(Tool("doc", "Mode\nDokumen", "Pratinjau halaman A4 seperti hasil cetak", () => SetDocMode(true), OfficeButtonKind.Large));
                    _gridTool = Tool("grid", "Garis kisi", "Tampilkan / sembunyikan garis kisi (juga di halaman cetak)", ToggleGridlines);
                    page.Group("Tampilkan").Stack(_gridTool);
                    _showAllTool = Tool("col_add", "Tampilkan semua", "Tampilkan kolom yang disembunyikan", ShowAllColumns);
                    page.Group("Kolom").Stack(
                        Tool("col_width", "Lebar kolom…", "Atur lebar kolom terpilih (satuan karakter Excel)", AskColumnWidth),
                        Tool("autofit", "Pas otomatis", "Sesuaikan lebar kolom terpilih dengan isinya (atau klik dua kali garis batas judul kolom)", AutoFitSelection),
                        _showAllTool);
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
            m.Items.Add("Cetak…", DepupIcons.Render("print", Theme.S(18), Theme.TEXT), (s, e) => PrintSheet());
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

        /// <summary>Tombol pita mengikuti sel aktif: tebal, perataan, warna isi, gabungan, garis kisi.</summary>
        private void RefreshRibbon()
        {
            if (_gridTool != null) _gridTool.Checked = _currentGridlines;
            if (_showAllTool != null) _showAllTool.Enabled = _colW.Values.Any(w => w <= 0f);
            var cell = _activeRow < _matrix.Count && _activeCol < _matrix[_activeRow].Count ? _matrix[_activeRow][_activeCol] : null;
            if (_boldTool != null) _boldTool.Checked = cell?.IsBold == true;
            if (_italicTool != null) _italicTool.Checked = cell?.IsItalic == true;
            if (_underlineTool != null) _underlineTool.Checked = cell?.IsUnderline == true;
            if (_strikeTool != null) _strikeTool.Checked = cell?.IsStrike == true;
            if (_alignTools != null)
                for (int i = 0; i < 3; i++) _alignTools[i].Checked = cell?.Align == HAlign.LEFT + i;
            if (_fillTool != null) _fillTool.Swatch = cell?.BgColor ?? Color.White;
            if (_mergeTool != null) _mergeTool.Checked = MergeAt(_activeRow, _activeCol) != null;
        }

        // ================= PAPAN KLIP (salin / potong / tempel rentang, seperti Excel) =================

        /// <summary>Isi yang terakhir disalin dari lembar ini: sel lengkap (gaya + rumus) dan teksnya di clipboard.</summary>
        private (int Top, int Left, List<List<SheetCell>> Cells, string Text)? _clip;

        internal void CopySelection(bool cut = false)
        {
            if (_docMode || !_grid.EndEdit()) return;
            var rg = SelRange();
            var cells = new List<List<SheetCell>>();
            var sb = new StringBuilder();
            for (int r = rg.Top; r <= rg.Bottom; r++)
            {
                var row = new List<SheetCell>();
                for (int c = rg.Left; c <= rg.Right; c++)
                {
                    var cell = r < _matrix.Count && c < _matrix[r].Count ? _matrix[r][c].Clone() : new SheetCell("");
                    row.Add(cell);
                    if (c > rg.Left) sb.Append('\t');
                    sb.Append(DisplayValue(r, c).Replace("\t", " ").Replace("\r", " ").Replace("\n", " "));
                }
                cells.Add(row);
                sb.Append("\r\n");
            }
            string text = sb.ToString();
            try { Clipboard.SetText(text.Length > 0 ? text : " "); } catch { }
            _clip = (rg.Top, rg.Left, cells, text);
            if (cut) ClearContentsSelection();
            Theme.Toast(this, cut ? "Dipotong — pilih sel tujuan lalu Ctrl+V" : $"{rg.Bottom - rg.Top + 1} × {rg.Right - rg.Left + 1} sel disalin");
        }

        internal void PasteAtActive()
        {
            if (_docMode || !_grid.EndEdit()) return;
            string? text = null;
            try { if (Clipboard.ContainsText()) text = Clipboard.GetText(); } catch { }
            int r0 = _activeRow, c0 = _activeCol;
            // salinan dari lembar ini: gaya ikut, rumus digeser seperti Excel (referensi relatif)
            if (_clip is { } clip && (text == null || text == clip.Text))
            {
                int dr = r0 - clip.Top, dc = c0 - clip.Left;
                Edit(() =>
                {
                    for (int i = 0; i < clip.Cells.Count; i++)
                        for (int j = 0; j < clip.Cells[i].Count; j++)
                        {
                            EnsureCell(r0 + i, c0 + j);
                            var src = clip.Cells[i][j].Clone();
                            src.ValStr = ShiftFormula(src.ValStr, dr, dc);
                            if (src.KeptFormula is { } kf) src.KeptFormula = FormulaRefs.Shift("=" + kf, dr, dc)[1..];
                            _matrix[r0 + i][c0 + j] = src;
                        }
                });
                return;
            }
            if (string.IsNullOrEmpty(text)) { Theme.Toast(this, "Clipboard kosong"); return; }
            var lines = text.Replace("\r\n", "\n").TrimEnd('\n').Split('\n');
            if (lines.Length * lines.Max(l => l.Split('\t').Length) > 200_000) { Theme.Toast(this, "Data terlalu besar untuk ditempel"); return; }
            Edit(() =>
            {
                for (int i = 0; i < lines.Length; i++)
                {
                    var vals = lines[i].Split('\t');
                    for (int j = 0; j < vals.Length && c0 + j < MaxColumns; j++)
                    {
                        EnsureCell(r0 + i, c0 + j);
                        _matrix[r0 + i][c0 + j].ValStr = vals[j];
                    }
                }
            });
        }

        /// <summary>Geser referensi sel relatif dalam rumus (A1 → B2 untuk dr=1, dc=1); referensi $ tetap.</summary>
        internal static string ShiftFormula(string raw, int dr, int dc) => FormulaRefs.Shift(raw, dr, dc);

        /// <summary>Teks yang disunting (bilah rumus / sel): rumus asal Excel ditampilkan sebagai rumus, bukan nilai tersimpannya.</summary>
        private static string EditText(SheetCell c) => c.KeptFormula is { } f ? "=" + f : c.ValStr;

        /// <summary>Sel aktif berisi rumus asal Excel yang tidak dihitung editor ini: dijelaskan di bilah status.</summary>
        private string? KeptHint() =>
            _activeRow < _matrix.Count && _activeCol < _matrix[_activeRow].Count && _matrix[_activeRow][_activeCol].KeptFormula != null
                ? "Rumus Excel dipertahankan · yang tampak = hasil tersimpan, dihitung ulang saat dibuka di Excel"
                : null;

        /// <summary>Statistik pilihan di bilah status (Rata-rata · Hitungan · Jumlah), seperti Excel.</summary>
        private void UpdateSelectionStats()
        {
            if (_docMode || _modeHint == null) return;
            int n = _grid.GetCellCount(DataGridViewElementStates.Selected);
            if (n < 2 || n > 50_000) { _modeHint.Text = KeptHint() ?? "Siap"; return; }
            int count = 0, nums = 0;
            double sum = 0;
            foreach (DataGridViewCell c in _grid.SelectedCells)
            {
                int r = c.RowIndex, k = c.ColumnIndex;
                if (r >= _matrix.Count || k >= _matrix[r].Count || _matrix[r][k].ValStr.Length == 0) continue;
                count++;
                if (CellNumber(r, k) is double d && !double.IsNaN(d) && !double.IsInfinity(d)) { nums++; sum += d; }
            }
            _modeHint.Text = nums > 0
                ? $"Rata-rata: {(sum / nums).ToString("#,0.##", _idCulture)}     Hitungan: {count}     Jumlah: {sum.ToString("#,0.##", _idCulture)}"
                : count > 0 ? $"Hitungan: {count}" : "Siap";
        }

        /// <summary>Ubah lembar dengan satu langkah urungkan, lalu gambar ulang.</summary>
        private void Edit(Action change)
        {
            if (!_grid.EndEdit()) return;
            PushUndo();
            change();
            MarkDirty();
            RenderGrid();
        }

        private IEnumerable<(int Row, int Col)> SelCells()
        {
            var rg = SelRange();
            for (int r = rg.Top; r <= rg.Bottom && r < Math.Max(_matrix.Count, _grid.RowCount); r++)
                for (int c = rg.Left; c <= rg.Right && c < Math.Max(_numCols, _grid.ColumnCount); c++) yield return (r, c);
        }

        internal void ToggleBoldSelection() => ToggleStyleSelection(c => c.IsBold, (c, v) => c.IsBold = v);
        internal void ToggleItalicSelection() => ToggleStyleSelection(c => c.IsItalic, (c, v) => c.IsItalic = v);
        internal void ToggleUnderlineSelection() => ToggleStyleSelection(c => c.IsUnderline, (c, v) => c.IsUnderline = v);
        internal void ToggleStrikeSelection() => ToggleStyleSelection(c => c.IsStrike, (c, v) => c.IsStrike = v);

        /// <summary>Android toggleStyle: nilai baru = kebalikan sel aktif, berlaku ke seluruh pilihan.</summary>
        private void ToggleStyleSelection(Func<SheetCell, bool> get, Action<SheetCell, bool> set)
        {
            EnsureCell(_activeRow, _activeCol);
            bool on = !get(_matrix[_activeRow][_activeCol]);
            Edit(() => { foreach (var (r, c) in SelCells().ToList()) { EnsureCell(r, c); set(_matrix[r][c], on); } });
        }

        /// <summary>Android setAlign: perataan yang sama ditekan lagi → kembali otomatis.</summary>
        internal void SetAlignSelection(int align)
        {
            EnsureCell(_activeRow, _activeCol);
            int v = _matrix[_activeRow][_activeCol].Align == align ? HAlign.AUTO : align;
            Edit(() => { foreach (var (r, c) in SelCells().ToList()) { EnsureCell(r, c); _matrix[r][c].Align = v; } });
        }

        /// <summary>Perataan tampil: pilihan sel, atau otomatis (angka kanan, teks kiri) seperti Android.</summary>
        private DataGridViewContentAlignment AlignOf(SheetCell cell, int r, int c) => cell.Align switch
        {
            HAlign.LEFT => DataGridViewContentAlignment.MiddleLeft,
            HAlign.CENTER => DataGridViewContentAlignment.MiddleCenter,
            HAlign.RIGHT => DataGridViewContentAlignment.MiddleRight,
            _ => cell.ValStr.Length > 0 && CellResult(r, c) is double ? DataGridViewContentAlignment.MiddleRight : DataGridViewContentAlignment.MiddleLeft
        };

        internal void FillSelection(Color color) =>
            Edit(() => { foreach (var (r, c) in SelCells().ToList()) { EnsureCell(r, c); _matrix[r][c].BgColor = color; } });

        private void ShowFillMenu(Control anchor)
        {
            var menu = new ContextMenuStrip();
            Bitmap Sw(Color c)
            {
                int z = Theme.S(16);
                var b = new Bitmap(z, z);
                using var g = Graphics.FromImage(b);
                g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
                using (var br = new SolidBrush(c)) g.FillEllipse(br, 1, 1, z - 3, z - 3);
                using (var p = new Pen(Theme.LINE)) g.DrawEllipse(p, 1, 1, z - 3, z - 3);
                return b;
            }
            menu.Items.Add("Tanpa isi (putih)", Sw(Color.White), (s, e) => FillSelection(Color.White));
            menu.Items.Add("Abu-abu (judul kolom)", Sw(Theme.SHEET_HEAD), (s, e) => FillSelection(Theme.SHEET_HEAD));
            menu.Items.Add("Biru (baris total)", Sw(Theme.SHEET_TOTAL), (s, e) => FillSelection(Theme.SHEET_TOTAL));
            menu.Closed += (s, e) => BeginInvoke(new Action(menu.Dispose));
            menu.Show(anchor, new Point(0, anchor.Height + Theme.S(4)));
        }

        internal void ClearFormatSelection() =>
            Edit(() => { foreach (var (r, c) in SelCells().ToList()) { EnsureCell(r, c); _matrix[r][c].ClearStyle(); } });

        internal void ClearContentsSelection() =>
            Edit(() => { foreach (var (r, c) in SelCells().ToList()) { EnsureCell(r, c); _matrix[r][c].ValStr = ""; } });

        private void AddRow() => Edit(() =>
        {
            _matrix.Add(Enumerable.Range(0, _numCols).Select(_ => new SheetCell("")).ToList());
            _activeRow = _matrix.Count - 1;
        });

        private void RemoveLastRow()
        {
            if (_matrix.Count <= 1) return;
            Edit(() =>
            {
                _matrix.RemoveAt(_matrix.Count - 1);
                _activeRow = Math.Clamp(_activeRow, 0, _matrix.Count - 1);
            });
        }

        private void AddColumn()
        {
            if (_numCols >= MaxColumns) return;
            Edit(() =>
            {
                _numCols++;
                for (int r = 0; r < _matrix.Count; r++)
                    while (_matrix[r].Count < _numCols) _matrix[r].Add(new SheetCell("", r == 0));
            });
        }

        private void RemoveLastColumn()
        {
            if (_numCols <= 2) return;
            Edit(() =>
            {
                _numCols--;
                foreach (var row in _matrix)
                    if (row.Count > _numCols) row.RemoveRange(_numCols, row.Count - _numCols);
                _activeCol = Math.Clamp(_activeCol, 0, _numCols - 1);
            });
        }

        private void AutoSumActive()
        {
            if (_activeRow < 2) { Theme.Toast(this, "Pilih sel di bawah baris angka untuk menjumlahkan."); return; }
            string colName = XlsxWriter.ColumnName(_activeCol);
            int endRow = _activeRow;
            Edit(() =>
            {
                EnsureCell(_activeRow, _activeCol);
                _matrix[_activeRow][_activeCol].ValStr = $"=SUM({colName}2:{colName}{endRow})";
                _matrix[_activeRow][_activeCol].IsBold = true;
            });
        }

        private void ToggleGridlines()
        {
            _currentGridlines = !_currentGridlines;
            AppStorage.Config.SheetShowGridlines = _currentGridlines;
            AppStorage.SaveConfig();
            RenderGrid();
            RefreshRibbon();
        }

        // ================= SEL GABUNGAN & LEBAR KOLOM =================

        private bool _multiSel;
        private static Color TintTeal(Color bg) => Theme.Mix(bg, Theme.TEAL, 0.22);

        internal IReadOnlyList<CellRange> Merges => _merges;
        internal float ColumnWidthDp(int c) => ColDp(c);

        private float ColDp(int c) => _colW.TryGetValue(c, out float w) ? w : SheetUnits.DEFAULT_COL_W;
        private void SetColDp(int c, float dp)
        {
            dp = Math.Clamp(dp, 0f, 1200f);
            if (Math.Abs(dp - SheetUnits.DEFAULT_COL_W) < 0.01f) _colW.Remove(c); else _colW[c] = dp;
        }
        private static int DpToPx(float dp) => Math.Max(2, (int)Math.Round(dp * SheetUnits.PX_PER_DP * Theme.Scale));
        private static float PxToDp(int px) => px / (SheetUnits.PX_PER_DP * Theme.Scale);

        internal CellRange? MergeAt(int r, int c)
        {
            foreach (var m in _merges) if (m.Contains(r, c)) return m;
            return null;
        }

        /// <summary>Rentang terpilih (kotak pembatas sel terpilih), diperluas agar sel gabungan yang tersentuh ikut utuh.</summary>
        internal CellRange SelRange()
        {
            int top = _activeRow, left = _activeCol, bottom = _activeRow, right = _activeCol;
            if (_grid.SelectedCells.Count > 0)
            {
                top = left = int.MaxValue; bottom = right = -1;
                foreach (DataGridViewCell c in _grid.SelectedCells)
                {
                    top = Math.Min(top, c.RowIndex); bottom = Math.Max(bottom, c.RowIndex);
                    left = Math.Min(left, c.ColumnIndex); right = Math.Max(right, c.ColumnIndex);
                }
            }
            var rg = new CellRange(top, left, bottom, right);
            for (bool grew = true; grew;)
            {
                grew = false;
                foreach (var m in _merges)
                    if (m.Intersects(rg))
                    {
                        var u = CellRange.Of(Math.Min(rg.Top, m.Top), Math.Min(rg.Left, m.Left), Math.Max(rg.Bottom, m.Bottom), Math.Max(rg.Right, m.Right));
                        if (u != rg) { rg = u; grew = true; }
                    }
            }
            return rg;
        }

        /// <summary>
        /// Gabung &amp; tengahkan / pisahkan (Android toggleMerge): rentang yang menyentuh gabungan → dipisahkan; selain itu
        /// digabung, hanya isi sel kiri-atas yang dipertahankan (dengan konfirmasi bila sel lain berisi).
        /// </summary>
        internal void ToggleMerge(CellRange rg, bool askFirst = true)
        {
            if (!_grid.EndEdit()) return;
            var existing = _merges.Where(m => m.Intersects(rg)).ToList();
            if (existing.Count > 0)
            {
                PushUndo();
                _merges.RemoveAll(existing.Contains);
                MarkDirty();
                RenderGrid();
                Theme.Toast(this, "Sel dipisahkan");
                return;
            }
            if (rg.IsSingle) { Theme.Toast(this, "Pilih beberapa sel untuk digabung (seret atau Shift+klik)"); return; }
            for (int r = rg.Top; r <= rg.Bottom; r++) EnsureCell(r, rg.Right);
            int others = 0;
            for (int r = rg.Top; r <= rg.Bottom; r++)
                for (int c = rg.Left; c <= rg.Right; c++)
                    if (!rg.IsAnchor(r, c) && r < _matrix.Count && c < _matrix[r].Count && _matrix[r][c].ValStr.Length > 0) others++;
            if (others > 0 && askFirst && Msg.Show(this,
                    $"Hanya isi sel kiri-atas ({CellRange.A1(rg.Top, rg.Left)}) yang dipertahankan; isi {others} sel lain akan dihapus.",
                    "Gabungkan sel?", MessageBoxButtons.OKCancel, MessageBoxIcon.Question) != DialogResult.OK) return;
            PushUndo();
            EnsureCell(rg.Bottom, rg.Right);
            for (int r = rg.Top; r <= rg.Bottom; r++)
            {
                EnsureCell(r, rg.Right);
                for (int c = rg.Left; c <= rg.Right; c++)
                    if (!rg.IsAnchor(r, c)) _matrix[r][c].ValStr = "";
            }
            _matrix[rg.Top][rg.Left].Align = HAlign.CENTER;   // "Gabung & tengahkan" (Android)
            _merges.Add(rg);
            _activeRow = rg.Top; _activeCol = rg.Left;
            MarkDirty();
            RenderGrid();
        }

        /// <summary>Tujuan saat masuk sel tertutup gabungan: dari sel kiri-atasnya → lewati gabungan searah gerak; lainnya → sel kiri-atas.</summary>
        private (int Row, int Col) SkipCovered(CellRange mg, int fromR, int fromC, int r, int c)
        {
            if (mg.Contains(fromR, fromC))
            {
                if (c > fromC && mg.Right + 1 < _numCols) return (fromR, mg.Right + 1);
                if (c < fromC && mg.Left > 0) return (fromR, mg.Left - 1);
                if (r > fromR && mg.Bottom + 1 < _matrix.Count) return (mg.Bottom + 1, fromC);
                if (r < fromR && mg.Top > 0) return (mg.Top - 1, fromC);
            }
            return (mg.Top, mg.Left);
        }

        /// <summary>Lebar yang pas dengan isi kolom (dp), seperti Android fitColumn: sel gabungan tidak dihitung.</summary>
        internal float FitColumnDp(int c)
        {
            int widest = 0;
            int n = Math.Min(_matrix.Count, 5000);
            for (int r = 0; r < n; r++)
            {
                if (c >= _matrix[r].Count || MergeAt(r, c) != null) continue;
                string t = DisplayValue(r, c);
                if (t.Length == 0) continue;
                var f = Theme.FontBody(10f, _matrix[r][c].FontStyle);
                widest = Math.Max(widest, TextRenderer.MeasureText(t, f, Size.Empty, TextFormatFlags.NoPadding | TextFormatFlags.SingleLine).Width);
            }
            if (widest == 0) return SheetUnits.DEFAULT_COL_W;
            return Math.Clamp((widest + Theme.S(4) * 2 + Theme.S(10)) / (SheetUnits.PX_PER_DP * Theme.Scale), 24f, 1200f);
        }

        internal void SetColumnWidths(IEnumerable<int> cols, float dp)
        {
            PushUndo();
            foreach (int c in cols) SetColDp(c, dp);
            MarkDirty();
            RenderGrid();
        }

        private void AskColumnWidth()
        {
            if (!_grid.EndEdit()) return;
            var rg = SelRange();
            float cur = ColDp(rg.Left) / SheetUnits.DP_PER_CHAR;
            string label = rg.Cols == 1 ? $"kolom {XlsxWriter.ColumnName(rg.Left)}" : $"kolom {XlsxWriter.ColumnName(rg.Left)}–{XlsxWriter.ColumnName(rg.Right)}";
            var text = Ui.AskText(this, "Lebar Kolom", $"Lebar {label} dalam satuan Excel: jumlah karakter (bawaan 8,43).",
                value: cur.ToString("0.##", _idCulture));
            if (text == null) return;
            if (!float.TryParse(text.Trim().Replace(',', '.'), NumberStyles.Float, CultureInfo.InvariantCulture, out float chars) || chars < 0 || chars > 255)
            {
                Theme.Toast(this, "Lebar harus angka 0–255 karakter");
                return;
            }
            SetColumnWidths(Enumerable.Range(rg.Left, rg.Cols), chars * SheetUnits.DP_PER_CHAR);
        }

        private void AutoFitSelection()
        {
            if (!_grid.EndEdit()) return;
            var rg = SelRange();
            if (rg.Cols > 200) { Theme.Toast(this, "Pilih paling banyak 200 kolom"); return; }
            PushUndo();
            for (int c = rg.Left; c <= rg.Right; c++) SetColDp(c, FitColumnDp(c));
            MarkDirty();
            RenderGrid();
        }

        private void ShowAllColumns()
        {
            PushUndo();
            foreach (var k in _colW.Where(kv => kv.Value <= 0f).Select(kv => kv.Key).ToList()) _colW.Remove(k);
            MarkDirty();
            RenderGrid();
        }

        /// <summary>Baris/kolom berkurang: gabungan dipangkas ke batas lembar (yang tinggal satu sel dibuang), lebar kolom di luar batas dibuang.</summary>
        private void TrimLayout()
        {
            int rows = _matrix.Count;
            for (int i = _merges.Count - 1; i >= 0; i--)
            {
                var m = _merges[i];
                var t = new CellRange(m.Top, m.Left, Math.Min(m.Bottom, rows - 1), Math.Min(m.Right, _numCols - 1));
                if (m.Top >= rows || m.Left >= _numCols || t.IsSingle) _merges.RemoveAt(i);
                else _merges[i] = t;
            }
            foreach (var k in _colW.Keys.Where(c => c >= _numCols).ToList()) _colW.Remove(k);
        }

        /// <summary>
        /// Satu bagian (sel) dari area gabungan: seluruh area digambar lalu dipotong ke batas sel ini, sehingga gabungan
        /// yang terpotong gulir tetap utuh. Latar sel kiri-atas, teks di tengah, garis kisi hanya di tepi luar.
        /// </summary>
        private void PaintMergedPart(DataGridViewCellPaintingEventArgs e, CellRange m, DataGridViewCell? cur)
        {
            var g = e.Graphics!;
            int r = e.RowIndex, c = e.ColumnIndex;
            int x0 = e.CellBounds.X, y0 = e.CellBounds.Y;
            for (int k = m.Left; k < c; k++) if (_grid.Columns[k].Visible) x0 -= _grid.Columns[k].Width;
            for (int k = m.Top; k < r; k++) y0 -= _grid.Rows[k].Height;
            int w = 0, h = 0;
            for (int k = m.Left; k <= m.Right && k < _grid.ColumnCount; k++) if (_grid.Columns[k].Visible) w += _grid.Columns[k].Width;
            for (int k = m.Top; k <= m.Bottom && k < _grid.RowCount; k++) h += _grid.Rows[k].Height;
            var area = new Rectangle(x0, y0, w, h);
            var anchor = m.Top < _matrix.Count && m.Left < _matrix[m.Top].Count ? _matrix[m.Top][m.Left] : null;

            var st = g.Save();
            g.SetClip(e.CellBounds, System.Drawing.Drawing2D.CombineMode.Intersect);
            using (var bg = new SolidBrush(anchor?.BgColor ?? Color.White)) g.FillRectangle(bg, area);
            string text = anchor == null ? "" : DisplayValue(m.Top, m.Left);
            if (text.Length > 0)
            {
                var al = AlignOf(anchor!, m.Top, m.Left);
                var hf = al == DataGridViewContentAlignment.MiddleRight ? TextFormatFlags.Right
                    : al == DataGridViewContentAlignment.MiddleCenter ? TextFormatFlags.HorizontalCenter : TextFormatFlags.Left;
                TextRenderer.DrawText(g, text, Theme.FontBody(10f, anchor!.FontStyle),
                    Rectangle.Inflate(area, -Theme.S(4), 0), Theme.PAPER_INK,
                    hf | TextFormatFlags.VerticalCenter | TextFormatFlags.WordBreak | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix);
            }
            if (_currentGridlines)
                using (var gp = new Pen(_grid.GridColor))
                {
                    g.DrawLine(gp, area.Right - 1, area.Top, area.Right - 1, area.Bottom - 1);
                    g.DrawLine(gp, area.Left, area.Bottom - 1, area.Right - 1, area.Bottom - 1);
                }
            if (cur != null && m.Contains(cur.RowIndex, cur.ColumnIndex))
            {
                g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
                var box = new Rectangle(area.X, area.Y, area.Width - 2, area.Height - 2);
                using (var gp = Theme.RoundedRect(box, Theme.S(3)))
                using (var p = new Pen(Theme.TEAL, Math.Max(2f, 2f * Theme.Scale))) g.DrawPath(p, gp);
                float hr = Theme.S(4);
                using (var fill = new SolidBrush(Theme.TEAL)) g.FillEllipse(fill, box.Right - hr, box.Bottom - hr, hr * 2, hr * 2);
                using (var hole = new SolidBrush(Theme.SURFACE)) g.FillEllipse(hole, box.Right - hr * 0.45f, box.Bottom - hr * 0.45f, hr * 0.9f, hr * 0.9f);
            }
            else if (e.State.HasFlag(DataGridViewElementStates.Selected))
                using (var sel = new SolidBrush(Color.FromArgb(40, Theme.TEAL))) g.FillRectangle(sel, area);
            g.Restore(st);
            e.Handled = true;
        }

        /// <summary>Kolom yang ditampilkan: data + kolom kosong secukupnya agar grid memenuhi jendela (seperti Excel).</summary>
        private int ViewColumns()
        {
            int avail = Math.Max(_grid.ClientSize.Width, Theme.S(900)) - _grid.RowHeadersWidth;
            int n = 0, x = 0;
            for (; n < _numCols; n++) x += ColDp(n) > 0 ? DpToPx(ColDp(n)) : 0;
            while (x < avail + DpToPx(SheetUnits.DEFAULT_COL_W) && n < MaxColumns) { x += DpToPx(ColDp(n)); n++; }
            return Math.Min(MaxColumns, Math.Max(n, Math.Max(_numCols, 26)));
        }

        /// <summary>Baris yang ditampilkan: data + baris kosong untuk melanjutkan mengetik.</summary>
        private int ViewRows()
        {
            int fill = Math.Max(_grid.ClientSize.Height, Theme.S(900)) / Math.Max(1, _grid.RowTemplate.Height) + 2;
            return Math.Max(_matrix.Count + 50, Math.Max(100, fill));
        }

        private void RenderGrid()
        {
            _updatingUi = true;
            TrimLayout();
            _grid.SuspendLayout();
            _grid.CellBorderStyle = _currentGridlines ? DataGridViewCellBorderStyle.Single : DataGridViewCellBorderStyle.None;
            int viewCols = ViewColumns();
            while (_grid.Columns.Count > viewCols)
                _grid.Columns.RemoveAt(_grid.Columns.Count - 1);
            for (int c = _grid.Columns.Count; c < viewCols; c++)
            {
                var col = new DataGridViewTextBoxColumn
                {
                    HeaderText = XlsxWriter.ColumnName(c),
                    MinimumWidth = 2,
                    SortMode = DataGridViewColumnSortMode.NotSortable
                };
                _grid.Columns.Add(col);
            }
            // lebar kolom dari model (dp Android → px layar); 0 = kolom disembunyikan
            _grid.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.None;
            for (int c = 0; c < viewCols; c++)
            {
                float dp = ColDp(c);
                var col = _grid.Columns[c];
                bool show = dp > 0f;
                if (col.Visible != show && !(show == false && _grid.CurrentCell?.ColumnIndex == c)) col.Visible = show;
                if (show) { int px = DpToPx(dp); if (col.Width != px) col.Width = px; }
            }
            _grid.RowCount = ViewRows();
            if (_activeRow < _grid.Rows.Count && _activeCol < _grid.Columns.Count)
                _grid.CurrentCell = _grid.Rows[_activeRow].Cells[_activeCol];
            _grid.ResumeLayout(true);
            RefreshDocIfShown();
            _updatingUi = false;
            SyncFormulaBar();
            _grid.Invalidate();
        }

        // ================= EVALUATOR RUMUS (Core/SheetFormula.cs = SheetFormula.kt Android) =================

        // Mesin rumus = port SheetFormula.kt Android (Core/SheetFormula.cs): ~50 fungsi Excel, teks, logika, galat Excel.
        private FormulaEngine? _engine;
        private int _engineGeneration = -1, _engineRows = -1, _engineCols = -1;
        private string? _engineCurrency;

        /// <summary>Isi satu lembar untuk mesin rumus (lembar aktif, atau lembar lain saat buku kerja disimpan).</summary>
        private sealed class MatrixSource(List<List<SheetCell>> m, Func<int> cols, Func<string, double?> number) : FormulaEngine.ISource
        {
            public string? Raw(int r, int c)
            {
                if (r < 0 || r >= m.Count || c < 0 || c >= m[r].Count) return null;
                string raw = m[r][c].ValStr;
                return raw.TrimStart().StartsWith('=') ? raw.Trim() : raw;
            }
            public int RowCount() => m.Count;
            public int ColCount() => cols();
            public double? Number(string text) => number(text);
        }

        /// <summary>Mesin rumus dengan cache yang dibuang setiap isi, ukuran lembar, atau simbol mata uang berubah.</summary>
        private FormulaEngine Engine
        {
            get
            {
                _engine ??= new FormulaEngine(new MatrixSource(_matrix, () => _numCols, ParseNumber));
                if (_engineGeneration != SheetCell.Generation || _engineRows != _matrix.Count || _engineCols != _numCols || _engineCurrency != _currentCurrency)
                {
                    _engine.Clear();
                    _engineGeneration = SheetCell.Generation; _engineRows = _matrix.Count; _engineCols = _numCols; _engineCurrency = _currentCurrency;
                }
                return _engine;
            }
        }

        /// <summary>Nilai sel: double, string, bool, <see cref="FormulaEngine.FErr"/>, atau null.</summary>
        private object? CellResult(int r, int c) =>
            r < 0 || r >= _matrix.Count || c < 0 || c >= _matrix[r].Count ? null : Engine.Value(r, c);

        private double? CellNumber(int r, int c) => CellResult(r, c) as double?;

        /// <summary>Angka dari teks sel: aturan yang sama dengan penulis .xlsx (<see cref="SheetNumber.Parse"/>) + simbol mata uang pilihan.</summary>
        private double? ParseNumber(string raw) => SheetNumber.Parse(raw, _currentCurrency);

        private string DisplayValue(int r, int c) => DisplayOf(_matrix, Engine, r, c);

        /// <summary>Teks tampilan sel: isi apa adanya, atau hasil rumus berformat id-ID (seperti Android).</summary>
        private string DisplayOf(List<List<SheetCell>> m, FormulaEngine engine, int r, int c)
        {
            if (r < 0 || r >= m.Count || c < 0 || c >= m[r].Count) return "";
            string raw = m[r][c].ValStr;
            if (!raw.TrimStart().StartsWith("=")) return raw;
            return engine.Value(r, c) switch
            {
                null => "",
                double d when double.IsNaN(d) || double.IsInfinity(d) => "#NUM!",
                double d => d.ToString("#,0.######", _idCulture),   // Android: NumberFormat id-ID, maks. 6 desimal
                bool b => b ? "TRUE" : "FALSE",
                var v => v.ToString() ?? ""
            };
        }

        /// <summary>Menu "Opsi lain" di kapsul bilah atas (Android: Templat, Pengaturan, Bacakan, Cetak).</summary>
        private void ShowMoreMenu(Control anchor)
        {
            var menu = new ContextMenuStrip();
            var tpl = new ToolStripMenuItem("Templat", DepupIcons.Render("sheet", Theme.S(18), Theme.TEXT));
            AddTemplateItems(tpl.DropDownItems);
            menu.Items.Add(tpl);
            menu.Items.Add(_docMode ? "Kembali ke mode lembar" : "Mode dokumen (pratinjau halaman)", DepupIcons.Render(_docMode ? "sheet" : "doc", Theme.S(18), Theme.TEXT),
                (s, e) => SetDocMode(!_docMode));
            if (_colW.Values.Any(w => w <= 0f))
                menu.Items.Add("Tampilkan semua kolom", DepupIcons.Render("sheet", Theme.S(18), Theme.TEXT), (s, e) => ShowAllColumns());
            menu.Items.Add("Pengaturan spreadsheet", DepupIcons.Render("tune", Theme.S(18), Theme.TEXT), (s, e) => ShowExcelSettingsDialog());
            menu.Items.Add(new ToolStripSeparator());
            menu.Items.Add("Bacakan isi tabel", DepupIcons.Render("volume", Theme.S(18), Theme.TEXT),
                (s, e) => VoiceReaderManager.ShowVoiceReaderDialog(this, SheetTitle(), GetReadableGridText()));
            menu.Items.Add("Cetak spreadsheet", DepupIcons.Render("print", Theme.S(18), Theme.TEXT), (s, e) => PrintSheet());
            menu.Closed += (s, e) => BeginInvoke(new Action(menu.Dispose));
            menu.Show(anchor, new Point(anchor.Width - menu.PreferredSize.Width, anchor.Height + Theme.S(4)));
        }

        private void AddTemplateItems(ToolStripItemCollection items)
        {
            void ReplaceTemplate(Action initialize)
            {
                _grid.EndEdit();
                if (_dirty && Msg.Show(this, "Ganti lembar kerja dan buang perubahan yang belum disimpan?",
                    "Templat spreadsheet", MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes) return;
                PushUndo();
                initialize();
                _activeRow = _activeCol = 0;
                MarkDirty();
                RenderGrid();
            }
            items.Add("Laporan Keuangan & Sales", null, (s, e) => ReplaceTemplate(SeedDefaultMatrix));
            items.Add("Invoice / Tagihan", null, (s, e) => ReplaceTemplate(LoadInvoiceTemplate));
            items.Add("Presensi & Daftar Hadir", null, (s, e) => ReplaceTemplate(LoadPresensiTemplate));
            items.Add("Kosongkan Tabel", null, (s, e) => ReplaceTemplate(() =>
            {
                ResetLayout();
                _matrix.Clear();
                _numCols = 4;
                for (int r = 0; r < 8; r++) _matrix.Add(Enumerable.Range(0, _numCols).Select(_ => new SheetCell("")).ToList());
            }));
        }

        private void ShowExcelSettingsDialog()
        {
            using var dlg = new Form
            {
                Text = "Pengaturan Excel & CSV",
                Size = new Size(400, 250),
                StartPosition = FormStartPosition.CenterParent,
                FormBorderStyle = FormBorderStyle.FixedDialog,
                MaximizeBox = false,
                MinimizeBox = false,
                BackColor = Theme.SURFACE
            };

            var lblCurr = new Label { Text = "Simbol mata uang:", Font = Theme.FontLabel(10f), Location = new Point(20, 24), AutoSize = true };
            var cmbCurr = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Location = new Point(175, 22), Width = 185, Font = Theme.FontBody(10f) };
            cmbCurr.Items.AddRange(new object[] { "Rp", "$", "€" });
            cmbCurr.SelectedItem = _currentCurrency;

            var chkGrid = new CheckBox
            {
                Text = "Tampilkan garis kisi tabel",
                Checked = _currentGridlines,
                Font = Theme.FontLabel(10f),
                Location = new Point(20, 74),
                AutoSize = true
            };

            var btnSave = Theme.CreateButton("Terapkan", true, Theme.TEAL, 38, 340);
            btnSave.Location = new Point(20, 136);
            btnSave.Click += (s, e) =>
            {
                _currentCurrency = cmbCurr.SelectedItem?.ToString() ?? "Rp";
                _currentGridlines = chkGrid.Checked;
                AppStorage.Config.SheetCurrencySymbol = _currentCurrency;
                AppStorage.Config.SheetShowGridlines = _currentGridlines;
                AppStorage.SaveConfig();
                RenderGrid();
                _ribbon.InvalidateOtherPages(); _ribbon.Rebuild();   // AutoSum di tab Beranda ikut pengaturan
                dlg.Close();
            };

            dlg.Controls.AddRange(new Control[] { lblCurr, cmbCurr, chkGrid, btnSave });
            Theme.ScaleRawDialog(dlg);
            dlg.ShowDialog(this);
        }

        private List<List<string>> GetExportRows() => ExportRows(_matrix, _numCols, Engine);

        private List<List<string>> ExportRows(List<List<SheetCell>> m, int cols, FormulaEngine engine)
        {
            var rows = new List<List<string>>(m.Count);
            for (int r = 0; r < m.Count; r++)
            {
                var row = new List<string>(cols);
                for (int c = 0; c < cols; c++)
                    row.Add(DisplayOf(m, engine, r, c));
                rows.Add(row);
            }
            return rows;
        }

        private string GetReadableGridText()
        {
            var sb = new StringBuilder();
            for (int r = 0; r < _matrix.Count; r++)
            {
                var parts = new List<string>();
                for (int c = 0; c < Math.Min(_numCols, _matrix[r].Count); c++)
                {
                    string val = DisplayValue(r, c);
                    if (!string.IsNullOrWhiteSpace(val))
                        parts.Add($"Kolom {XlsxWriter.ColumnName(c)}: {val}");
                }
                if (parts.Count > 0)
                    sb.Append($"Baris {r + 1}: ").Append(string.Join(", ", parts)).Append('\n');
            }
            return sb.ToString().Trim();
        }

        private Dictionary<(int Row, int Column), (string Expression, object? Value)> GetExportFormulas() => ExportFormulas(_matrix, _numCols, Engine);

        /// <summary>
        /// Rumus per sel untuk .xlsx: rumus DepUp dengan hasil hitungnya, dan rumus asal Excel (<see cref="SheetCell.KeptFormula"/>)
        /// apa adanya dengan nilai tersimpannya. Excel menghitung ulang semuanya saat berkas dibuka.
        /// </summary>
        private Dictionary<(int Row, int Column), (string Expression, object? Value)> ExportFormulas(List<List<SheetCell>> m, int cols, FormulaEngine engine)
        {
            var formulas = new Dictionary<(int Row, int Column), (string Expression, object? Value)>();
            for (int row = 0; row < m.Count; row++)
            {
                for (int column = 0; column < Math.Min(cols, m[row].Count); column++)
                {
                    var cell = m[row][column];
                    if (cell.KeptFormula is { } kept)
                    {
                        string shown = cell.ValStr;
                        object? cached = shown.Length == 0 ? null : SheetNumber.Parse(shown) is double num ? num : (object)shown;
                        formulas.Add((row, column), (kept, cached));
                        continue;
                    }
                    string raw = cell.ValStr.Trim();
                    if (!raw.StartsWith("=") || raw.Length == 1) continue;
                    // nilai tersimpan = hasil terakhir; galat ditulis tanpa nilai agar Excel menghitung ulang
                    object? value = engine.Value(row, column);
                    if (value is FormulaEngine.FErr) value = null;
                    formulas.Add((row, column), (XlsxWriter.ExcelFormula(raw), value));
                }
            }
            return formulas;
        }

        /// <summary>Satu lembar untuk .xlsx: nilai tampilan, rumus + hasil, gaya, lebar kolom, gabungan, tersembunyi.</summary>
        private XlsxWriter.SheetOut ExportPage(int i)
        {
            var (m, cols, merges, colW) = PageView(i);
            var engine = i == _activePage ? Engine : new FormulaEngine(new MatrixSource(m, () => cols, ParseNumber));
            var styleSnap = m.Select(row => row.Select(c => c.Style).ToArray()).ToArray();
            // lebar kolom (karakter Excel; 0 = disembunyikan) + sel gabungan, dibaca Android XlsxBookReader apa adanya
            var widths = Enumerable.Range(0, cols).ToDictionary(c => c, c =>
            {
                float dp = colW.TryGetValue(c, out float w) ? w : SheetUnits.DEFAULT_COL_W;
                return dp <= 0f ? 0f : dp / SheetUnits.DP_PER_CHAR;
            });
            return new XlsxWriter.SheetOut(_pages[i].Name, ExportRows(m, cols, engine))
            {
                ColumnCount = cols,
                Formulas = ExportFormulas(m, cols, engine),
                ColWidths = widths,
                Merges = new List<CellRange>(merges),
                // gaya per sel (tebal/miring/garis bawah/coret/perataan/isi) seperti styleOf Android
                StyleOf = (r, c) => r < styleSnap.Length && c < styleSnap[r].Length ? styleSnap[r][c] : null,
                Hidden = _pages[i].Hidden
            };
        }

        // ================= SIMPAN =================

        private enum SaveRoute { Cancel, Copy, Proceed }

        /// <summary>Nama buku kerja di bilah judul: nama berkas, atau nama templat untuk buku kerja baru.</summary>
        private string DocName =>
            _savePath != null ? Path.GetFileName(_savePath)
            : _sourceFilePath != null ? Path.GetFileName(_sourceFilePath)
            : _newName;

        internal bool IsDirty => _dirty;
        internal string? SavePath => _savePath;
        internal IReadOnlyList<string> LossyItems => _lossy;

        private void MarkDirty()
        {
            _recover?.Changed();
            if (_dirty) return;
            _dirty = true;
            UpdateTitle();
        }

        private void UpdateTitle()
        {
            if (_titleLbl == null) return;
            _titleLbl.Text = (_dirty ? "● " : "") + DocName;
            Text = DocName + " — Editor Spreadsheet — " + Theme.AppName;
        }

        private static bool IsCsvPath(string path) => Path.GetExtension(path).ToLowerInvariant() is ".csv" or ".txt";

        /// <summary>Hanya .xlsx dan CSV yang ditimpa langsung: .xlsm/.xltx/.xls rusak bila ditulis sebagai .xlsx biasa.</summary>
        private static bool CanSaveInPlace(string path) => Path.GetExtension(path).ToLowerInvariant() is ".xlsx" or ".csv" or ".txt";

        private static bool SamePath(string a, string b)
        {
            try { return string.Equals(Path.GetFullPath(a), Path.GetFullPath(b), StringComparison.OrdinalIgnoreCase); }
            catch (Exception ex) when (ex is ArgumentException or NotSupportedException or PathTooLongException) { return false; }
        }

        /// <summary>Simpan (Ctrl+S): timpa berkas yang sedang disunting; buku kerja baru → Simpan Sebagai. true = tersimpan.</summary>
        internal bool Save()
        {
            if (!_grid.EndEdit()) return false;
            if (_savePath is not { } path) return SaveAs();
            return AskLossyOverwrite(path, offerCopy: true) switch
            {
                SaveRoute.Proceed => SaveTo(path),
                SaveRoute.Copy => SaveAs(asCopy: true),
                _ => false
            };
        }

        /// <summary>Simpan Sebagai (Ctrl+Shift+S): .xlsx berisi semua lembar, atau .csv berisi lembar aktif.</summary>
        internal bool SaveAs(bool asCopy = false, bool forceXlsx = false)
        {
            if (!_grid.EndEdit()) return false;
            string? current = _savePath ?? _sourceFilePath;
            string? dir = null;
            try { if (current != null) dir = Path.GetDirectoryName(Path.GetFullPath(current)); }
            catch (Exception ex) when (ex is ArgumentException or NotSupportedException or PathTooLongException) { }
            bool csv = !forceXlsx && !asCopy && current != null && IsCsvPath(current);
            string baseName = current != null ? Path.GetFileNameWithoutExtension(current) : AppStorage.BaseName(_newName);
            if (asCopy) baseName += " (salinan)";
            using var sfd = new SaveFileDialog
            {
                Title = asCopy ? "Simpan sebagai salinan" : "Simpan buku kerja",
                InitialDirectory = dir != null && Directory.Exists(dir) ? dir : AppStorage.OutDir,
                FileName = baseName + (csv ? ".csv" : ".xlsx"),
                Filter = "Buku Kerja Excel (*.xlsx)|*.xlsx|CSV (*.csv)|*.csv",
                FilterIndex = csv ? 2 : 1,
                DefaultExt = csv ? "csv" : "xlsx",
                AddExtension = true,
                OverwritePrompt = true
            };
            string target;
            while (true)
            {
                if (sfd.ShowDialog(this) != DialogResult.OK) return false;
                target = sfd.FileName;
                if (CanSaveInPlace(target)) break;
                Msg.Show(this, "Simpan sebagai buku kerja Excel (.xlsx) atau CSV (.csv).", "Simpan sebagai", MessageBoxButtons.OK, MessageBoxIcon.Information);
                sfd.FileName = Path.GetFileNameWithoutExtension(target) + ".xlsx";
            }
            // memilih berkas asal di dialog ini juga menimpanya
            if (AskLossyOverwrite(target, offerCopy: false) != SaveRoute.Proceed) return false;
            return SaveTo(target);
        }

        /// <summary>
        /// Berkas asal berisi hal yang belum bisa disunting di sini (grafik, format angka, …): tanya sekali sebelum
        /// menimpanya. Pilihan utama = simpan sebagai salinan, berkas asli tetap utuh.
        /// </summary>
        private SaveRoute AskLossyOverwrite(string path, bool offerCopy)
        {
            if (_lossy.Count == 0 || _overwriteApproved || _sourceFilePath == null || !SamePath(path, _sourceFilePath)) return SaveRoute.Proceed;
            var items = _lossy.Take(8).Select(x => "•  " + x).ToList();
            if (_lossy.Count > 8) items.Add($"•  dan {_lossy.Count - 8} hal lain");
            using var d = new Dlg("Timpa berkas asli?", "", 540);
            d.Label($"“{Path.GetFileName(path)}” berisi hal yang belum bisa disunting di editor ini. Bila berkas ini ditimpa, hal berikut hilang darinya:", false, Theme.TEXT, 0);
            d.Label(string.Join("\n", items), false, Theme.TEXT, 6);
            d.Label(offerCopy ? "Simpan sebagai salinan agar berkas asli tetap utuh." : "Pilih nama lain bila berkas asli ingin dipertahankan.", false, Theme.MUTED, 8);
            var route = SaveRoute.Cancel;
            if (offerCopy) d.Action("Simpan sebagai salinan…", true, () => { route = SaveRoute.Copy; d.Close(); });
            d.Action("Timpa berkas asli", false, () => { route = SaveRoute.Proceed; d.Close(); }, Theme.RED);
            d.Action("Batal", false, d.Close, Theme.TEXT);
            d.ShowDialog(this);
            if (route == SaveRoute.Proceed) _overwriteApproved = true;
            return route;
        }

        /// <summary>CSV hanya berisi teks satu lembar: beri tahu sekali bila ada yang tidak ikut. Copy = simpan sebagai .xlsx.</summary>
        private SaveRoute AskCsvLoss()
        {
            if (_csvApproved) return SaveRoute.Proceed;
            int others = _pages.Count - 1;
            bool formulas = _matrix.Any(r => r.Any(c => c.KeptFormula != null || c.ValStr.TrimStart().StartsWith('=')));
            if (others == 0 && !formulas) return SaveRoute.Proceed;
            var lines = new List<string>();
            if (others > 0) lines.Add($"•  Hanya lembar “{_pages[_activePage].Name}” yang tersimpan; {others} lembar lain tidak ikut.");
            if (formulas) lines.Add("•  Rumus disimpan sebagai hasilnya.");
            lines.Add("•  Format sel, lebar kolom, dan sel gabungan tidak ikut.");
            using var d = new Dlg("Simpan sebagai CSV?", "", 520);
            d.Label("CSV hanya menyimpan teks dari satu lembar:\n\n" + string.Join("\n", lines), false, Theme.TEXT, 0);
            var route = SaveRoute.Cancel;
            d.Action("Simpan sebagai .xlsx…", true, () => { route = SaveRoute.Copy; d.Close(); });
            d.Action("Tetap simpan CSV", false, () => { route = SaveRoute.Proceed; d.Close(); }, Theme.TEXT);
            d.Action("Batal", false, d.Close, Theme.TEXT);
            d.ShowDialog(this);
            if (route == SaveRoute.Proceed) _csvApproved = true;
            return route;
        }

        /// <summary>
        /// Tulis buku kerja ke <paramref name="path"/> lewat berkas sementara di folder yang sama, lalu ganti berkasnya:
        /// bila gagal (mis. berkas sedang dibuka di Excel) berkas lama tetap utuh. .xlsx = semua lembar, CSV = lembar aktif.
        /// </summary>
        internal bool SaveTo(string path)
        {
            if (!_grid.EndEdit()) return false;
            bool csv = IsCsvPath(path);
            if (csv)
            {
                switch (AskCsvLoss())
                {
                    case SaveRoute.Cancel: return false;
                    case SaveRoute.Copy: return SaveAs(forceXlsx: true);
                }
            }
            char sep = _csvSeparator != '\0' ? _csvSeparator
                : AppStorage.Config.SheetCsvSeparator == ";" ? ';' : AppStorage.Config.SheetCsvSeparator == "\t" ? '\t' : ',';
            List<List<string>>? csvRows = null;
            List<XlsxWriter.SheetOut>? book = null;
            try
            {
                Cursor = Cursors.WaitCursor;
                if (csv) csvRows = GetExportRows();
                else book = Enumerable.Range(0, _pages.Count).Select(ExportPage).ToList();
            }
            finally { Cursor = Cursors.Default; }
            int active = _activePage;
            if (!Ui.Busy(this, $"Menyimpan “{Path.GetFileName(path)}”…", _ =>
            {
                string full = Path.GetFullPath(path);
                string temp = Path.Combine(Path.GetDirectoryName(full)!, $"~{Path.GetFileName(full)}.{Guid.NewGuid():N}.tmp");
                try
                {
                    if (csvRows != null) WriteCsv(temp, csvRows, sep);
                    else XlsxWriter.WriteBook(temp, book!, active);
                    ReplaceFile(temp, full);
                }
                finally
                {
                    try { if (File.Exists(temp)) File.Delete(temp); }
                    catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { }
                }
            })) return false;

            _savePath = path;
            if (csv) _csvSeparator = sep;
            _lossy.Clear();               // berkas itu kini hasil editor ini sendiri
            if (_notice != null) _notice.Visible = false;
            if (_recoveredNotice != null) _recoveredNotice.Visible = false;
            _recover?.Saved();
            _overwriteApproved = false;
            _dirty = false;
            UpdateTitle();
            AppStorage.AddRecent(path);
            AppStorage.SetLastJob("Spreadsheet disimpan", path);
            _documentSaved?.Invoke(path);
            Theme.Toast(this, "Tersimpan: " + Path.GetFileName(path));
            return true;
        }

        /// <summary>
        /// CSV seperti Excel: UTF-8 (BOM agar Excel mengenali huruf non-ASCII), tanda kutip hanya bila perlu, baris dan
        /// kolom kosong di ujung lembar tidak ditulis.
        /// </summary>
        internal static void WriteCsv(string path, IReadOnlyList<IReadOnlyList<string>> rows, char sep)
        {
            int lastRow = -1, width = 0;
            for (int r = 0; r < rows.Count; r++)
                for (int c = rows[r].Count - 1; c >= 0; c--)
                    if (!string.IsNullOrEmpty(rows[r][c])) { lastRow = r; width = Math.Max(width, c + 1); break; }
            var special = new[] { sep, '"', '\r', '\n' };
            string Field(string v) =>
                v.IndexOfAny(special) >= 0 || (v.Length > 0 && (char.IsWhiteSpace(v[0]) || char.IsWhiteSpace(v[^1])))
                    ? "\"" + v.Replace("\"", "\"\"") + "\""
                    : v;
            using var w = new StreamWriter(path, false, new UTF8Encoding(encoderShouldEmitUTF8Identifier: true));
            for (int r = 0; r <= lastRow; r++)
            {
                for (int c = 0; c < width; c++)
                {
                    if (c > 0) w.Write(sep);
                    w.Write(Field(c < rows[r].Count ? rows[r][c] ?? "" : ""));
                }
                w.Write("\r\n");
            }
        }

        /// <summary>Ganti berkas tujuan dengan berkas sementara; File.Replace mempertahankan tanggal dibuat &amp; atribut berkas lama.</summary>
        private static void ReplaceFile(string temp, string dest)
        {
            if (!File.Exists(dest)) { File.Move(temp, dest); return; }
            try { File.Replace(temp, dest, null, ignoreMetadataErrors: true); }
            catch (Exception ex) when ((ex is PlatformNotSupportedException || ex is IOException) && File.Exists(temp) && File.Exists(dest))
            {
                // sistem berkas tanpa ReplaceFile (mis. sebagian folder jaringan); berkas terkunci tetap gagal di sini
                File.Move(temp, dest, overwrite: true);
            }
        }

        protected override void OnFormClosing(FormClosingEventArgs e)
        {
            _grid.EndEdit();
            _recover?.Closing(e);
            if (_dirty && Ui.ShouldAskToSave(e))
            {
                var choice = Ui.AskSaveChanges(this, DocName);
                if (choice == SaveChoice.Cancel || (choice == SaveChoice.Save && !Save())) { e.Cancel = true; return; }
            }
            base.OnFormClosing(e);
        }
    }
}
