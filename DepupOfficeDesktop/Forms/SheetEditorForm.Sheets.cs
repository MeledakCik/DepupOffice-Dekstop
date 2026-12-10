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
    // Editor Spreadsheet: lembar buku kerja (tab di bilah bawah). Bagian lain kelas ini ada di SheetEditorForm*.cs.
    public partial class SheetEditorForm
    {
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
            public Dictionary<int, float> RowH = new();
            public SheetFilter? Filter;
            public int FreezeRows, FreezeCols;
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

        /// <summary>Tinggi baris khusus lembar ke-i (pt; 0 = disembunyikan).</summary>
        private Dictionary<int, float> PageRowH(int i) => i == _activePage ? _rowH : _pages[i].RowH;
        /// <summary>Saringan lembar ke-i (null = tanpa saringan).</summary>
        private SheetFilter? PageFilter(int i) => i == _activePage ? _filter : _pages[i].Filter;
        /// <summary>Baris / kolom beku lembar ke-i.</summary>
        private (int Rows, int Cols) PageFreeze(int i) => i == _activePage ? (_freezeRows, _freezeCols) : (_pages[i].FreezeRows, _pages[i].FreezeCols);

        /// <summary>Simpan isi lembar aktif ke halamannya (sebelum pindah lembar).</summary>
        private void StashActive()
        {
            var p = _pages[_activePage];
            p.Matrix = new List<List<SheetCell>>(_matrix);
            p.Cols = _numCols;
            p.Merges = new List<CellRange>(_merges);
            p.ColW = new Dictionary<int, float>(_colW);
            p.RowH = new Dictionary<int, float>(_rowH);
            p.Filter = _filter?.Clone();
            p.FreezeRows = _freezeRows; p.FreezeCols = _freezeCols;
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
            _rowH.Clear(); foreach (var kv in p.RowH) _rowH[kv.Key] = kv.Value;
            _filter = p.Filter?.Clone();
            _freezeRows = p.FreezeRows; _freezeCols = p.FreezeCols;
            _activeRow = Math.Max(0, p.Row);
            _activeCol = Math.Clamp(p.Col, 0, MaxColumns - 1);
            _undo.Clear(); _undo.AddRange(p.Undo);
            _redo.Clear(); _redo.AddRange(p.Redo);
            p.Matrix = new(); p.Merges = new(); p.ColW = new(); p.RowH = new(); p.Filter = null; p.Undo = new(); p.Redo = new();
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
    }
}
