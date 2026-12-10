using System;
using System.Collections.Generic;
using System.Drawing;
using System.Windows.Forms;
using DepupOfficeDesktop.Controls;
using DepupOfficeDesktop.Core;

namespace DepupOfficeDesktop.Forms
{
    /// <summary>
    /// Cari &amp; ganti (Ctrl+F / Ctrl+H) di lembar aktif, seperti Excel: baris demi baris mulai setelah sel aktif,
    /// berputar ke awal. Yang dicari: teks yang tampak di sel dan isinya (termasuk rumus). Yang diganti hanya isi
    /// sel biasa; sel berumus dilewati agar rumusnya tidak rusak. Sel di baris/kolom tersembunyi tidak ikut.
    /// </summary>
    public partial class SheetEditorForm
    {
        private FindReplaceWindow? _findForm;

        private void ShowFindMenu()
        {
            int z = Theme.S(20);
            var m = new ContextMenuStrip { ImageScalingSize = new Size(z, z) };
            m.Items.Add(new ToolStripMenuItem("Cari…", OfficeGlyphs.Render("find", z, Theme.TEXT, Theme.TEAL), (s, e) => ShowFindReplace(false)) { ShortcutKeyDisplayString = "Ctrl+F" });
            m.Items.Add(new ToolStripMenuItem("Ganti…", OfficeGlyphs.Render("replace", z, Theme.TEXT, Theme.TEAL), (s, e) => ShowFindReplace(true)) { ShortcutKeyDisplayString = "Ctrl+H" });
            m.Closed += (s, e) => BeginInvoke(new Action(m.Dispose));
            m.Show(Cursor.Position);
        }

        internal void ShowFindReplace(bool replace)
        {
            if (_grid.IsCurrentCellInEditMode) _grid.EndEdit();
            if (_docMode) SetDocMode(false);   // temuan dipilih di grid
            if (_findForm is { IsDisposed: false })
            {
                _findForm.Activate();
                _findForm.FocusField(replace);
                return;
            }
            _findForm = new FindReplaceWindow(this,
                (q, cmp) => FindCell(q, cmp) ? "" : "Tidak ditemukan",
                ReplaceCell,
                ReplaceAllCells);
            _findForm.Show(this);
            _findForm.FocusField(replace);
        }

        private bool Searchable(int r, int c) =>
            r < _matrix.Count && c < _matrix[r].Count && !RowHidden(r) && ColDp(c) > 0f
            && !(MergeAt(r, c) is { } mg && !mg.IsAnchor(r, c));

        private static bool IsFormula(SheetCell cell) => cell.KeptFormula != null || cell.ValStr.TrimStart().StartsWith("=");

        /// <summary>Teks yang tampak atau isi sel (rumus, angka apa adanya) memuat kata yang dicari.</summary>
        private bool CellMatches(int r, int c, string q, StringComparison cmp)
        {
            var cell = _matrix[r][c];
            if (cell.ValStr.Length == 0 && cell.KeptFormula == null) return false;
            return DisplayValue(r, c).Contains(q, cmp) || EditText(cell).Contains(q, cmp);
        }

        /// <summary>Isi baru sel biasa setelah penggantian; null = tidak ada yang diganti (tidak memuat kata, atau sel berumus).</summary>
        private string? ReplacedText(SheetCell cell, string q, string rep, StringComparison cmp)
        {
            if (IsFormula(cell)) return null;
            string t = EditText(cell);
            return t.Contains(q, cmp) ? t.Replace(q, rep, cmp) : null;
        }

        /// <summary>Pilih sel temuan berikutnya setelah sel aktif (berputar ke awal lembar).</summary>
        internal bool FindCell(string q, StringComparison cmp)
        {
            if (q.Length == 0 || _matrix.Count == 0) return false;
            _grid.EndEdit();
            int rows = _matrix.Count, cols = Math.Max(1, _numCols);
            long total = (long)rows * cols;
            long start = _activeRow < rows ? (long)_activeRow * cols + Math.Min(_activeCol, cols - 1) : total - 1;
            for (long k = 1; k <= total; k++)
            {
                long i = (start + k) % total;
                int r = (int)(i / cols), c = (int)(i % cols);
                if (Searchable(r, c) && CellMatches(r, c, q, cmp)) { GoToCell(r, c); return true; }
            }
            return false;
        }

        private void GoToCell(int r, int c)
        {
            if (r >= _grid.RowCount || c >= _grid.ColumnCount) return;
            _grid.CurrentCell = _grid.Rows[r].Cells[c];   // CellEnter: sel aktif & bilah rumus ikut
            _activeRow = r; _activeCol = c;
        }

        /// <summary>Ganti di sel aktif bila memuat kata itu (semua kemunculannya di sel tersebut), lalu ke temuan berikutnya.</summary>
        private string ReplaceCell(string q, string rep, StringComparison cmp)
        {
            _grid.EndEdit();
            int r = _activeRow, c = _activeCol;
            bool onMatch = Searchable(r, c) && CellMatches(r, c, q, cmp);
            if (onMatch && ReplacedText(_matrix[r][c], q, rep, cmp) is { } text)
            {
                PushUndo(); _typingCell = null;
                var cell = _matrix[r][c];
                cell.ValStr = CellInput(cell, text);
                MarkDirty();
                RefreshRowHeight(r);
                SyncFormulaBar();
                _grid.Invalidate();
            }
            else if (!onMatch)
                return FindCell(q, cmp) ? "" : "Tidak ditemukan";   // belum di temuan: cari dulu, ganti di klik berikutnya
            else if (IsFormula(_matrix[r][c]))
                return FindCell(q, cmp) ? "Sel berumus dilewati" : "Sel berumus tidak diganti";
            return FindCell(q, cmp) ? "" : "Tidak ada lagi";
        }

        /// <summary>Ganti di semua sel yang tampak sebagai satu langkah urungkan.</summary>
        internal string ReplaceAllCells(string q, string rep, StringComparison cmp)
        {
            if (q.Length == 0) return "";
            _grid.EndEdit();
            var hits = new List<(int R, int C, string Text)>();
            int skipped = 0;
            for (int r = 0; r < _matrix.Count; r++)
                for (int c = 0; c < _matrix[r].Count; c++)
                {
                    if (!Searchable(r, c)) continue;
                    if (ReplacedText(_matrix[r][c], q, rep, cmp) is { } t) hits.Add((r, c, t));
                    else if (IsFormula(_matrix[r][c]) && CellMatches(r, c, q, cmp)) skipped++;
                }
            if (hits.Count > 0)
            {
                PushUndo(); _typingCell = null;
                foreach (var (r, c, t) in hits) _matrix[r][c].ValStr = CellInput(_matrix[r][c], t);
                MarkDirty();
                RenderGrid();
            }
            string msg = hits.Count == 0 ? "Tidak ada yang diganti" : $"{hits.Count} sel diganti";
            return skipped > 0 ? $"{msg} · {skipped} sel berumus dilewati" : msg;
        }
    }
}
