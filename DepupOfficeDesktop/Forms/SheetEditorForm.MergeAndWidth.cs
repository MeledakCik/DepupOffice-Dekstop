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
    // Editor Spreadsheet: sel gabungan dan lebar kolom. Bagian lain kelas ini ada di SheetEditorForm*.cs.
    public partial class SheetEditorForm
    {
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
            _matrix[rg.Top][rg.Left].Align = HAlign.CENTER;   // "Gabung & tengahkan" (Android): mendatar dan tegak,
            _matrix[rg.Top][rg.Left].VertAlign = VAlign.CENTER;   // agar judul beberapa baris juga di tengah di Excel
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
                if (_matrix[r][c].Wrap) continue;   // teks terbungkus mengikuti lebar kolom, bukan sebaliknya
                var f = CellFont(_matrix[r][c]);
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
            var text = Ui.AskText(this, "Lebar kolom", $"Lebar {label} dalam satuan Excel: jumlah karakter (bawaan 8,43).",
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
            foreach (var k in _rowH.Keys.Where(r => r >= rows).ToList()) _rowH.Remove(k);
            if (_filter is { } f)
            {
                if (f.Range.Top >= rows || f.Range.Left >= _numCols) _filter = null;
                else
                {
                    f.Range = new CellRange(f.Range.Top, f.Range.Left, Math.Min(f.Range.Bottom, rows - 1), Math.Min(f.Range.Right, _numCols - 1));
                    f.Hidden.RemoveWhere(r => r >= rows);
                    foreach (var k in f.Shown.Keys.Where(c => c > f.Range.Right).ToList()) f.Shown.Remove(k);
                }
            }
        }

        /// <summary>Tinggi baris untuk cetak / .xlsx: tinggi khusus, ditambah baris yang disembunyikan saringan (0).</summary>
        private static Dictionary<int, float> VisibleRowHeights(Dictionary<int, float> rowH, SheetFilter? filter)
        {
            var d = new Dictionary<int, float>(rowH);
            if (filter != null) foreach (var r in filter.Hidden) d[r] = 0f;
            return d;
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
                var al = AlignOf(anchor!, m.Top, m.Left, area.Height > _grid.RowTemplate.Height + 1);
                var hf = al is DataGridViewContentAlignment.TopRight or DataGridViewContentAlignment.MiddleRight or DataGridViewContentAlignment.BottomRight ? TextFormatFlags.Right
                    : al is DataGridViewContentAlignment.TopCenter or DataGridViewContentAlignment.MiddleCenter or DataGridViewContentAlignment.BottomCenter ? TextFormatFlags.HorizontalCenter
                    : TextFormatFlags.Left;
                var vf = al is DataGridViewContentAlignment.TopLeft or DataGridViewContentAlignment.TopCenter or DataGridViewContentAlignment.TopRight ? TextFormatFlags.Top
                    : al is DataGridViewContentAlignment.BottomLeft or DataGridViewContentAlignment.BottomCenter or DataGridViewContentAlignment.BottomRight ? TextFormatFlags.Bottom
                    : TextFormatFlags.VerticalCenter;
                TextRenderer.DrawText(g, text, CellFont(anchor!),
                    Rectangle.Inflate(area, -Theme.S(4), -Theme.S(2)), FormatInk(m.Top, m.Left) ?? (anchor!.FontColor.IsEmpty ? Theme.PAPER_INK : anchor.FontColor),
                    hf | vf | TextFormatFlags.WordBreak | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix);
            }
            if (_currentGridlines)
                using (var gp = new Pen(_grid.GridColor))
                {
                    g.DrawLine(gp, area.Right - 1, area.Top, area.Right - 1, area.Bottom - 1);
                    g.DrawLine(gp, area.Left, area.Bottom - 1, area.Right - 1, area.Bottom - 1);
                }
            var edges = EdgesOf(r, c, m);
            if (HasEdges(edges)) PaintEdges(g, e.CellBounds, edges);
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
            // tinggi/tampak baris dulu (baris yang kembali tampak bisa jadi sel aktif), sel aktif tidak di baris tersembunyi,
            // lalu baris tersembunyi yang tadi memuat sel aktif disembunyikan
            ApplyRowHeights();
            if (RowHidden(_activeRow)) _activeRow = VisibleRowNear(_activeRow);
            if (_activeRow < _grid.Rows.Count && _activeCol < _grid.Columns.Count && _grid.Rows[_activeRow].Visible && _grid.Columns[_activeCol].Visible)
                _grid.CurrentCell = _grid.Rows[_activeRow].Cells[_activeCol];
            HidePendingRows();
            ApplyFreeze();
            _grid.ResumeLayout(true);
            RefreshDocIfShown();
            _updatingUi = false;
            SyncFormulaBar();
            _grid.Invalidate();
        }
    }
}
