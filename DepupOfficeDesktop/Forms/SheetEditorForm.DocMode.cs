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
    // Editor Spreadsheet: mode dokumen. Bagian lain kelas ini ada di SheetEditorForm*.cs.
    public partial class SheetEditorForm
    {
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
                    h.Add(cell.ValStr); h.Add(cell.FontStyle); h.Add(cell.Align); h.Add(cell.BgColor.ToArgb()); h.Add(cell.NumFmt); h.Add(cell.Border);
                    h.Add(cell.FontColor.ToArgb()); h.Add(cell.FontSize); h.Add(cell.FontName); h.Add(cell.Wrap); h.Add(cell.VertAlign);
                }
            foreach (var m in _merges) h.Add(m);
            foreach (var kv in _colW.OrderBy(k => k.Key)) { h.Add(kv.Key); h.Add(kv.Value); }
            foreach (var kv in _rowH.OrderBy(k => k.Key)) { h.Add(kv.Key); h.Add(kv.Value); }
            if (_filter != null) foreach (var r in _filter.Hidden.OrderBy(x => x)) h.Add(r);
            return h.ToHashCode();
        }

        /// <summary>Isi lembar untuk Mode Dokumen/cetak: nilai tampilan, tebal, angka rata kanan, latar versi cetak, garis tepi.</summary>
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
                    bool num = cell.ValStr.Length > 0 && cell.NumFmt != SheetFormat.Text && CellResult(r, c) is double;
                    var mg = MergeAt(r, c);
                    var fill = SheetLayout.PrintFill(mg is { } m0 && m0.Top < _matrix.Count && m0.Left < _matrix[m0.Top].Count ? _matrix[m0.Top][m0.Left].BgColor : cell.BgColor);
                    var src = mg is { } m1 && m1.Top < _matrix.Count && m1.Left < _matrix[m1.Top].Count ? _matrix[m1.Top][m1.Left] : cell;
                    // huruf, warna huruf & perataan tegak dari sel kiri-atas gabungan (yang teksnya tampil)
                    row.Add(new SheetLayout.Cell(DisplayValue(r, c), cell.IsBold, num, fill, src.Align, cell.IsItalic, cell.IsUnderline, cell.IsStrike,
                        cell.Border, FormatInk(r, c) ?? (src.FontColor.IsEmpty ? default : src.FontColor),
                        src.FontSize > 0 ? src.FontSize / _bookFontSize : 1f, src.FontName, src.VertAlign));
                }
                rows.Add(row);
            }
            // lebar = lebar editor (dp × 0,75 → pt, seperti Android printGrid): yang muat di layar juga muat dicetak
            var widths = new float[_numCols];
            for (int c = 0; c < _numCols; c++) widths[c] = ColDp(c) * SheetUnits.PT_PER_DP;
            return new SheetLayout.Grid(name, rows, widths, new List<CellRange>(_merges), VisibleRowHeights(_rowH, _filter));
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
            bool isCur = cur != null && cur.RowIndex == e.RowIndex && cur.ColumnIndex == e.ColumnIndex;
            var edges = EdgesOf(e.RowIndex, e.ColumnIndex, null);
            bool filterBtn = IsFilterHeader(e.RowIndex, e.ColumnIndex);
            if (!isCur && !HasEdges(edges) && !filterBtn) return;   // sel biasa tanpa garis tepi: digambar DataGridView
            e.Paint(e.CellBounds, DataGridViewPaintParts.All & ~DataGridViewPaintParts.Focus);
            if (HasEdges(edges)) PaintEdges(g, e.CellBounds, edges);
            if (filterBtn) PaintFilterButton(g, e.CellBounds, e.ColumnIndex);
            if (!isCur) { e.Handled = true; return; }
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
    }
}
