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
    // Editor Spreadsheet: salin, potong, dan tempel rentang sel. Bagian lain kelas ini ada di SheetEditorForm*.cs.
    public partial class SheetEditorForm
    {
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
                        _matrix[r0 + i][c0 + j].ValStr = CellInput(_matrix[r0 + i][c0 + j], vals[j]);
                    }
                }
            });
        }

        /// <summary>Geser referensi sel relatif dalam rumus (A1 → B2 untuk dr=1, dc=1); referensi $ tetap.</summary>
        internal static string ShiftFormula(string raw, int dr, int dc) => FormulaRefs.Shift(raw, dr, dc);

        /// <summary>
        /// Teks yang disunting (bilah rumus / sel): rumus asal Excel ditampilkan sebagai rumus, bukan nilai tersimpannya; sel
        /// bertanggal / berpersen seperti Excel ("10/12/2026", "15%").
        /// </summary>
        private string EditText(SheetCell c) => c.KeptFormula is { } f ? "=" + f : SheetFormat.EditText(c.ValStr, c.NumFmt, _currentCurrency);

        /// <summary>Isi ketikan untuk sel: di sel bertanggal / berpersen "10/12/2026" dan "15%" disimpan sebagai angkanya.</summary>
        private string CellInput(SheetCell cell, string typed) =>
            SheetFormat.ParseInput(typed, cell.NumFmt, _currentCurrency) is double v ? SheetFormat.ValueText(v) : typed;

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
            // Rata-rata & Jumlah memakai format angka sel aktif bila berupa angka, mata uang, atau persen (seperti Excel)
            string? fmt = _activeRow < _matrix.Count && _activeCol < _matrix[_activeRow].Count ? _matrix[_activeRow][_activeCol].NumFmt : null;
            if (SheetFormat.KindOf(fmt) is not (SheetFormat.Kind.Number or SheetFormat.Kind.Currency or SheetFormat.Kind.Percent)) fmt = null;
            string Show(double v) => fmt != null ? SheetFormat.Display(v, fmt) : v.ToString("#,0.##", _idCulture);
            _modeHint.Text = nums > 0
                ? $"Rata-rata: {Show(sum / nums)}     Hitungan: {count}     Jumlah: {Show(sum)}"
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

        /// <summary>
        /// Perataan tampil: mendatar pilihan sel atau otomatis (angka kanan, teks kiri) seperti Android; tegak seperti Excel —
        /// di baris setinggi bawaan teks di tengah, di baris yang lebih tinggi atas/tengah/bawah (otomatis = bawah).
        /// </summary>
        private DataGridViewContentAlignment AlignOf(SheetCell cell, int r, int c, bool? tallRow = null)
        {
            int h = cell.Align switch
            {
                HAlign.LEFT or HAlign.CENTER or HAlign.RIGHT => cell.Align,
                _ => cell.ValStr.Length > 0 && cell.NumFmt != SheetFormat.Text && CellResult(r, c) is double ? HAlign.RIGHT : HAlign.LEFT
            };
            bool tall = tallRow ?? (_rowPx.TryGetValue(r, out int px) && px > _grid.RowTemplate.Height + 1);
            int v = SheetLayout.EffectiveVAlign(cell.VertAlign, tall);
            return (v, h) switch
            {
                (VAlign.TOP, HAlign.LEFT) => DataGridViewContentAlignment.TopLeft,
                (VAlign.TOP, HAlign.CENTER) => DataGridViewContentAlignment.TopCenter,
                (VAlign.TOP, _) => DataGridViewContentAlignment.TopRight,
                (VAlign.BOTTOM, HAlign.LEFT) => DataGridViewContentAlignment.BottomLeft,
                (VAlign.BOTTOM, HAlign.CENTER) => DataGridViewContentAlignment.BottomCenter,
                (VAlign.BOTTOM, _) => DataGridViewContentAlignment.BottomRight,
                (_, HAlign.LEFT) => DataGridViewContentAlignment.MiddleLeft,
                (_, HAlign.CENTER) => DataGridViewContentAlignment.MiddleCenter,
                _ => DataGridViewContentAlignment.MiddleRight
            };
        }

        internal void FillSelection(Color color) =>
            Edit(() => { foreach (var (r, c) in SelCells().ToList()) { EnsureCell(r, c); _matrix[r][c].BgColor = color; } });

        private void ShowFillMenu(Control anchor)
        {
            var menu = new ContextMenuStrip();
            menu.Items.Add("Tanpa isi (putih)", SwatchImage(Color.White), (s, e) => FillSelection(Color.White));
            menu.Items.Add("Abu-abu (judul kolom)", SwatchImage(Theme.SHEET_HEAD), (s, e) => FillSelection(Theme.SHEET_HEAD));
            menu.Items.Add("Biru (baris total)", SwatchImage(Theme.SHEET_TOTAL), (s, e) => FillSelection(Theme.SHEET_TOTAL));
            menu.Items.Add(new ToolStripSeparator());
            foreach (var (name, rgb) in new[]
            {
                ("Kuning muda", 0xFFF2CC), ("Hijau muda", 0xE2EFDA), ("Biru muda", 0xDDEBF7), ("Merah muda", 0xFCE4D6),
                ("Biru tua (huruf putih)", 0x1F4E79), ("Hijau tua (huruf putih)", 0x38761D)
            })
            {
                var c = Color.FromArgb(unchecked((int)0xFF000000) | rgb);
                menu.Items.Add(name, SwatchImage(c), (s, e) => FillSelection(c));
            }
            menu.Items.Add(new ToolStripSeparator());
            menu.Items.Add("Warna lain…", null, (s, e) =>
            {
                var cur = _activeRow < _matrix.Count && _activeCol < _matrix[_activeRow].Count ? _matrix[_activeRow][_activeCol].BgColor : Color.White;
                using var cd = new ColorDialog { FullOpen = true, Color = cur };
                if (cd.ShowDialog(this) == DialogResult.OK) FillSelection(Color.FromArgb(255, cd.Color));
            });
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
                var cell = _matrix[_activeRow][_activeCol];
                cell.ValStr = $"=SUM({colName}2:{colName}{endRow})";
                cell.IsBold = true;
                // seperti Excel: jumlah memakai format angka kolomnya (mata uang, persen, ribuan)
                if (cell.NumFmt == null && _matrix[_activeRow - 1].Count > _activeCol && _matrix[_activeRow - 1][_activeCol].NumFmt is { } above
                    && SheetFormat.KindOf(above) is SheetFormat.Kind.Number or SheetFormat.Kind.Currency or SheetFormat.Kind.Percent)
                    cell.NumFmt = above;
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
    }
}
