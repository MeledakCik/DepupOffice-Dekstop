using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.Linq;
using System.Windows.Forms;
using DepupOfficeDesktop.Controls;
using DepupOfficeDesktop.Core;

namespace DepupOfficeDesktop.Forms
{
    // Editor Spreadsheet: jenis/ukuran/warna huruf, teks terbungkus, perataan tegak, dan tinggi baris.
    // Bagian lain kelas ini ada di SheetEditorForm*.cs.
    public partial class SheetEditorForm
    {
        // ================= HURUF SEL =================

        private static readonly string[] FontChoices =
            { "Calibri", "Aptos Narrow", "Arial", "Times New Roman", "Cambria", "Georgia", "Verdana", "Tahoma", "Segoe UI", "Century Gothic", "Courier New" };
        private static readonly float[] SizeChoices = { 8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 36, 48, 72 };
        private static readonly (string Name, int Rgb)[] FontPalette =
        {
            ("Merah", 0xC00000), ("Oranye", 0xC55A11), ("Hijau", 0x38761D), ("Biru", 0x1F4E79), ("Biru terang", 0x2F5496),
            ("Ungu", 0x7030A0), ("Abu-abu", 0x595959), ("Putih", 0xFFFFFF)
        };
        private ComboBox? _fontBox, _sizeBox;
        private OfficeButton? _fontColorTool, _wrapTool, _showRowsTool;
        private OfficeButton[]? _vAlignTools;

        internal string BookFontName => _bookFontName;
        internal float BookFontSize => _bookFontSize;
        internal IReadOnlyDictionary<int, float> RowHeights => _rowH;

        /// <summary>
        /// Huruf tampilan sel: huruf bawaan buku kerja tampil 10 pt (huruf grid), ukuran lain sebanding dengannya; jenis huruf
        /// sel dipakai bila terpasang.
        /// </summary>
        private Font CellFont(SheetCell cell)
        {
            float pt = cell.FontSize > 0 ? Math.Clamp(10f * cell.FontSize / _bookFontSize, 4f, 96f) : 10f;
            return cell.FontName != null ? Theme.FontNamed(cell.FontName, pt, cell.FontStyle) : Theme.FontBody(pt, cell.FontStyle);
        }

        private ComboBox FontNameBox()
        {
            var box = new ComboBox
            {
                DropDownStyle = ComboBoxStyle.DropDown, Width = Theme.S(138), Font = Theme.FontBody(9f), FlatStyle = FlatStyle.System,
                AccessibleName = "Jenis huruf", MaxDropDownItems = 14
            };
            box.Items.AddRange(FontChoices.Prepend(_bookFontName).Distinct(StringComparer.OrdinalIgnoreCase).Cast<object>().ToArray());
            box.SelectionChangeCommitted += (s, e) =>
            {
                if (box.SelectedItem is string f) BeginInvoke(new Action(() => { SetFontNameSelection(f); _grid.Focus(); }));
            };
            box.KeyDown += (s, e) =>
            {
                if (e.KeyCode == Keys.Enter) { e.SuppressKeyPress = true; SetFontNameSelection(box.Text); _grid.Focus(); }
                else if (e.KeyCode == Keys.Escape) { e.SuppressKeyPress = true; _grid.Focus(); RefreshRibbon(); }
            };
            _ribbonTips.SetToolTip(box, "Jenis huruf");
            return _fontBox = box;
        }

        private ComboBox FontSizeBox()
        {
            var box = new ComboBox
            {
                DropDownStyle = ComboBoxStyle.DropDown, Width = Theme.S(54), Font = Theme.FontBody(9f), FlatStyle = FlatStyle.System,
                AccessibleName = "Ukuran huruf", MaxDropDownItems = SizeChoices.Length
            };
            box.Items.AddRange(SizeChoices.Select(v => (object)v.ToString(CultureInfo.InvariantCulture)).ToArray());
            void Commit()
            {
                if (float.TryParse(box.Text.Trim().Replace(',', '.'), NumberStyles.Float, CultureInfo.InvariantCulture, out float pt) && pt >= 1 && pt <= 409)
                    SetFontSizeSelection(pt);
                else { Theme.Toast(this, "Ukuran huruf harus angka 1–409"); RefreshRibbon(); }
            }
            box.SelectionChangeCommitted += (s, e) => BeginInvoke(new Action(() => { Commit(); _grid.Focus(); }));
            box.KeyDown += (s, e) =>
            {
                if (e.KeyCode == Keys.Enter) { e.SuppressKeyPress = true; Commit(); _grid.Focus(); }
                else if (e.KeyCode == Keys.Escape) { e.SuppressKeyPress = true; _grid.Focus(); RefreshRibbon(); }
            };
            _ribbonTips.SetToolTip(box, "Ukuran huruf (pt)");
            return _sizeBox = box;
        }

        private void ForSelection(Action<SheetCell> change) =>
            Edit(() => { foreach (var (r, c) in SelCells().ToList()) { EnsureCell(r, c); change(_matrix[r][c]); } });

        /// <summary>Jenis huruf sel terpilih; jenis yang sama dengan huruf bawaan buku kerja dicatat sebagai bawaan.</summary>
        internal void SetFontNameSelection(string name)
        {
            string n = name.Trim();
            if (n.Length == 0) { RefreshRibbon(); return; }
            string? v = n.Equals(_bookFontName, StringComparison.OrdinalIgnoreCase) ? null : n;
            ForSelection(c => c.FontName = v);
        }

        /// <summary>Ukuran huruf sel terpilih (pt, kelipatan 0,5); sama dengan ukuran bawaan buku kerja = bawaan.</summary>
        internal void SetFontSizeSelection(float pt)
        {
            pt = (float)Math.Round(Math.Clamp(pt, 1f, 409f) * 2) / 2f;
            float v = Math.Abs(pt - _bookFontSize) < 0.01f ? 0f : pt;
            ForSelection(c => c.FontSize = v);
        }

        /// <summary>Perbesar / perkecil huruf ke ukuran berikutnya di daftar, dihitung dari sel aktif (seperti Excel).</summary>
        internal void StepFontSelection(int dir)
        {
            EnsureCell(_activeRow, _activeCol);
            var cell = _matrix[_activeRow][_activeCol];
            float now = cell.FontSize > 0 ? cell.FontSize : _bookFontSize;
            float next = dir > 0
                ? SizeChoices.FirstOrDefault(s => s > now + 0.01f, Math.Min(409f, now + 12f))
                : SizeChoices.LastOrDefault(s => s < now - 0.01f, Math.Max(1f, now - 1f));
            SetFontSizeSelection(next);
        }

        /// <summary>Warna huruf sel terpilih; <see cref="Color.Empty"/> = otomatis.</summary>
        internal void SetFontColorSelection(Color color) => ForSelection(c => c.FontColor = color);

        internal void ToggleWrapSelection() => ToggleStyleSelection(c => c.Wrap, (c, v) => c.Wrap = v);

        /// <summary>Perataan tegak; perataan yang sama ditekan lagi → kembali otomatis (bawah).</summary>
        internal void SetVAlignSelection(int v)
        {
            EnsureCell(_activeRow, _activeCol);
            int nv = _matrix[_activeRow][_activeCol].VertAlign == v ? VAlign.AUTO : v;
            ForSelection(c => c.VertAlign = nv);
        }

        private static Bitmap SwatchImage(Color c)
        {
            int z = Theme.S(16);
            var b = new Bitmap(z, z);
            using var g = Graphics.FromImage(b);
            g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
            using (var br = new SolidBrush(c)) g.FillEllipse(br, 1, 1, z - 3, z - 3);
            using (var p = new Pen(Theme.LINE)) g.DrawEllipse(p, 1, 1, z - 3, z - 3);
            return b;
        }

        private void ShowFontColorMenu(Control anchor)
        {
            var menu = new ContextMenuStrip();
            menu.Items.Add("Otomatis (hitam)", SwatchImage(Color.Black), (s, e) => SetFontColorSelection(Color.Empty));
            foreach (var (name, rgb) in FontPalette)
            {
                var color = Color.FromArgb(unchecked((int)0xFF000000) | rgb);
                menu.Items.Add(name, SwatchImage(color), (s, e) => SetFontColorSelection(color));
            }
            menu.Items.Add(new ToolStripSeparator());
            menu.Items.Add("Warna lain…", null, (s, e) =>
            {
                var cur = _activeRow < _matrix.Count && _activeCol < _matrix[_activeRow].Count ? _matrix[_activeRow][_activeCol].FontColor : Color.Empty;
                using var cd = new ColorDialog { FullOpen = true, Color = cur.IsEmpty ? Color.Black : cur };
                if (cd.ShowDialog(this) == DialogResult.OK) SetFontColorSelection(Color.FromArgb(255, cd.Color));
            });
            menu.Closed += (s, e) => BeginInvoke(new Action(menu.Dispose));
            menu.Show(anchor, new Point(0, anchor.Height + Theme.S(4)));
        }

        // ================= TINGGI BARIS =================

        /// <summary>px layar per pt tinggi baris Excel: baris bawaan 15 pt = baris grid 32 px (skala 100%).</summary>
        private const float RowPxPerPt = 32f / 15f;
        /// <summary>Tinggi yang sudah dipasang ke baris grid (px; -1 = tersembunyi). Baris lain memakai tinggi templat.</summary>
        private readonly Dictionary<int, int> _rowPx = new();
        private readonly Dictionary<(string, Font, int), int> _textHeights = new();
        private bool _applyingRows;

        private static int PtToPx(float pt) => Math.Max(2, (int)Math.Round(pt * RowPxPerPt * Theme.Scale));
        private static float PxToPt(int px) => px / (RowPxPerPt * Theme.Scale);

        private bool RowHidden(int r) => _rowH.TryGetValue(r, out float h) && h <= 0f || FilterHides(r);

        /// <summary>
        /// Tinggi baris yang tampak (px): tinggi khusus, atau setinggi teks terbungkus / huruf terbesar di baris itu (pas
        /// otomatis Excel; sel gabungan tidak ikut dihitung); -1 = disembunyikan.
        /// </summary>
        private int WantedRowPx(int r)
        {
            if (FilterHides(r)) return -1;
            if (_rowH.TryGetValue(r, out float pt)) return pt <= 0f ? -1 : PtToPx(pt);
            int def = _grid.RowTemplate.Height;
            if (r >= _matrix.Count) return def;
            var row = _matrix[r];
            int h = def;
            for (int c = 0; c < row.Count && c < _numCols; c++)
            {
                var cell = row[c];
                if (!cell.Wrap && !(cell.FontSize > _bookFontSize + 0.01f)) continue;
                if (ColDp(c) <= 0f || MergeAt(r, c) != null) continue;
                string t = DisplayValue(r, c);
                if (t.Length == 0) continue;
                var f = CellFont(cell);
                // lebar teks = kolom − padding sel − tepi teks DataGridView
                int w = cell.Wrap ? Math.Max(8, DpToPx(ColDp(c)) - Theme.S(8) - 8) : 0;
                var key = (t, f, w);
                if (!_textHeights.TryGetValue(key, out int need))
                {
                    if (_textHeights.Count > 4096) _textHeights.Clear();
                    need = cell.Wrap
                        ? TextRenderer.MeasureText(t, f, new Size(w, int.MaxValue), TextFormatFlags.WordBreak | TextFormatFlags.TextBoxControl | TextFormatFlags.NoPadding | TextFormatFlags.NoPrefix).Height
                        : TextRenderer.MeasureText("Ág", f, Size.Empty, TextFormatFlags.NoPadding | TextFormatFlags.SingleLine).Height;
                    _textHeights[key] = need;
                }
                h = Math.Max(h, need + Theme.S(10));
            }
            return Math.Min(h, PtToPx(409f));
        }

        /// <summary>Pasang tinggi satu baris grid; baris setinggi templat tidak disentuh (tetap berbagi templat DataGridView).</summary>
        private void SetRowPx(int r, int px)
        {
            int def = _grid.RowTemplate.Height;
            if (px == def && !_rowPx.ContainsKey(r)) return;
            if (r < _grid.RowCount)
            {
                _applyingRows = true;
                try
                {
                    var row = _grid.Rows[r];
                    if (px < 0)
                    {
                        if (row.Visible && _grid.CurrentCell?.RowIndex != r) row.Visible = false;   // baris sel aktif disembunyikan setelah sel pindah
                    }
                    else
                    {
                        if (!row.Visible) row.Visible = true;
                        int v = Math.Clamp(px, row.MinimumHeight, 65536);
                        if (row.Height != v) row.Height = v;
                    }
                }
                finally { _applyingRows = false; }
            }
            if (px == def) _rowPx.Remove(r); else _rowPx[r] = px;
        }

        /// <summary>Tinggi semua baris grid dari model: tinggi khusus, baris tersembunyi, dan baris yang meninggi karena isinya.</summary>
        private void ApplyRowHeights()
        {
            if (_grid == null) return;
            int def = _grid.RowTemplate.Height;
            var want = new Dictionary<int, int>();
            foreach (var r in _rowH.Keys) want[r] = WantedRowPx(r);
            if (_filter != null) foreach (var r in _filter.Hidden) want[r] = -1;
            for (int r = 0; r < _matrix.Count; r++)
            {
                if (_rowH.ContainsKey(r)) continue;
                int px = WantedRowPx(r);
                if (px != def) want[r] = px;
            }
            foreach (var r in _rowPx.Keys.Where(k => !want.ContainsKey(k)).ToList()) SetRowPx(r, def);
            foreach (var kv in want) SetRowPx(kv.Key, kv.Value);
        }

        /// <summary>Sesudah sel aktif pindah: sembunyikan baris tersembunyi yang tadi masih memuat sel aktif.</summary>
        private void HidePendingRows()
        {
            foreach (var r in _rowPx.Where(kv => kv.Value < 0).Select(kv => kv.Key).ToList()) SetRowPx(r, -1);
        }

        /// <summary>Isi satu baris berubah: tinggi baris itu disesuaikan (teks terbungkus / huruf besar).</summary>
        private void RefreshRowHeight(int r)
        {
            if (r < 0 || r >= _matrix.Count || _rowH.ContainsKey(r) || FilterHides(r)) return;
            int before = _rowPx.TryGetValue(r, out int px) ? px : _grid.RowTemplate.Height;
            int now = WantedRowPx(r);
            if (now != before) SetRowPx(r, now);
        }

        /// <summary>Baris tampak terdekat (ke bawah, lalu ke atas) untuk sel aktif saat barisnya disembunyikan.</summary>
        private int VisibleRowNear(int r)
        {
            for (int k = r + 1; k < Math.Max(_grid.RowCount, _matrix.Count + 1); k++) if (!RowHidden(k)) return k;
            for (int k = r - 1; k >= 0; k--) if (!RowHidden(k)) return k;
            return r;
        }

        private void AskRowHeight()
        {
            if (!_grid.EndEdit()) return;
            var rg = SelRange();
            float cur = _rowH.TryGetValue(rg.Top, out float h) && h > 0 ? h
                : PxToPt(_rowPx.TryGetValue(rg.Top, out int px) && px > 0 ? px : _grid.RowTemplate.Height);
            string label = rg.Rows == 1 ? $"baris {rg.Top + 1}" : $"baris {rg.Top + 1}–{rg.Bottom + 1}";
            var text = Ui.AskText(this, "Tinggi baris", $"Tinggi {label} dalam poin (bawaan 15). Isi 0 untuk menyembunyikan baris.",
                value: cur.ToString("0.##", _idCulture));
            if (text == null) return;
            if (!float.TryParse(text.Trim().Replace(',', '.'), NumberStyles.Float, CultureInfo.InvariantCulture, out float pt) || pt < 0 || pt > 409)
            {
                Theme.Toast(this, "Tinggi harus angka 0–409 poin");
                return;
            }
            if (rg.Rows > 5000) { Theme.Toast(this, "Pilih paling banyak 5.000 baris"); return; }
            float v = (float)Math.Round(pt * 4) / 4f;
            Edit(() =>
            {
                for (int r = rg.Top; r <= rg.Bottom; r++) { EnsureCell(r, 0); _rowH[r] = v; }
                if (v <= 0f && RowHidden(_activeRow)) _activeRow = VisibleRowNear(rg.Bottom);
            });
        }

        /// <summary>Tinggi baris terpilih kembali mengikuti isinya (seperti klik dua kali batas nomor baris).</summary>
        private void AutoFitRowsSelection()
        {
            if (!_grid.EndEdit()) return;
            var rg = SelRange();
            if (!_rowH.Keys.Any(r => r >= rg.Top && r <= rg.Bottom)) { Theme.Toast(this, "Tinggi baris terpilih sudah mengikuti isinya"); return; }
            Edit(() => { foreach (var r in _rowH.Keys.Where(r => r >= rg.Top && r <= rg.Bottom).ToList()) _rowH.Remove(r); });
        }

        private void ShowAllRows()
        {
            if (!_rowH.Values.Any(h => h <= 0f)) return;
            Edit(() => { foreach (var r in _rowH.Where(kv => kv.Value <= 0f).Select(kv => kv.Key).ToList()) _rowH.Remove(r); });
        }
    }
}
