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
    /// <summary>
    /// Saringan otomatis (AutoFilter) satu lembar: rentang dengan baris judul di atas, nilai yang ditampilkan per kolom, dan
    /// baris yang sedang disembunyikannya. Seperti Excel, baris disaring ulang hanya saat saringan diubah/diterapkan lagi.
    /// </summary>
    internal sealed class SheetFilter
    {
        public CellRange Range;
        /// <summary>Kolom lembar → teks tampilan yang ditampilkan ("" = sel kosong). Kolom tanpa entri = semua nilai.</summary>
        public Dictionary<int, HashSet<string>> Shown = new();
        public HashSet<int> Hidden = new();

        public SheetFilter Clone() => new()
        {
            Range = Range,
            Shown = Shown.ToDictionary(kv => kv.Key, kv => new HashSet<string>(kv.Value, StringComparer.OrdinalIgnoreCase)),
            Hidden = new HashSet<int>(Hidden)
        };
    }

    // Editor Spreadsheet: Urutkan, Saring, dan Bekukan panel. Bagian lain kelas ini ada di SheetEditorForm*.cs.
    public partial class SheetEditorForm
    {
        // ================= URUTKAN =================

        private SheetFilter? _filter;
        private int _freezeRows, _freezeCols;
        private OfficeButton? _filterTool;

        internal CellRange? FilterRange => _filter?.Range;
        internal IReadOnlyCollection<int> FilteredRows => (IReadOnlyCollection<int>?)_filter?.Hidden ?? Array.Empty<int>();
        internal (int Rows, int Cols) Freeze => (_freezeRows, _freezeCols);

        private bool HasValue(int r, int c) => r >= 0 && r < _matrix.Count && c >= 0 && c < _matrix[r].Count && _matrix[r][c].ValStr.Length > 0;

        /// <summary>
        /// Wilayah data di sekitar sel (CurrentRegion Excel): sel berisi yang bersambung, termasuk menyerong, dibatasi baris
        /// dan kolom kosong. null bila sel itu kosong dan tidak bertetangga dengan isi apa pun.
        /// </summary>
        internal CellRange? CurrentRegion(int row, int col)
        {
            int top = row, left = col, bottom = row, right = col;
            int maxR = _matrix.Count - 1, maxC = _numCols - 1;
            bool Any(int r0, int c0, int r1, int c1)
            {
                for (int r = Math.Max(0, r0); r <= Math.Min(maxR, r1); r++)
                    for (int c = Math.Max(0, c0); c <= Math.Min(maxC, c1); c++)
                        if (HasValue(r, c)) return true;
                return false;
            }
            for (bool grew = true; grew;)
            {
                grew = false;
                if (top > 0 && Any(top - 1, left - 1, top - 1, right + 1)) { top--; grew = true; }
                if (bottom < maxR && Any(bottom + 1, left - 1, bottom + 1, right + 1)) { bottom++; grew = true; }
                if (left > 0 && Any(top - 1, left - 1, bottom + 1, left - 1)) { left--; grew = true; }
                if (right < maxC && Any(top - 1, right + 1, bottom + 1, right + 1)) { right++; grew = true; }
            }
            var rg = new CellRange(top, left, bottom, right);
            return rg.IsSingle && !HasValue(row, col) ? null : rg;
        }

        /// <summary>
        /// Baris pertama rentang dianggap judul kolom (tidak ikut diurutkan) bila isinya teks semua dan bentuknya berbeda dari
        /// baris di bawahnya (tebal / berwarna) atau kolom kuncinya berisi angka di bawahnya — perkiraan yang sama dengan Excel.
        /// </summary>
        private bool GuessHeader(CellRange rg, int key)
        {
            if (rg.Rows < 2) return false;
            bool anyText = false;
            for (int c = rg.Left; c <= rg.Right; c++)
            {
                if (!HasValue(rg.Top, c)) continue;
                if (CellResult(rg.Top, c) is double) return false;
                anyText = true;
            }
            if (!anyText) return false;
            SheetCell? At(int r, int c) => r < _matrix.Count && c < _matrix[r].Count ? _matrix[r][c] : null;
            for (int c = rg.Left; c <= rg.Right; c++)
            {
                var a = At(rg.Top, c); var b = At(rg.Top + 1, c);
                if (a == null || a.ValStr.Length == 0) continue;
                if (a.IsBold != (b?.IsBold ?? false) || a.BgColor.ToArgb() != (b?.BgColor ?? Color.White).ToArgb()) return true;
            }
            for (int r = rg.Top + 1; r <= rg.Bottom; r++)
                if (CellResult(r, key) is double) return true;
            return false;
        }

        /// <summary>Kunci urut satu sel: kelompok (angka / teks / kosong), angka, teks.</summary>
        private (int Group, double Num, string Text) SortKey(int r, int c, bool descending)
        {
            if (!HasValue(r, c)) return (2, 0, "");   // kosong selalu paling bawah (seperti Excel)
            object? v = CellResult(r, c);
            if (v is double d) return (descending ? 1 : 0, d, "");
            return (descending ? 0 : 1, 0, DisplayValue(r, c));
        }

        /// <summary>
        /// Urutkan baris <paramref name="data"/> menurut kolom <paramref name="key"/>: seluruh isi &amp; gaya baris di rentang ikut
        /// pindah, rujukan relatif rumus menyesuaikan barisnya (seperti Excel). Satu langkah urungkan.
        /// </summary>
        internal void SortRows(CellRange data, int key, bool descending)
        {
            if (data.Rows < 2) return;
            var keys = Enumerable.Range(data.Top, data.Rows).ToDictionary(r => r, r => SortKey(r, key, descending));
            var culture = _idCulture;
            var cmp = Comparer<(int Group, double Num, string Text)>.Create((a, b) =>
            {
                if (a.Group != b.Group) return a.Group.CompareTo(b.Group);
                if (a.Group == 2) return 0;
                int c = a.Text.Length == 0 && b.Text.Length == 0 ? a.Num.CompareTo(b.Num)
                    : string.Compare(a.Text, b.Text, culture, CompareOptions.IgnoreCase);
                return descending ? -c : c;
            });
            var order = Enumerable.Range(data.Top, data.Rows).OrderBy(r => keys[r], cmp).ToList();   // OrderBy stabil
            if (order.Select((r, i) => r == data.Top + i).All(x => x)) { Theme.Toast(this, "Data sudah terurut"); return; }
            Edit(() =>
            {
                for (int r = data.Top; r <= data.Bottom; r++) EnsureCell(r, data.Right);
                var segs = Enumerable.Range(data.Top, data.Rows).Select(r => _matrix[r].GetRange(data.Left, data.Cols).ToArray()).ToList();
                for (int i = 0; i < order.Count; i++)
                {
                    int src = order[i], dst = data.Top + i;
                    var seg = segs[src - data.Top];
                    for (int k = 0; k < seg.Length; k++)
                    {
                        var cell = seg[k];
                        if (src != dst)
                        {
                            if (cell.ValStr.StartsWith('=')) cell.ValStr = FormulaRefs.Shift(cell.ValStr, dst - src, 0);
                            else if (cell.KeptFormula is { } kf) cell.KeptFormula = FormulaRefs.Shift("=" + kf, dst - src, 0)[1..];
                        }
                        _matrix[dst][data.Left + k] = cell;
                    }
                }
                SheetCell.Generation++;   // sel dipindah tanpa mengubah isinya: hasil rumus dihitung ulang
                if (_filter != null) RecomputeFilter();
            });
            Theme.Toast(this, $"Diurutkan menurut kolom {XlsxWriter.ColumnName(key)} ({(descending ? "Z ke A" : "A ke Z")})");
        }

        /// <summary>
        /// Urutkan seperti tombol Excel: satu sel = seluruh tabel di sekitarnya, rentang = rentang itu (satu kolom dari tabel
        /// yang lebih lebar: ditanya dulu agar baris tidak tercerai-berai). Kolom kunci = kolom sel aktif.
        /// </summary>
        internal void SortSelection(bool descending)
        {
            if (_docMode || !_grid.EndEdit()) return;
            var sel = SelRange();
            CellRange? rg;
            if (_filter is { } f && f.Range.Contains(_activeRow, _activeCol))
                rg = f.Range;
            else if (sel.IsSingle) rg = CurrentRegion(_activeRow, _activeCol);
            else
            {
                rg = sel;
                if (sel.Cols == 1 && CurrentRegion(_activeRow, _activeCol) is { } wide && wide.Cols > 1 && wide.Contains(sel.Top, sel.Left))
                {
                    var ans = Msg.Show(this, "Kolom di sebelahnya juga berisi data. Perluas pilihan ke seluruh tabel agar isi tiap baris tetap bersama? " +
                        "Pilih Tidak untuk mengurutkan kolom terpilih saja.", "Urutkan", MessageBoxButtons.YesNoCancel, MessageBoxIcon.Question);
                    if (ans == DialogResult.Cancel) return;
                    if (ans == DialogResult.Yes) rg = wide;
                }
            }
            if (rg is not { } range || range.Rows < 2 && !GuessHeader(range, _activeCol))
            {
                Theme.Toast(this, "Pilih tabel atau sel di dalam data yang ingin diurutkan");
                return;
            }
            int key = Math.Clamp(_activeCol, range.Left, range.Right);
            bool header = _filter is { } ff && ff.Range == range || GuessHeader(range, key);
            var data = new CellRange(header ? range.Top + 1 : range.Top, range.Left, range.Bottom, range.Right);
            if (data.Rows < 2) { Theme.Toast(this, "Tidak ada baris untuk diurutkan"); return; }
            if (_merges.Any(m => m.Intersects(data)))
            {
                Theme.Toast(this, "Pisahkan sel gabungan di rentang ini dulu sebelum mengurutkan");
                return;
            }
            SortRows(data, key, descending);
        }

        // ================= SARING =================

        /// <summary>Saringan menyembunyikan baris ini.</summary>
        private bool FilterHides(int r) => _filter?.Hidden.Contains(r) == true;

        /// <summary>Kolom ini punya tombol saringan (baris judul rentang saringan).</summary>
        private bool IsFilterHeader(int r, int c) => _filter is { } f && r == f.Range.Top && c >= f.Range.Left && c <= f.Range.Right;

        /// <summary>Hitung ulang baris yang disembunyikan dari nilai terpilih per kolom.</summary>
        private void RecomputeFilter()
        {
            if (_filter is not { } f) return;
            f.Hidden.Clear();
            if (f.Shown.Count == 0) return;
            for (int r = f.Range.Top + 1; r <= f.Range.Bottom && r < _matrix.Count; r++)
                foreach (var (col, shown) in f.Shown)
                    if (!shown.Contains(DisplayValue(r, col))) { f.Hidden.Add(r); break; }
        }

        /// <summary>Rentang saringan ikut memanjang ke baris data baru yang bersambung di bawahnya (seperti Terapkan ulang Excel).</summary>
        private void ExtendFilterRange()
        {
            if (_filter is not { } f) return;
            int bottom = f.Range.Bottom;
            while (bottom + 1 < _matrix.Count && Enumerable.Range(f.Range.Left, f.Range.Cols).Any(c => HasValue(bottom + 1, c))) bottom++;
            f.Range = f.Range with { Bottom = bottom };
        }

        /// <summary>Saring: hidupkan untuk tabel di sekitar sel aktif (atau rentang terpilih), atau matikan bila sudah ada.</summary>
        internal void ToggleFilter()
        {
            if (_docMode || !_grid.EndEdit()) return;
            if (_filter != null)
            {
                Edit(() => _filter = null);
                Theme.Toast(this, "Saringan dimatikan, semua baris tampil lagi");
                return;
            }
            var sel = SelRange();
            CellRange? rg = sel.Rows >= 2 ? sel : CurrentRegion(_activeRow, _activeCol);
            if (rg is not { } range) { Theme.Toast(this, "Pilih sel di dalam tabel yang ingin disaring"); return; }
            Edit(() => _filter = new SheetFilter { Range = range });
            Theme.Toast(this, "Klik tombol ▾ di judul kolom untuk memilih nilai yang ditampilkan");
        }

        /// <summary>Hapus semua pilihan saringan: seluruh baris tabel tampil lagi, tombol saringan tetap ada.</summary>
        internal void ClearFilterCriteria()
        {
            if (_filter is not { } f || f.Shown.Count == 0) return;
            Edit(() => { f.Shown.Clear(); f.Hidden.Clear(); });
        }

        /// <summary>Terapkan ulang saringan pada isi terbaru (nilai yang berubah, baris baru di bawah tabel).</summary>
        internal void ReapplyFilter()
        {
            if (_filter == null) return;
            Edit(() => { ExtendFilterRange(); RecomputeFilter(); });
            var f = _filter!;
            Theme.Toast(this, $"Menampilkan {f.Range.Rows - 1 - f.Hidden.Count} dari {f.Range.Rows - 1} baris");
        }

        /// <summary>Pilihan saringan satu kolom: nilai yang ditampilkan (semua = kolom tidak disaring).</summary>
        internal void SetFilterColumn(int col, ICollection<string>? shown)
        {
            if (_filter is not { } f) return;
            Edit(() =>
            {
                if (shown == null) f.Shown.Remove(col);
                else f.Shown[col] = new HashSet<string>(shown, StringComparer.OrdinalIgnoreCase);
                RecomputeFilter();
            });
            Theme.Toast(this, f.Shown.Count == 0 ? "Semua baris ditampilkan" : $"Menampilkan {f.Range.Rows - 1 - f.Hidden.Count} dari {f.Range.Rows - 1} baris");
        }

        /// <summary>Kotak tombol saringan di sel judul (koordinat sel).</summary>
        private Rectangle FilterButtonRect(Rectangle cell)
        {
            int z = Math.Min(Theme.S(20), cell.Height - Theme.S(4));
            return new Rectangle(cell.Right - z - Theme.S(4), cell.Top + (cell.Height - z) / 2, z, z);
        }

        // sel = kertas putih di kedua tema: warna tombol saringan tetap warna terang
        private static readonly Color FilterIdleFill = Color.FromArgb(0xF3, 0xF3, 0xF3), FilterIdleEdge = Color.FromArgb(0xB8, 0xB8, 0xB8),
            FilterIdleInk = Color.FromArgb(0x55, 0x55, 0x55), FilterOnFill = Color.FromArgb(0xE3, 0xEE, 0xE6), FilterOnInk = Color.FromArgb(0x35, 0x75, 0x4C);

        private void PaintFilterButton(Graphics g, Rectangle cell, int col)
        {
            var b = FilterButtonRect(cell);
            if (b.Width < Theme.S(8)) return;
            bool active = _filter?.Shown.ContainsKey(col) == true;
            var mode = g.SmoothingMode;
            g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
            using (var gp = Theme.RoundedRect(b, Theme.S(4)))
            {
                using var fill = new SolidBrush(active ? FilterOnFill : FilterIdleFill);
                using var edge = new Pen(active ? FilterOnInk : FilterIdleEdge);
                g.FillPath(fill, gp);
                g.DrawPath(edge, gp);
            }
            var ink = active ? FilterOnInk : FilterIdleInk;
            var inner = RectangleF.Inflate(b, -b.Width * 0.2f, -b.Height * 0.2f);
            OfficeGlyphs.Draw(g, active ? "filter" : "chevron_down", inner, ink, ink);
            g.SmoothingMode = mode;
        }

        /// <summary>Daftar nilai saringan ala Excel: urutkan, cari, centang nilai yang ditampilkan.</summary>
        private void ShowFilterMenu(int col, Rectangle cellOnScreen)
        {
            if (_filter is not { } f || !_grid.EndEdit()) return;
            ExtendFilterRange();
            var values = new List<string>();
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            bool blanks = false;
            for (int r = f.Range.Top + 1; r <= f.Range.Bottom && r < _matrix.Count; r++)
            {
                string v = DisplayValue(r, col);
                if (v.Length == 0) { blanks = true; continue; }
                if (seen.Add(v) && values.Count < 5000) values.Add(v);
            }
            // urutan daftar = urutan A ke Z kolom itu (angka menurut nilainya)
            var keyed = values.Select(v => (v, n: SheetNumber.Parse(v, _currentCurrency))).ToList();
            values = keyed.OrderBy(x => x.n.HasValue ? 0 : 1).ThenBy(x => x.n ?? 0).ThenBy(x => x.v, StringComparer.Create(_idCulture, true)).Select(x => x.v).ToList();
            const string BlankLabel = "(Kosong)";
            if (blanks) values.Add(BlankLabel);
            f.Shown.TryGetValue(col, out var cur);
            var check = values.ToDictionary(v => v, v => cur == null || cur.Contains(v == BlankLabel ? "" : v), StringComparer.Ordinal);

            var panel = new Panel { BackColor = Theme.SURFACE, Size = new Size(Theme.S(260), Theme.S(380)), Padding = new Padding(Theme.S(8)) };
            var drop = new ToolStripDropDown { Padding = Padding.Empty, BackColor = Theme.SURFACE, DropShadowEnabled = true };
            var host = new ToolStripControlHost(panel) { Padding = Padding.Empty, Margin = Padding.Empty, AutoSize = false, Size = panel.Size };
            drop.Items.Add(host);

            Button Link(string text, string glyph, Action act)
            {
                var b = new Button
                {
                    Text = "   " + text, TextAlign = ContentAlignment.MiddleLeft, FlatStyle = FlatStyle.Flat, Height = Theme.S(32), Dock = DockStyle.Top,
                    BackColor = Theme.SURFACE, ForeColor = Theme.TEXT, Font = Theme.FontBody(9.5f), Cursor = Cursors.Hand,
                    Image = OfficeGlyphs.Render(glyph, Theme.S(20), Theme.TEXT, Theme.TEAL), ImageAlign = ContentAlignment.MiddleLeft, TextImageRelation = TextImageRelation.ImageBeforeText
                };
                b.FlatAppearance.BorderSize = 0;
                b.FlatAppearance.MouseOverBackColor = Theme.SURFACE2;
                b.Click += (s, e) => { drop.Close(); BeginInvoke(act); };
                return b;
            }
            var data = new CellRange(f.Range.Top + 1, f.Range.Left, f.Range.Bottom, f.Range.Right);
            bool canSort = data.Rows >= 2 && !_merges.Any(m => m.Intersects(data));
            var sortAsc = Link("Urutkan A ke Z", "sort_asc", () => SortRows(data, col, false));
            var sortDesc = Link("Urutkan Z ke A", "sort_desc", () => SortRows(data, col, true));
            sortAsc.Enabled = sortDesc.Enabled = canSort;
            var clear = Link($"Hapus saringan dari kolom {XlsxWriter.ColumnName(col)}", "close", () => SetFilterColumn(col, null));
            clear.Enabled = cur != null;

            var search = new TextBox { Dock = DockStyle.Top, Font = Theme.FontBody(9.5f), BackColor = Theme.FIELD, ForeColor = Theme.TEXT, BorderStyle = BorderStyle.FixedSingle, PlaceholderText = "Cari nilai", Margin = Padding.Empty };
            var gap = new Panel { Dock = DockStyle.Top, Height = Theme.S(6), BackColor = Theme.SURFACE };
            var list = new CheckedListBox
            {
                Dock = DockStyle.Fill, CheckOnClick = true, BorderStyle = BorderStyle.FixedSingle, IntegralHeight = false,
                BackColor = Theme.FIELD, ForeColor = Theme.TEXT, Font = Theme.FontBody(9.5f)
            };
            const string AllLabel = "(Pilih semua)";
            bool syncing = false;
            var buttons = new FlowLayoutPanel { Dock = DockStyle.Bottom, Height = Theme.S(44), FlowDirection = FlowDirection.RightToLeft, BackColor = Theme.SURFACE, Padding = new Padding(0, Theme.S(8), 0, 0) };
            var ok = Theme.CreateButton("OK", true, Theme.TEAL, Theme.S(32), Theme.S(84));          // hijau Spreadsheet, seperti Simpan
            var cancel = Theme.CreateButton("Batal", false, Theme.TEXT, Theme.S(32), Theme.S(84));   // tombol netral
            ok.Margin = new Padding(Theme.S(6), 0, 0, 0); cancel.Margin = Padding.Empty;
            buttons.Controls.Add(ok); buttons.Controls.Add(cancel);

            List<string> Visible() => values.Where(v => search.Text.Length == 0 || v.Contains(search.Text.Trim(), StringComparison.CurrentCultureIgnoreCase)).ToList();
            void Fill()
            {
                syncing = true;
                list.BeginUpdate();
                list.Items.Clear();
                var vis = Visible();
                list.Items.Add(AllLabel, vis.Count > 0 && vis.All(v => check[v]));
                foreach (var v in vis) list.Items.Add(v, check[v]);
                list.EndUpdate();
                syncing = false;
                ok.Enabled = check.Values.Any(x => x);
            }
            list.ItemCheck += (s, e) =>
            {
                if (syncing) return;
                bool on = e.NewValue == CheckState.Checked;
                if (e.Index == 0)
                {
                    foreach (var v in Visible()) check[v] = on;
                    BeginInvoke(new Action(Fill));
                    return;
                }
                check[(string)list.Items[e.Index]] = on;
                BeginInvoke(new Action(() =>
                {
                    syncing = true;
                    var vis = Visible();
                    list.SetItemChecked(0, vis.Count > 0 && vis.All(v => check[v]));
                    syncing = false;
                    ok.Enabled = check.Values.Any(x => x);
                }));
            };
            search.TextChanged += (s, e) => Fill();
            search.KeyDown += (s, e) =>
            {
                if (e.KeyCode != Keys.Enter || !ok.Enabled) return;
                e.SuppressKeyPress = true;
                ok.PerformClick();
            };
            ok.Click += (s, e) =>
            {
                drop.Close();
                bool all = check.Values.All(x => x);
                var shown = check.Where(kv => kv.Value).Select(kv => kv.Key == BlankLabel ? "" : kv.Key).ToList();
                BeginInvoke(new Action(() => SetFilterColumn(col, all ? null : shown)));
            };
            cancel.Click += (s, e) => drop.Close();

            panel.Controls.Add(list);
            panel.Controls.Add(gap);
            panel.Controls.Add(search);
            panel.Controls.Add(new Panel { Dock = DockStyle.Top, Height = Theme.S(6), BackColor = Theme.SURFACE });
            panel.Controls.Add(clear);
            panel.Controls.Add(sortDesc);
            panel.Controls.Add(sortAsc);
            panel.Controls.Add(buttons);
            Fill();
            // editor ditutup selagi daftar terbuka: daftar ikut ditutup, tanpa BeginInvoke ke jendela yang sudah hilang
            void CloseWithEditor(object? s, FormClosedEventArgs e) => drop.Close();
            FormClosed += CloseWithEditor;
            drop.Closed += (s, e) =>
            {
                FormClosed -= CloseWithEditor;
                if (IsDisposed || Disposing || !IsHandleCreated) { drop.Dispose(); return; }
                BeginInvoke(new Action(() => { drop.Dispose(); _grid.Invalidate(); }));
            };
            drop.Show(new Point(Math.Max(cellOnScreen.Left, cellOnScreen.Right - panel.Width), cellOnScreen.Bottom));
            search.Focus();
        }

        // ================= BEKUKAN PANEL =================

        /// <summary>Bekukan baris di atas & kolom di kiri (0 = tidak ada), seperti Bekukan Panel Excel; tersimpan di berkas.</summary>
        internal void SetFreeze(int rows, int cols)
        {
            if (!_grid.EndEdit()) return;
            rows = Math.Clamp(rows, 0, 1000); cols = Math.Clamp(cols, 0, 200);
            if (rows == _freezeRows && cols == _freezeCols) return;
            _freezeRows = rows; _freezeCols = cols;
            MarkDirty();
            ApplyFreeze();
            Theme.Toast(this, rows == 0 && cols == 0 ? "Pembekuan dilepas"
                : $"Dibekukan: {(rows > 0 ? $"{rows} baris atas" : "")}{(rows > 0 && cols > 0 ? " dan " : "")}{(cols > 0 ? $"{cols} kolom kiri" : "")}");
        }

        /// <summary>Pasang baris/kolom beku ke grid (DataGridView: membekukan satu baris/kolom ikut membekukan semua sebelumnya).</summary>
        private void ApplyFreeze()
        {
            if (_grid == null || _grid.ColumnCount == 0) return;
            int fc = Math.Min(_freezeCols, _grid.ColumnCount - 1), fr = Math.Min(_freezeRows, _grid.RowCount - 1);
            for (int c = 0; c < _grid.ColumnCount; c++)
            {
                bool want = c < fc;
                if (_grid.Columns[c].Frozen != want) _grid.Columns[c].Frozen = want;
            }
            // status dibaca lewat GetRowState: baris bersama (shared) tidak boleh dibaca Frozen-nya langsung
            bool Frozen(int r) => (_grid.Rows.GetRowState(r) & DataGridViewElementStates.Frozen) != 0;
            if (fr > 0)
            {
                if (!Frozen(fr - 1)) _grid.Rows[fr - 1].Frozen = true;
                if (fr < _grid.RowCount && Frozen(fr)) _grid.Rows[fr].Frozen = false;
            }
            else if (_grid.RowCount > 0 && Frozen(0)) _grid.Rows[0].Frozen = false;
            _grid.Invalidate();
        }

        private void ShowFreezeMenu()
        {
            var m = new ContextMenuStrip();
            string at = CellRange.A1(_activeRow, _activeCol);
            m.Items.Add("Bekukan baris atas", null, (s, e) => SetFreeze(1, 0));
            m.Items.Add("Bekukan kolom pertama", null, (s, e) => SetFreeze(0, 1));
            var here = m.Items.Add($"Bekukan baris di atas & kolom di kiri {at}", null, (s, e) => SetFreeze(_activeRow, _activeCol));
            here.Enabled = _activeRow > 0 || _activeCol > 0;
            m.Items.Add(new ToolStripSeparator());
            var off = m.Items.Add("Lepas pembekuan", null, (s, e) => SetFreeze(0, 0));
            off.Enabled = _freezeRows > 0 || _freezeCols > 0;
            m.Closed += (s, e) => BeginInvoke(new Action(m.Dispose));
            m.Show(Cursor.Position);
        }

        private void ShowSortFilterMenu()
        {
            int z = Theme.S(20);
            var m = new ContextMenuStrip { ImageScalingSize = new Size(z, z) };
            m.Items.Add("Urutkan A ke Z", OfficeGlyphs.Render("sort_asc", z, Theme.TEXT, Theme.TEAL), (s, e) => SortSelection(false));
            m.Items.Add("Urutkan Z ke A", OfficeGlyphs.Render("sort_desc", z, Theme.TEXT, Theme.TEAL), (s, e) => SortSelection(true));
            m.Items.Add(new ToolStripSeparator());
            var filter = (ToolStripMenuItem)m.Items.Add("Saring", OfficeGlyphs.Render("filter", z, Theme.TEXT, Theme.TEAL), (s, e) => ToggleFilter());
            filter.Checked = _filter != null;
            var clear = m.Items.Add("Hapus saringan", null, (s, e) => ClearFilterCriteria());
            clear.Enabled = _filter?.Shown.Count > 0;
            var again = m.Items.Add("Terapkan ulang", null, (s, e) => ReapplyFilter());
            again.Enabled = _filter != null;
            m.Closed += (s, e) => BeginInvoke(new Action(m.Dispose));
            m.Show(Cursor.Position);
        }
    }
}
