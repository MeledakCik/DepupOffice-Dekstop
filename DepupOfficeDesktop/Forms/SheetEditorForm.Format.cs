using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Linq;
using System.Windows.Forms;
using DepupOfficeDesktop.Core;

namespace DepupOfficeDesktop.Forms
{
    // Editor Spreadsheet: format angka (grup Angka) dan garis tepi sel. Bagian lain kelas ini ada di SheetEditorForm*.cs.
    public partial class SheetEditorForm
    {
        // ================= FORMAT ANGKA (seperti grup Angka di Excel) =================

        private ComboBox? _numFmtBox;
        private static readonly string[] NumFmtNames = { "Umum", "Angka", "Mata uang", "Persen", "Tanggal pendek", "Tanggal panjang", "Waktu", "Teks", "Kustom…" };

        /// <summary>Kotak "Format angka" di pita: menunjukkan format sel aktif, memilihnya mengubah seluruh pilihan.</summary>
        private ComboBox NumFmtBox()
        {
            var box = new ComboBox
            {
                DropDownStyle = ComboBoxStyle.DropDownList, Width = Theme.S(150), Font = Theme.FontBody(9f), FlatStyle = FlatStyle.System,
                AccessibleName = "Format angka", MaxDropDownItems = NumFmtNames.Length
            };
            box.Items.AddRange(NumFmtNames);
            box.SelectionChangeCommitted += (s, e) =>
            {
                int i = box.SelectedIndex;
                if (i == (int)SheetFormat.Kind.Custom) AskCustomNumFmt();
                else if (i >= 0) SetNumFmtSelection(NumFmtOf((SheetFormat.Kind)i));
                RefreshRibbon();   // dibatalkan: kembali menunjukkan format sel aktif
                if (!_docMode) _grid.Focus();
            };
            _ribbonTips.SetToolTip(box, "Format angka sel terpilih: mata uang, persen, tanggal, dll.");
            _numFmtBox = box;
            return box;
        }

        private string? NumFmtOf(SheetFormat.Kind kind) => kind switch
        {
            SheetFormat.Kind.Number => SheetFormat.Number,
            SheetFormat.Kind.Currency => SheetFormat.Currency(_currentCurrency),
            SheetFormat.Kind.Percent => SheetFormat.Percent,
            SheetFormat.Kind.ShortDate => SheetFormat.ShortDate,
            SheetFormat.Kind.LongDate => SheetFormat.LongDate,
            SheetFormat.Kind.Time => SheetFormat.Time,
            SheetFormat.Kind.Text => SheetFormat.Text,
            _ => null
        };

        private SheetCell? ActiveCellOrNull() =>
            _activeRow < _matrix.Count && _activeCol < _matrix[_activeRow].Count ? _matrix[_activeRow][_activeCol] : null;

        /// <summary>Format angka untuk seluruh pilihan (satu langkah urungkan); null = Umum.</summary>
        internal void SetNumFmtSelection(string? code)
        {
            if (_docMode) return;
            Edit(() => { foreach (var (r, c) in SelCells().ToList()) { EnsureCell(r, c); _matrix[r][c].NumFmt = code; } });
        }

        /// <summary>Tambah (+1) / kurangi (−1) desimal seperti Excel: kode baru dari sel aktif, berlaku ke seluruh pilihan.</summary>
        internal void AdjustDecimalsSelection(int delta)
        {
            if (_docMode || !_grid.EndEdit()) return;
            SetNumFmtSelection(SheetFormat.AdjustDecimals(ActiveCellOrNull()?.NumFmt, delta, CellNumber(_activeRow, _activeCol)));
        }

        /// <summary>Pemisah ribuan ("000"): 1500000 → 1.500.000, jumlah desimal tetap.</summary>
        internal void ThousandsSelection()
        {
            if (_docMode || !_grid.EndEdit()) return;
            SetNumFmtSelection(SheetFormat.WithGrouping(ActiveCellOrNull()?.NumFmt));
        }

        private void AskCustomNumFmt()
        {
            if (_docMode || !_grid.EndEdit()) return;
            const string help = "Kode format seperti di Excel. Di dalam kode, titik = desimal dan koma = pemisah ribuan; " +
                "tampilannya tetap memakai aturan Indonesia.\nContoh: #,##0.00 · \"Rp\"#,##0 · 0.0% · dd mmmm yyyy · #,##0;[Red]-#,##0";
            string value = ActiveCellOrNull()?.NumFmt ?? "General", prompt = help;
            while (true)
            {
                var text = Ui.AskText(this, "Format angka kustom", prompt, value: value);
                if (text == null) return;
                string code = text.Trim();
                if (code.Length == 0 || code.Equals("General", StringComparison.OrdinalIgnoreCase)) { SetNumFmtSelection(null); return; }
                // kode yang tidak dikenali Excel membuat berkas "diperbaiki" saat dibuka: minta diperbaiki di sini
                string? problem = code.Length > 255 ? "Kode terlalu panjang (maks. 255 karakter)."
                    : !SheetFormat.IsValidCode(code) ? "Kode ini tidak dikenali Excel. Teks tambahan ditulis di antara tanda kutip, mis. 0 \"kg\"."
                    : null;
                if (problem == null)
                {
                    SetNumFmtSelection(code);
                    Theme.Toast(this, "Contoh tampilan: " + SheetFormat.Display(CellNumber(_activeRow, _activeCol) ?? 1234567.891, code));
                    return;
                }
                value = code;
                prompt = problem + "\n\n" + help;
            }
        }

        /// <summary>
        /// Gaya .xlsx sel: gayanya sendiri, ditambah format dari angka berhias yang diketik apa adanya ("Rp 15.000",
        /// "1.500.000") agar setelah disimpan sebagai angka tetap tampil sama di Excel dan saat dibuka lagi.
        /// </summary>
        private SheetStyle ExportStyle(SheetCell c)
        {
            var st = c.Style;
            if (st.NumFmt == null && c.KeptFormula == null && SheetFormat.Infer(c.ValStr, _currentCurrency) is { } code) st = st with { NumFmt = code };
            return st;
        }

        /// <summary>Warna teks dari format angka sel ([Red] dsb.); null = tinta biasa.</summary>
        private Color? FormatInk(int r, int c)
        {
            if (r < 0 || r >= _matrix.Count || c < 0 || c >= _matrix[r].Count || _matrix[r][c].NumFmt is not { } code || code.IndexOf('[') < 0) return null;
            if (CellResult(r, c) is not double d) return null;
            SheetFormat.Display(d, code, out int? rgb);
            return rgb is int v ? Color.FromArgb(255, (v >> 16) & 0xFF, (v >> 8) & 0xFF, v & 0xFF) : null;
        }

        // ================= GARIS TEPI =================

        private enum BorderKind { Bottom, Top, Left, Right, None, All, Outside, ThickOutside, ThickBottom, DoubleBottom }

        private void ShowBorderMenu(Control anchor)
        {
            var menu = new ContextMenuStrip();
            void Add(string text, BorderKind kind) => menu.Items.Add(text, BorderIcon(kind), (s, e) => SetBorderSelection(kind));
            Add("Garis bawah", BorderKind.Bottom);
            Add("Garis atas", BorderKind.Top);
            Add("Garis kiri", BorderKind.Left);
            Add("Garis kanan", BorderKind.Right);
            menu.Items.Add(new ToolStripSeparator());
            Add("Tanpa garis", BorderKind.None);
            Add("Semua garis", BorderKind.All);
            Add("Garis luar", BorderKind.Outside);
            Add("Garis luar tebal", BorderKind.ThickOutside);
            menu.Items.Add(new ToolStripSeparator());
            Add("Garis bawah tebal", BorderKind.ThickBottom);
            Add("Garis bawah ganda", BorderKind.DoubleBottom);
            menu.Closed += (s, e) => BeginInvoke(new Action(() =>
            {
                foreach (ToolStripItem item in menu.Items) item.Image?.Dispose();
                menu.Dispose();
            }));
            menu.Show(anchor, new Point(0, anchor.Height + Theme.S(4)));
        }

        /// <summary>Ikon menu garis tepi seperti Excel: kotak 2×2 bertitik, sisi yang diberi garis digambar tegas.</summary>
        private static Bitmap BorderIcon(BorderKind kind)
        {
            int z = Theme.S(16);
            var bmp = new Bitmap(z, z);
            using var g = Graphics.FromImage(bmp);
            int a = 1, e = z - 2, mid = z / 2;
            using (var dot = new Pen(Theme.MUTED) { DashStyle = DashStyle.Dot })
            {
                g.DrawRectangle(dot, a, a, e - a, e - a);
                g.DrawLine(dot, mid, a, mid, e);
                g.DrawLine(dot, a, mid, e, mid);
            }
            float w = Math.Max(1f, (float)Math.Floor(Theme.Scale));
            using var ink = new Pen(Theme.TEXT, w);
            using var heavy = new Pen(Theme.TEXT, 2 * w);
            void Box(Pen p) => g.DrawRectangle(p, a, a, e - a, e - a);
            switch (kind)
            {
                case BorderKind.Bottom: g.DrawLine(ink, a, e, e, e); break;
                case BorderKind.Top: g.DrawLine(ink, a, a, e, a); break;
                case BorderKind.Left: g.DrawLine(ink, a, a, a, e); break;
                case BorderKind.Right: g.DrawLine(ink, e, a, e, e); break;
                case BorderKind.All: Box(ink); g.DrawLine(ink, mid, a, mid, e); g.DrawLine(ink, a, mid, e, mid); break;
                case BorderKind.Outside: Box(ink); break;
                case BorderKind.ThickOutside: Box(heavy); break;
                case BorderKind.ThickBottom: g.DrawLine(heavy, a, e - w / 2, e, e - w / 2); break;
                case BorderKind.DoubleBottom: g.DrawLine(ink, a, e, e, e); g.DrawLine(ink, a, e - 2 * w, e, e - 2 * w); break;
            }
            return bmp;
        }

        /// <summary>
        /// Garis tepi untuk rentang terpilih (satu langkah urungkan). Sisi sel tetangga yang menempel pada tepi yang diubah
        /// ikut dikosongkan, sehingga garis bersama tampil persis seperti pilihan (Excel juga begitu).
        /// </summary>
        private void SetBorderSelection(BorderKind kind)
        {
            if (_docMode || !_grid.EndEdit()) return;
            var rg = SelRange();
            int edge = kind switch
            {
                BorderKind.ThickOutside or BorderKind.ThickBottom => SheetBorder.MEDIUM,
                BorderKind.DoubleBottom => SheetBorder.DOUBLE,
                BorderKind.None => SheetBorder.NONE,
                _ => SheetBorder.THIN
            };
            bool top = kind is BorderKind.Top or BorderKind.All or BorderKind.Outside or BorderKind.ThickOutside or BorderKind.None;
            bool bottom = kind is BorderKind.Bottom or BorderKind.ThickBottom or BorderKind.DoubleBottom or BorderKind.All
                or BorderKind.Outside or BorderKind.ThickOutside or BorderKind.None;
            bool left = kind is BorderKind.Left or BorderKind.All or BorderKind.Outside or BorderKind.ThickOutside or BorderKind.None;
            bool right = kind is BorderKind.Right or BorderKind.All or BorderKind.Outside or BorderKind.ThickOutside or BorderKind.None;
            Edit(() =>
            {
                for (int r = rg.Top; r <= rg.Bottom; r++)
                    for (int c = rg.Left; c <= rg.Right; c++)
                    {
                        EnsureCell(r, c);
                        var cell = _matrix[r][c];
                        if (kind is BorderKind.All or BorderKind.None) { cell.Border = SheetBorder.All(edge); continue; }
                        int b = cell.Border;
                        if (top && r == rg.Top) b = SheetBorder.Set(b, SheetBorder.TOP, edge);
                        if (bottom && r == rg.Bottom) b = SheetBorder.Set(b, SheetBorder.BOTTOM, edge);
                        if (left && c == rg.Left) b = SheetBorder.Set(b, SheetBorder.LEFT, edge);
                        if (right && c == rg.Right) b = SheetBorder.Set(b, SheetBorder.RIGHT, edge);
                        cell.Border = b;
                    }
                void Clear(int r, int c, int side)
                {
                    if (r >= 0 && r < _matrix.Count && c >= 0 && c < _matrix[r].Count)
                        _matrix[r][c].Border = SheetBorder.Set(_matrix[r][c].Border, side, SheetBorder.NONE);
                }
                for (int c = rg.Left; c <= rg.Right; c++)
                {
                    if (top) Clear(rg.Top - 1, c, SheetBorder.BOTTOM);
                    if (bottom) Clear(rg.Bottom + 1, c, SheetBorder.TOP);
                }
                for (int r = rg.Top; r <= rg.Bottom; r++)
                {
                    if (left) Clear(r, rg.Left - 1, SheetBorder.RIGHT);
                    if (right) Clear(r, rg.Right + 1, SheetBorder.LEFT);
                }
            });
        }

        /// <summary>Garis tipis di semua sisi sel rentang (templat).</summary>
        private void BorderAll(int top, int left, int bottom, int right)
        {
            for (int r = top; r <= bottom; r++)
                for (int c = left; c <= right; c++) { EnsureCell(r, c); _matrix[r][c].Border = SheetBorder.All(SheetBorder.THIN); }
        }

        private int BorderAt(int r, int c) => r >= 0 && r < _matrix.Count && c >= 0 && c < _matrix[r].Count ? _matrix[r][c].Border : 0;

        /// <summary>
        /// Garis tepi yang digambar sel (r,c): sisi kanan &amp; bawahnya (gaya yang lebih tebal dari sel ini atau tetangga yang
        /// menempel), sisi kiri hanya di kolom A dan sisi atas hanya di baris 1, sehingga garis bersama tidak dobel. Di sel
        /// gabungan hanya sisi di tepi luar gabungan.
        /// </summary>
        private (int L, int T, int R, int B) EdgesOf(int r, int c, CellRange? merge)
        {
            int own = BorderAt(r, c);
            int right = SheetBorder.Heavier(SheetBorder.Get(own, SheetBorder.RIGHT), SheetBorder.Get(BorderAt(r, c + 1), SheetBorder.LEFT));
            int bottom = SheetBorder.Heavier(SheetBorder.Get(own, SheetBorder.BOTTOM), SheetBorder.Get(BorderAt(r + 1, c), SheetBorder.TOP));
            int left = c == 0 ? SheetBorder.Get(own, SheetBorder.LEFT) : 0;
            int top = r == 0 ? SheetBorder.Get(own, SheetBorder.TOP) : 0;
            if (merge is { } m)
            {
                if (c != m.Right) right = 0;
                if (r != m.Bottom) bottom = 0;
                if (c != m.Left) left = 0;
                if (r != m.Top) top = 0;
            }
            return (left, top, right, bottom);
        }

        private static bool HasEdges((int L, int T, int R, int B) e) => (e.L | e.T | e.R | e.B) != 0;

        private static void PaintEdges(Graphics g, Rectangle bounds, (int L, int T, int R, int B) e)
        {
            var old = g.SmoothingMode;
            g.SmoothingMode = SmoothingMode.None;
            if (e.R != 0) PaintEdge(g, bounds, SheetBorder.RIGHT, e.R);
            if (e.B != 0) PaintEdge(g, bounds, SheetBorder.BOTTOM, e.B);
            if (e.L != 0) PaintEdge(g, bounds, SheetBorder.LEFT, e.L);
            if (e.T != 0) PaintEdge(g, bounds, SheetBorder.TOP, e.T);
            g.SmoothingMode = old;
        }

        /// <summary>Satu sisi di dalam batas sel (piksel layar): tipis 1, sedang 2, tebal 3, ganda dua garis berjarak.</summary>
        private static void PaintEdge(Graphics g, Rectangle b, int side, int style)
        {
            int unit = Math.Max(1, (int)Math.Floor(Theme.Scale));
            Rectangle Band(int w) => side switch
            {
                SheetBorder.RIGHT => new Rectangle(b.Right - w, b.Top, w, b.Height),
                SheetBorder.BOTTOM => new Rectangle(b.Left, b.Bottom - w, b.Width, w),
                SheetBorder.LEFT => new Rectangle(b.Left, b.Top, w, b.Height),
                _ => new Rectangle(b.Left, b.Top, b.Width, w),
            };
            Color ink = style == SheetBorder.HAIR ? Color.FromArgb(0x9E, 0x9E, 0x9E) : Theme.PAPER_INK;
            using var br = new SolidBrush(ink);
            switch (style)
            {
                case SheetBorder.MEDIUM: g.FillRectangle(br, Band(2 * unit)); break;
                case SheetBorder.THICK: g.FillRectangle(br, Band(3 * unit)); break;
                case SheetBorder.DOUBLE:
                {
                    g.FillRectangle(br, Band(unit));
                    var inner = Band(3 * unit);
                    g.FillRectangle(br, side switch
                    {
                        SheetBorder.RIGHT => new Rectangle(inner.Left, inner.Top, unit, inner.Height),
                        SheetBorder.BOTTOM => new Rectangle(inner.Left, inner.Top, inner.Width, unit),
                        SheetBorder.LEFT => new Rectangle(inner.Right - unit, inner.Top, unit, inner.Height),
                        _ => new Rectangle(inner.Left, inner.Bottom - unit, inner.Width, unit),
                    });
                    break;
                }
                case SheetBorder.DOTTED or SheetBorder.DASHED:
                {
                    var band = Band(unit);
                    using var pen = new Pen(ink, unit) { DashStyle = style == SheetBorder.DOTTED ? DashStyle.Dot : DashStyle.Dash };
                    float mid = unit / 2f;
                    if (side is SheetBorder.LEFT or SheetBorder.RIGHT) g.DrawLine(pen, band.Left + mid, band.Top, band.Left + mid, band.Bottom);
                    else g.DrawLine(pen, band.Left, band.Top + mid, band.Right, band.Top + mid);
                    break;
                }
                default: g.FillRectangle(br, Band(unit)); break;   // tipis & rambut
            }
        }
    }
}
