using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Text;
using System.Globalization;
using System.Linq;

namespace DepupOfficeDesktop.Core
{
    /// <summary>
    /// Tata letak lembar kerja untuk dicetak — port 1:1 <c>SheetLayout.kt</c> (Android 4.3). Semua baris &amp; kolom berisi ikut:
    /// lebar kolom mengikuti isi (26–190 pt, teks panjang dibungkus maks. 8 baris); A4 tegak bila muat, sedikit lebih lebar →
    /// tegak diperkecil, lebih lebar → mendatar (diperkecil sampai 75%), masih tidak muat → kolom dibagi ke beberapa halaman;
    /// baris judul kolom (baris pertama yang tebal) diulang di tiap halaman lanjutan. Satuan pt pada skala 100%.
    /// </summary>
    public static class SheetLayout
    {
        /// <summary>
        /// <paramref name="Align"/>: 0 otomatis (angka kanan, teks kiri), 1 kiri, 2 tengah, 3 kanan (Android HAlign).
        /// <paramref name="Border"/>: garis tepi sel (<see cref="SheetBorder"/>). <paramref name="Ink"/>: warna teks (format angka
        /// [Red] atau warna huruf sel); kosong = tinta biasa. <paramref name="Scale"/>: ukuran huruf relatif terhadap huruf bawaan
        /// buku kerja, <paramref name="FontName"/>: jenis huruf sel (null = huruf cetak bawaan), <paramref name="VertAlign"/>:
        /// perataan tegak (<see cref="VAlign"/>).
        /// </summary>
        public sealed record Cell(string Text, bool Bold = false, bool Num = false, Color Fill = default, int Align = 0,
            bool Italic = false, bool Underline = false, bool Strike = false, int Border = 0, Color Ink = default,
            float Scale = 1f, string? FontName = null, int VertAlign = 0)
        {
            public FontStyle Style => (Bold ? FontStyle.Bold : 0) | (Italic ? FontStyle.Italic : 0) | (Underline ? FontStyle.Underline : 0) | (Strike ? FontStyle.Strikeout : 0);
            /// <summary>Tinggi satu baris teks sel ini (pt).</summary>
            public float LineH => LINE * Math.Clamp(Scale, 0.4f, 8f);
        }

        /// <summary>
        /// <paramref name="Widths"/> = lebar kolom dari editor (pt; 0 = disembunyikan) — null: lebar mengikuti isi.
        /// <paramref name="Merges"/> = sel gabungan (teks sel kiri-atas mengisi seluruh area).
        /// <paramref name="RowHeights"/> = tinggi baris khusus dari editor (pt Excel; 0 = disembunyikan) — baris lain setinggi isinya.
        /// </summary>
        public sealed record Grid(string Name, IReadOnlyList<IReadOnlyList<Cell>> Rows, float[]? Widths = null, IReadOnlyList<CellRange>? Merges = null,
            IReadOnlyDictionary<int, float>? RowHeights = null)
        {
            public CellRange? MergeAt(int r, int c)
            {
                if (Merges != null) foreach (var m in Merges) if (m.Contains(r, c)) return m;
                return null;
            }
        }

        public const int ALIGN_AUTO = HAlign.AUTO, ALIGN_LEFT = HAlign.LEFT, ALIGN_CENTER = HAlign.CENTER, ALIGN_RIGHT = HAlign.RIGHT;

        public delegate float Measure(string text, bool bold);
        /// <summary>Lebar teks dengan huruf sel (jenis, ukuran, gaya).</summary>
        public delegate float MeasureCell(string text, Cell cell);

        /// <summary>Tinggi baris cetak per pt tinggi baris Excel: baris bawaan 15 pt = satu baris teks cetak.</summary>
        public const float ROW_PT = (LINE + 2 * PAD_Y) / 15f;

        /// <summary>
        /// Perataan tegak yang tampak: di baris setinggi satu baris teks semuanya di tengah (seperti Excel, teks memenuhi
        /// baris); di baris lebih tinggi TOP ke atas, CENTER di tengah, otomatis/BOTTOM ke bawah.
        /// </summary>
        public static int EffectiveVAlign(int vertAlign, bool tallRow) =>
            !tallRow ? VAlign.CENTER : vertAlign switch { VAlign.TOP => VAlign.TOP, VAlign.CENTER => VAlign.CENTER, _ => VAlign.BOTTOM };

        public const float FONT = 9f, LINE = 11.5f, PAD_X = 5f, PAD_Y = 4f, MIN_W = 26f, MAX_W = 190f;
        public const int MAX_LINES = 8;
        public const float MARGIN = 36f, TITLE_H = 36f, BAND_H = 16f, FOOT_H = 22f, A4_W = 595f, A4_H = 842f, MIN_SCALE = 0.75f;

        public sealed record Page(int Grid, bool Landscape, float Scale, IReadOnlyList<int> Cols, IReadOnlyList<int> Rows, bool Title, int Band, int Bands);

        public sealed record Plan(IReadOnlyList<Page> Pages, IReadOnlyList<float[]> ColW, IReadOnlyList<float[]> RowH,
            IReadOnlyList<List<List<List<string>>>> Lines, IReadOnlyList<int?> Header);

        private const string ELLIPSIS = "…";

        /// <summary>Bungkus per kata ke lebar <paramref name="w"/>; kata terlalu panjang dipotong per huruf; maks. 8 baris.</summary>
        public static List<string> Wrap(string text, float w, bool bold, Measure m) => Wrap(text, w, s => m(s, bold));

        private static List<string> Wrap(string text, float w, Func<string, float> width)
        {
            Func<string, bool, float> m = (s, _) => width(s);
            const bool bold = false;
            var output = new List<string>();
            if (text.Length == 0) return output;
            foreach (var para in text.Replace("\r", "").Split('\n'))
            {
                if (para.Length == 0) { output.Add(""); continue; }
                string line = "";
                foreach (var word in para.Split(' '))
                {
                    var cand = line.Length == 0 ? word : line + " " + word;
                    if (m(cand, bold) <= w) { line = cand; continue; }
                    if (line.Length > 0) { output.Add(line); line = ""; }
                    var rest = word;
                    while (rest.Length > 0 && m(rest, bold) > w)
                    {
                        int k = rest.Length - 1;
                        while (k > 1 && m(rest[..k], bold) > w) k--;
                        output.Add(rest[..k]); rest = rest[k..];
                    }
                    line = rest;
                }
                output.Add(line);
            }
            if (output.Count <= MAX_LINES) return output;
            var keep = output.Take(MAX_LINES).ToList();
            var last = keep[MAX_LINES - 1];
            while (last.Length > 0 && m(last + ELLIPSIS, bold) > w) last = last[..^1];
            keep[MAX_LINES - 1] = last + ELLIPSIS;
            return keep;
        }

        /// <summary>0 → A, 25 → Z, 26 → AA.</summary>
        public static string ColName(int i)
        {
            int n = i + 1;
            var sb = new System.Text.StringBuilder();
            while (n > 0) { int r = (n - 1) % 26; sb.Insert(0, (char)('A' + r)); n = (n - 1) / 26; }
            return sb.ToString();
        }

        public static Plan MakePlan(IReadOnlyList<Grid> grids, Measure m) => PlanCells(grids, (t, c) => m(t, c.Bold) * Math.Clamp(c.Scale, 0.4f, 8f));

        /// <summary>Tata letak dengan pengukur per sel (jenis &amp; ukuran huruf sel).</summary>
        public static Plan PlanCells(IReadOnlyList<Grid> grids, MeasureCell m)
        {
            var pages = new List<Page>();
            var colWs = new List<float[]>(); var rowHs = new List<float[]>();
            var linesAll = new List<List<List<List<string>>>>(); var headers = new List<int?>();
            for (int gi = 0; gi < grids.Count; gi++)
            {
                var g = grids[gi];
                int lastRow = -1, lastCol = -1, firstRow = -1;
                for (int r = 0; r < g.Rows.Count; r++)
                    for (int c = 0; c < g.Rows[r].Count; c++)
                        if (!string.IsNullOrWhiteSpace(g.Rows[r][c].Text) || g.Rows[r][c].Fill.A > 0)
                        {
                            if (firstRow < 0) firstRow = r;
                            lastRow = r; lastCol = Math.Max(lastCol, c);
                        }
                if (g.Merges != null) foreach (var mg in g.Merges) if (mg.Top <= lastRow) lastCol = Math.Max(lastCol, mg.Right);
                int nCols = lastCol + 1;
                Cell? At(int r, int c) => r < g.Rows.Count && c < g.Rows[r].Count ? g.Rows[r][c] : null;
                var colW = new float[Math.Max(nCols, 0)];
                for (int c = 0; c < nCols; c++)
                {
                    if (g.Widths != null)
                    {
                        float w = c < g.Widths.Length ? g.Widths[c] : 48f;
                        colW[c] = w <= 0f ? 0f : Math.Clamp(w, MIN_W / 2, MAX_W * 3);
                        continue;
                    }
                    float widest = 0;
                    for (int r = 0; r <= lastRow; r++)
                    {
                        var cell = At(r, c);
                        if (cell == null || g.MergeAt(r, c) != null) continue;
                        foreach (var p in cell.Text.Split('\n')) widest = Math.Max(widest, m(p, cell));
                    }
                    colW[c] = Math.Clamp(widest + 2 * PAD_X, MIN_W, MAX_W);
                }
                var lines = new List<List<List<string>>>();
                for (int r = 0; r <= lastRow; r++)
                {
                    var row = new List<List<string>>();
                    for (int c = 0; c < nCols; c++)
                    {
                        var cell = At(r, c);
                        var mg = g.MergeAt(r, c);
                        if (cell == null || string.IsNullOrWhiteSpace(cell.Text) || colW[c] <= 0f) row.Add(new List<string>());
                        else if (mg is { } a && !a.IsAnchor(r, c)) row.Add(new List<string>());
                        else if (mg is { } b)
                        {
                            float span = 0;
                            for (int k = b.Left; k <= Math.Min(b.Right, nCols - 1); k++) span += colW[k];
                            row.Add(Wrap(cell.Text, span - 2 * PAD_X, s => m(s, cell)));
                        }
                        else row.Add(Wrap(cell.Text, colW[c] - 2 * PAD_X, s => m(s, cell)));
                    }
                    lines.Add(row);
                }
                var rowH = new float[Math.Max(lastRow + 1, 0)];
                for (int r = 0; r <= lastRow; r++)
                {
                    // tinggi khusus dari editor (0 = baris disembunyikan); selain itu setinggi isi terbanyak/huruf terbesar
                    if (g.RowHeights != null && g.RowHeights.TryGetValue(r, out float custom)) { rowH[r] = custom <= 0f ? 0f : custom * ROW_PT; continue; }
                    float textH = LINE;
                    for (int c = 0; c < nCols; c++)
                    {
                        if (g.MergeAt(r, c) is { } mg && mg.Bottom > mg.Top) continue;   // gabungan beberapa baris: tidak menambah tinggi satu baris
                        if (lines[r][c].Count == 0) continue;
                        var cell = At(r, c);
                        textH = Math.Max(textH, lines[r][c].Count * (cell?.LineH ?? LINE));
                    }
                    rowH[r] = textH + 2 * PAD_Y;
                }
                // baris judul kolom: baris berisi pertama yang semua isinya tebal (dan masih ada baris sesudahnya)
                int? header = null;
                if (firstRow >= 0 && firstRow < lastRow)
                {
                    var filled = g.Rows[firstRow].Where(x => !string.IsNullOrWhiteSpace(x.Text)).ToList();
                    if (filled.Count > 0 && filled.All(x => x.Bold)) header = firstRow;
                }
                colWs.Add(colW); rowHs.Add(rowH); linesAll.Add(lines); headers.Add(header);

                float total = colW.Sum();
                float availP = A4_W - 2 * MARGIN, availL = A4_H - 2 * MARGIN;
                (bool land, float scale) = total <= availP ? (false, 1f)
                    : total <= availP / 0.9f ? (false, availP / total)
                    : total <= availL ? (true, 1f)
                    : total * MIN_SCALE <= availL ? (true, availL / total)
                    : (true, MIN_SCALE);
                float width = (land ? availL : availP) / scale;
                float height = ((land ? A4_W : A4_H) - 2 * MARGIN - FOOT_H) / scale;
                var bands = new List<List<int>>();
                var cur = new List<int>(); float used = 0;
                for (int c = 0; c < nCols; c++)
                {
                    if (colW[c] <= 0f) continue;   // kolom tersembunyi
                    if (cur.Count > 0 && used + colW[c] > width + 0.01f) { bands.Add(cur); cur = new List<int>(); used = 0; }
                    cur.Add(c); used += colW[c];
                }
                if (cur.Count > 0 || bands.Count == 0) bands.Add(cur);

                if (firstRow < 0) { pages.Add(new Page(gi, land, scale, Array.Empty<int>(), Array.Empty<int>(), true, 0, 1)); continue; }
                for (int bi = 0; bi < bands.Count; bi++)
                {
                    var cols = bands[bi];
                    var rows = new List<int>(); float y = 0; bool first = true;
                    float Avail(bool firstOfGrid) => height - (firstOfGrid ? TITLE_H : 0) - (bands.Count > 1 ? BAND_H : 0);
                    void Close()
                    {
                        pages.Add(new Page(gi, land, scale, cols, rows, first && bi == 0, bi, bands.Count));
                        first = false; rows = new List<int>(); y = 0;
                    }
                    for (int r = firstRow; r <= lastRow; r++)
                    {
                        float h = rowH[r];
                        if (h <= 0f) continue;   // baris disembunyikan
                        bool isFirstPage = first && bi == 0;
                        if (rows.Count > 0 && y + h > Avail(isFirstPage) && rows.Any(x => x != header))
                        {
                            Close();
                            if (header is int hd && r != hd) { rows.Add(hd); y += rowH[hd]; }
                        }
                        rows.Add(r); y += h;
                    }
                    if (rows.Count > 0) Close();
                }
            }
            return new Plan(pages, colWs, rowHs, linesAll, headers);
        }

        /// <summary>Angka (termasuk Rp, %, pemisah ribuan) → rata kanan saat dicetak.</summary>
        public static bool LooksNumeric(string s)
        {
            var t = s.Trim();
            if (t.Length == 0) return false;
            t = t.Replace("Rp", "", StringComparison.OrdinalIgnoreCase).Replace("%", "").Replace(" ", "").Replace(".", "").Replace(",", "");
            if (t.StartsWith("-") || t.StartsWith("+")) t = t[1..];
            return t.Length > 0 && t.All(char.IsDigit);
        }

        /// <summary>
        /// Warna latar sel di editor (bisa ikut tema gelap) → warna cetak yang selalu muda (Android SheetPrint.printFill).
        /// Putih/transparan = tanpa latar.
        /// </summary>
        public static Color PrintFill(Color bg)
        {
            if (bg.A == 0 || (bg.R >= 0xF5 && bg.G >= 0xF5 && bg.B >= 0xF5)) return default;
            return bg.B > bg.R + 24 && bg.B > bg.G + 8 ? Color.FromArgb(0xE6, 0xED, 0xFF) : Color.FromArgb(0xED, 0xED, 0xED);
        }

        /// <summary>Lembar kerja string + baris tebal → grid tata letak.</summary>
        public static Grid FromRows(string name, IReadOnlyList<IReadOnlyList<string>> rows, ISet<int>? boldRows = null)
        {
            var g = new List<IReadOnlyList<Cell>>();
            for (int r = 0; r < rows.Count; r++)
            {
                bool bold = boldRows?.Contains(r) ?? false;
                g.Add(rows[r].Select(v => new Cell(v ?? "", bold, LooksNumeric(v ?? ""), bold ? Color.FromArgb(0xED, 0xED, 0xED) : default)).ToList());
            }
            // tanpa info tebal: baris pertama dianggap judul kolom bila semuanya teks (seperti tampilan editor)
            if (boldRows == null && g.Count > 1 && g[0].Any(c => !string.IsNullOrWhiteSpace(c.Text)) && g[0].All(c => !c.Num))
                g[0] = g[0].Select(c => c with { Bold = true, Fill = Color.FromArgb(0xED, 0xED, 0xED) }).ToList();
            return new Grid(name, g);
        }

        // ------------------------------------------------------------------ menggambar (padanan SheetPrint.kt)

        private static readonly Color Ink = Color.FromArgb(0x1A, 0x1A, 0x1A), MutedC = Color.FromArgb(0x6B, 0x6B, 0x6B), GridC = Color.FromArgb(0xBD, 0xBD, 0xBD);

        /// <summary>Lembar tata letak siap gambar (font &amp; pengukur di-cache).</summary>
        public sealed class Doc : IDisposable
        {
            public readonly string Title;
            public readonly IReadOnlyList<Grid> Grids;
            public readonly Plan Plan;
            private readonly Font _regular = new("Segoe UI", FONT, GraphicsUnit.World);
            private readonly Font _bold = new("Segoe UI", FONT, FontStyle.Bold, GraphicsUnit.World);
            /// <summary>Huruf isi sel per gaya (miring/garis bawah/coret), dibuat saat pertama dipakai.</summary>
            private readonly Dictionary<FontStyle, Font> _cellFonts = new();
            private Font CellFont(FontStyle st)
            {
                if (st == FontStyle.Regular) return _regular;
                if (st == FontStyle.Bold) return _bold;
                if (!_cellFonts.TryGetValue(st, out var f)) _cellFonts[st] = f = new Font("Segoe UI", FONT, st, GraphicsUnit.World);
                return f;
            }
            /// <summary>Huruf sel dengan jenis &amp; ukuran sendiri (huruf yang tidak terpasang diganti Windows).</summary>
            private readonly Dictionary<(string, int, FontStyle), Font> _namedFonts = new();
            private Font CellFont(Cell c)
            {
                float scale = Math.Clamp(c.Scale, 0.4f, 8f);
                if (c.FontName == null && Math.Abs(scale - 1f) < 0.01f) return CellFont(c.Style);
                var key = (c.FontName ?? "Segoe UI", (int)Math.Round(scale * 100), c.Style);
                if (!_namedFonts.TryGetValue(key, out var f))
                {
                    try { f = new Font(key.Item1, FONT * scale, c.Style, GraphicsUnit.World); }
                    catch (ArgumentException) { f = new Font("Segoe UI", FONT * scale, c.Style, GraphicsUnit.World); }   // jenis tanpa gaya itu
                    _namedFonts[key] = f;
                }
                return f;
            }
            private readonly Font _title = new("Segoe UI", 14f, FontStyle.Bold, GraphicsUnit.World);
            private readonly Font _sub = new("Segoe UI", 8.5f, GraphicsUnit.World);
            private readonly Font _foot = new("Segoe UI", 8f, GraphicsUnit.World);
            private readonly Bitmap _mbmp = new(1, 1);
            private readonly Graphics _mg;
            private readonly StringFormat _fmt = (StringFormat)StringFormat.GenericTypographic.Clone();
            private readonly string _date = DateTime.Now.ToString("d MMM yyyy", new CultureInfo("id-ID"));

            public Doc(string title, IReadOnlyList<Grid> grids)
            {
                Title = title; Grids = grids;
                _fmt.FormatFlags |= StringFormatFlags.MeasureTrailingSpaces | StringFormatFlags.NoWrap;
                _mg = Graphics.FromImage(_mbmp);
                _mg.PageUnit = GraphicsUnit.Point;
                _mg.TextRenderingHint = TextRenderingHint.AntiAlias;
                Plan = PlanCells(grids, (t, c) => Width(t, CellFont(c)));
            }

            private float Width(string t, Font f) => t.Length == 0 ? 0 : _mg.MeasureString(t, f, int.MaxValue, _fmt).Width;

            public int Count => Plan.Pages.Count;

            /// <summary>Garis kisi tabel (pengaturan lembar); tanpa garis, judul kolom tetap dipisah garis tipis.</summary>
            public bool Gridlines { get; set; } = true;

            /// <summary>Ukuran halaman (pt).</summary>
            public SizeF PageSize(int i) => Plan.Pages[i].Landscape ? new SizeF(A4_H, A4_W) : new SizeF(A4_W, A4_H);

            private string Ellipsize(string t, Font f, float w)
            {
                if (Width(t, f) <= w) return t;
                var s = t;
                while (s.Length > 0 && Width(s + "…", f) > w) s = s[..^1];
                return s + "…";
            }

            /// <summary>Gambar halaman <paramref name="pi"/> pada <paramref name="g"/>; (0,0)-(pw,ph) dalam pt sesudah transformasi pemanggil.</summary>
            public void Draw(Graphics g, int pi, bool? gridlinesOverride = null)
            {
                bool gridlines = gridlinesOverride ?? Gridlines;
                var pg = Plan.Pages[pi];
                var size = PageSize(pi);
                float pw = size.Width, ph = size.Height;
                g.TextRenderingHint = TextRenderingHint.AntiAlias;
                g.SmoothingMode = SmoothingMode.None;
                using var inkB = new SolidBrush(Ink);
                using var mutedB = new SolidBrush(MutedC);
                using var gridP = new Pen(GridC, 0.5f);
                var grid = Grids[pg.Grid];
                var foot = Ellipsize($"{Title} · Halaman {pi + 1} dari {Count}", _foot, pw - 2 * MARGIN);
                float fw = Width(foot, _foot);
                g.DrawString(foot, _foot, mutedB, (pw - fw) / 2f, ph - MARGIN / 2f - 8f, _fmt);
                var state = g.Save();
                g.TranslateTransform(MARGIN, MARGIN);
                g.ScaleTransform(pg.Scale, pg.Scale);
                float avail = (pw - 2 * MARGIN) / pg.Scale;
                float y = 0;
                const float asc = FONT * 1.33f;   // tinggi baris Segoe UI
                if (pg.Title)
                {
                    g.DrawString(Ellipsize(Title, _title, avail), _title, inkB, 0, 0, _fmt);
                    var sub = string.Join(" · ", new[] { Grids.Count > 1 || grid.Name != Title ? grid.Name : "", _date }.Where(s => !string.IsNullOrWhiteSpace(s)));
                    g.DrawString(Ellipsize(sub, _sub, avail), _sub, mutedB, 0, 20, _fmt);
                    y += TITLE_H;
                }
                if (pg.Bands > 1 && pg.Cols.Count > 0)
                {
                    string a = ColName(pg.Cols[0]), b = ColName(pg.Cols[^1]);
                    g.DrawString($"Kolom {(a == b ? a : a + "–" + b)} · bagian {pg.Band + 1} dari {pg.Bands}", _sub, mutedB, 0, y + 1, _fmt);
                    y += BAND_H;
                }
                if (pg.Rows.Count == 0) g.DrawString("Lembar ini kosong.", _sub, mutedB, 0, y + 2, _fmt);
                var colW = Plan.ColW[pg.Grid]; var rowH = Plan.RowH[pg.Grid]; var lines = Plan.Lines[pg.Grid];
                var header = Plan.Header[pg.Grid];
                // posisi kolom & baris di halaman ini (untuk sel gabungan)
                var colX = new Dictionary<int, float>(); float tableW = 0;
                foreach (int col in pg.Cols) { colX[col] = tableW; tableW += colW[col]; }
                var rowY = new Dictionary<int, float>(); { float yy = y; foreach (int r in pg.Rows) { rowY[r] = yy; yy += rowH[r]; } }
                const float singleRow = LINE + 2 * PAD_Y + 0.5f;
                foreach (int r in pg.Rows)
                {
                    float h = rowH[r], ry = rowY[r];
                    foreach (int col in pg.Cols)
                    {
                        float x = colX[col], w = colW[col];
                        var mg = grid.MergeAt(r, col);
                        // tertutup sel gabungan: bila sel kiri-atasnya tidak di halaman ini, sel digambar sendiri-sendiri
                        if (mg is { } cov && !cov.IsAnchor(r, col) && rowY.ContainsKey(cov.Top) && colX.ContainsKey(cov.Left)) continue;
                        float cw = w, chh = h;
                        if (mg is { } a && a.IsAnchor(r, col))
                        {
                            cw = 0; for (int k = a.Left; k <= a.Right; k++) if (colX.ContainsKey(k)) cw += colW[k];
                            chh = 0; for (int k = a.Top; k <= a.Bottom; k++) if (rowY.ContainsKey(k)) chh += rowH[k];
                        }
                        var cell = col < grid.Rows[r].Count ? grid.Rows[r][col] : null;
                        if (cell != null && cell.Fill.A > 0) { using var fb = new SolidBrush(cell.Fill); g.FillRectangle(fb, x, ry, cw, chh); }
                        if (gridlines) g.DrawRectangle(gridP, x, ry, cw, chh);
                        var ls = col < lines[r].Count ? lines[r][col] : null;
                        if (cell != null && ls is { Count: > 0 })
                        {
                            var f = CellFont(cell);
                            float lineH = cell.LineH, cellAsc = asc * Math.Clamp(cell.Scale, 0.4f, 8f);
                            float textH = ls.Count * lineH;
                            float top = EffectiveVAlign(cell.VertAlign, chh > singleRow) switch
                            {
                                VAlign.TOP => ry + PAD_Y,
                                VAlign.BOTTOM => ry + Math.Max(PAD_Y, chh - PAD_Y - textH),
                                _ => ry + (chh > textH + 2 * PAD_Y ? (chh - textH) / 2f : PAD_Y)
                            };
                            int align = cell.Align is ALIGN_LEFT or ALIGN_CENTER or ALIGN_RIGHT ? cell.Align : cell.Num ? ALIGN_RIGHT : ALIGN_LEFT;
                            var st = g.Save();
                            g.IntersectClip(new RectangleF(x, ry, cw, chh));
                            using var cellInk = cell.Ink.A > 0 ? new SolidBrush(cell.Ink) : null;
                            for (int li = 0; li < ls.Count; li++)
                            {
                                float ty = top + li * lineH + (lineH - cellAsc) / 2f;
                                float tw = Width(ls[li], f);
                                float tx = align switch
                                {
                                    ALIGN_RIGHT => x + cw - PAD_X - tw,
                                    ALIGN_CENTER => x + (cw - tw) / 2f,
                                    _ => x + PAD_X
                                };
                                g.DrawString(ls[li], f, cellInk ?? inkB, tx, ty, _fmt);
                            }
                            g.Restore(st);
                        }
                    }
                    // tanpa garis kisi: judul kolom tetap dipisah garis tipis
                    if (!gridlines && r == header) g.DrawLine(gridP, 0, ry + h, tableW, ry + h);
                }
                // garis tepi sel di atas isi & garis kisi; sisi di dalam sel gabungan tidak digambar
                foreach (int r in pg.Rows)
                    foreach (int col in pg.Cols)
                    {
                        var cell = col < grid.Rows[r].Count ? grid.Rows[r][col] : null;
                        if (cell == null || cell.Border == 0) continue;
                        var mg = grid.MergeAt(r, col);
                        float x = colX[col], ry = rowY[r], w = colW[col], h = rowH[r];
                        for (int side = 0; side < 4; side++)
                        {
                            int style = SheetBorder.Get(cell.Border, side);
                            if (style == SheetBorder.NONE) continue;
                            if (mg is { } m && (side == SheetBorder.LEFT && col > m.Left || side == SheetBorder.TOP && r > m.Top
                                || side == SheetBorder.RIGHT && col < m.Right || side == SheetBorder.BOTTOM && r < m.Bottom)) continue;
                            if (side == SheetBorder.LEFT) DrawEdge(g, style, x, ry, x, ry + h, true);
                            else if (side == SheetBorder.TOP) DrawEdge(g, style, x, ry, x + w, ry, false);
                            else if (side == SheetBorder.RIGHT) DrawEdge(g, style, x + w, ry, x + w, ry + h, true);
                            else DrawEdge(g, style, x, ry + h, x + w, ry + h, false);
                        }
                    }
                g.Restore(state);
            }

            /// <summary>Satu sisi garis tepi (pt): tipis 0,75 · sedang 1,5 · tebal 2,25 · ganda dua garis 0,5.</summary>
            private static void DrawEdge(Graphics g, int style, float x1, float y1, float x2, float y2, bool vertical)
            {
                if (style == SheetBorder.DOUBLE)
                {
                    using var thin = new Pen(Ink, 0.5f);
                    const float d = 0.9f;
                    if (vertical) { g.DrawLine(thin, x1 - d, y1, x2 - d, y2); g.DrawLine(thin, x1 + d, y1, x2 + d, y2); }
                    else { g.DrawLine(thin, x1, y1 - d, x2, y2 - d); g.DrawLine(thin, x1, y1 + d, x2, y2 + d); }
                    return;
                }
                using var pen = new Pen(style == SheetBorder.HAIR ? MutedC : Ink,
                    style switch { SheetBorder.MEDIUM => 1.5f, SheetBorder.THICK => 2.25f, SheetBorder.HAIR => 0.5f, _ => 0.75f });
                if (style == SheetBorder.DOTTED) pen.DashStyle = DashStyle.Dot;
                else if (style == SheetBorder.DASHED) pen.DashStyle = DashStyle.Dash;
                g.DrawLine(pen, x1, y1, x2, y2);
            }

            /// <summary>Render halaman ke bitmap putih (pratinjau / cetak raster).</summary>
            public Bitmap Render(int pi, int maxDim)
            {
                var s = PageSize(pi);
                float k = maxDim / Math.Max(s.Width, s.Height);
                var bmp = new Bitmap(Math.Max(1, (int)(s.Width * k)), Math.Max(1, (int)(s.Height * k)));
                using var g = Graphics.FromImage(bmp);
                g.Clear(Color.White);
                g.PageUnit = GraphicsUnit.Pixel;
                g.ScaleTransform(k, k);
                Draw(g, pi);
                return bmp;
            }

            public void Dispose()
            {
                foreach (var f in _cellFonts.Values) f.Dispose();
                foreach (var f in _namedFonts.Values) f.Dispose();
                _regular.Dispose(); _bold.Dispose(); _title.Dispose(); _sub.Dispose(); _foot.Dispose();
                _mg.Dispose(); _mbmp.Dispose(); _fmt.Dispose();
            }
        }
    }
}
