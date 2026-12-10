using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using DepupOfficeDesktop.Controls;
using DepupOfficeDesktop.Core;
using DepupOfficeDesktop.Core.Office;

namespace DepupOfficeDesktop.Forms
{
    // Editor Word: membangun tampilan dari model, termasuk tabel besar yang dipecah per bagian. Bagian lain kelas ini ada di DocEditorForm*.cs.
    public partial class DocEditorForm
    {
        // ================================================================ membangun tampilan dari model
        /// <summary>
        /// Bangun ulang kontrol dari model; posisi gulir dipertahankan. <paramref name="keepHeights"/>: tinggi blok yang sudah
        /// diketahui dipakai lagi sebagai perkiraan (dikali rasio zoom); 0 = lebar teks berubah, perkirakan ulang semuanya.
        /// </summary>
        private void RebuildDocument(EPara? focusPara = null, int caret = 0, float keepHeights = 1f)
        {
            _loadingUi = true;
            try
            {
                if (_vp.ContainsFocus) ActiveControl = null;   // fokus tidak berpindah-pindah ke kotak yang sedang dibuang
                _current = null;
                _labels = _doc.ListLabels();
                SetPaper();
                _vp.Reset(keepHeights);
            }
            finally { _loadingUi = false; }
            UpdateStatus();
            var target = focusPara ?? DocOrderParas().FirstOrDefault();
            if (target == null) return;
            void FocusTarget() { if (!IsDisposed) GoToParagraph(target, caret); }
            if (IsHandleCreated) BeginInvoke(new Action(FocusTarget));
            else
            {
                // dipanggil dari konstruktor: jendela belum ada → fokuskan saat pertama tampil
                void OnShown(object? s, EventArgs e) { Shown -= OnShown; FocusTarget(); }
                Shown += OnShown;
            }
        }

        private Control MakeUnitControl(object u)
        {
            bool was = _loadingUi;
            _loadingUi = true;
            try { return u is TablePart tp ? new TableHost(this, tp) : MakeBlock((EBlock)u); }
            finally { _loadingUi = was; }
        }

        private Control MakeBlock(EBlock b) => b switch
        {
            EPara p => new ParaHost(this, p, _doc.Body, null, null, TextWidthPx),
            ETable t => new TableHost(this, new TablePart(t, 0, t.Rows.Count)),   // tidak terjadi: tabel tampil per bagian
            EImage im => MakeImageBlock(im),
            EBreak br => MakeBreakBlock(br),
            _ => new Panel { Width = TextWidthPx, Height = Theme.S(20), BackColor = Color.White }
        };

        private Control MakeImageBlock(EImage im)
        {
            var host = new Panel { Width = TextWidthPx, BackColor = Color.White, Margin = new Padding(0, Theme.S(4), 0, Theme.S(4)), Tag = im };
            try
            {
                // salin ke bitmap sendiri: gambar dari Image.FromStream butuh alirannya tetap terbuka selama dipakai
                Bitmap img;
                using (var ms = new MemoryStream(im.Bytes))
                using (var raw = Image.FromStream(ms))
                    img = new Bitmap(raw);
                var (w, h) = ImageBlockSize(im, img.Width, img.Height);
                var pb = new PictureBox { Image = img, SizeMode = PictureBoxSizeMode.Zoom, Size = new Size(w, h), Location = new Point((TextWidthPx - w) / 2, 0), Cursor = Cursors.Hand };
                pb.Disposed += (s, e) => img.Dispose();
                host.Height = h;
                host.Controls.Add(pb);
                pb.ContextMenuStrip = BlockMenu(pb, im, "gambar");
            }
            catch { host.Height = Theme.S(30); }
            return host;
        }

        private Control MakeBreakBlock(EBreak br)
        {
            var l = new Label { Width = TextWidthPx, Height = Theme.S(22), Margin = Padding.Empty, BackColor = Color.White, Text = "──────── Pemisah halaman ────────", TextAlign = ContentAlignment.MiddleCenter, ForeColor = Theme.PAPER_MUTED, Font = Theme.FontBody(8.5f), Tag = br };
            l.ContextMenuStrip = BlockMenu(l, br, "pemisah halaman");
            return l;
        }

        /// <summary>Menu "Hapus" gambar / pemisah halaman; ikut dibuang bersama kontrolnya.</summary>
        private ContextMenuStrip BlockMenu(Control owner, EBlock b, string what)
        {
            var m = new ContextMenuStrip();
            // dijalankan setelah menu tertutup: kontrol pemilik menu ikut dibuang saat bloknya dihapus
            m.Items.Add("Hapus " + what, null, (s, e) => BeginInvoke(new Action(() => DeleteBlock(b))));
            owner.Disposed += (s, e) => m.Dispose();
            return m;
        }

        private void DeleteBlock(EBlock b)
        {
            int i = _doc.Body.IndexOf(b);
            if (i < 0) return;
            Snapshot();
            _doc.Body.RemoveAt(i);
            MarkDirty();
            _vp.Sync();
            RefreshLabels();
            var near = _doc.Body.Skip(i).OfType<EPara>().FirstOrDefault() ?? _doc.Body.Take(i).OfType<EPara>().LastOrDefault();
            if (near != null) GoToParagraph(near);
        }

        /// <summary>Perkiraan tinggi satuan tampilan yang belum dibuatkan kontrol (dikoreksi begitu tampil).</summary>
        private int EstimateUnit(object u)
        {
            switch (u)
            {
                case EPara p: return EstimatePara(p, TextWidthPx, body: true);
                case TablePart tp: return EstimatePart(tp);
                case EImage im: return ImageBlockSize(im, im.WPx, im.HPx).H + Theme.S(8);
                case EBreak: return Theme.S(22);
                default: return Theme.S(20);
            }
        }

        /// <summary>Tinggi area teks halaman dalam piksel layar: batas tinggi gambar, seperti Word.</summary>
        internal int PageTextHeightPx => Math.Max(Theme.S(100), Px(Page.TextHeight));

        /// <summary>
        /// Kotak paragraf paling tinggi: kontrol setinggi ribuan baris melewati batas koordinat jendela dan tergambar di tempat
        /// yang salah. Paragraf body yang lebih tinggi menjadi kotak setinggi layar yang isinya ikut gulir dokumen
        /// (<see cref="WindowedBoxHeight"/>); di sel tabel menjadi area teks dengan bilah gulir sendiri (<see cref="TextAreaHeight"/>).
        /// </summary>
        internal int MaxBoxHeight => Theme.S(12000);

        /// <summary>Tinggi area teks untuk isi sel tabel yang melewati <see cref="MaxBoxHeight"/>.</summary>
        internal int TextAreaHeight => Math.Max(Theme.S(200), (_vp?.ClientSize.Height ?? Theme.S(600)) - Theme.S(48));

        /// <summary>Tinggi kotak paragraf body yang melewati <see cref="MaxBoxHeight"/>: setinggi layar, ditambah sedikit di atas dan di bawahnya.</summary>
        internal int WindowedBoxHeight => Math.Max(Theme.S(200), _vp?.ClientSize.Height ?? Theme.S(600)) + 2 * DocViewport.WindowSlack;

        /// <summary>Ukuran gambar blok di kertas: selebar pecahan lebar teks, paling tinggi setinggi area teks halaman.</summary>
        private (int W, int H) ImageBlockSize(EImage im, int pxW, int pxH)
        {
            double w = TextWidthPx * Math.Clamp(im.WidthFrac, EImage.MinWidthFrac, 1f), h = w * pxH / Math.Max(1, pxW);
            int maxH = PageTextHeightPx;
            if (h > maxH) { w *= maxH / h; h = maxH; }
            return (Math.Max(1, (int)w), Math.Max(1, (int)h));
        }

        /// <summary>Pecahan lebar teks untuk gambar baru: dikecilkan bila gambar akan lebih tinggi dari area teks halaman.</summary>
        private float FitImageFrac(float frac, int pxW, int pxH)
        {
            double h = TextWidthPx * frac * pxH / Math.Max(1, pxW);
            if (h > PageTextHeightPx) frac = (float)(frac * PageTextHeightPx / h);
            return Math.Clamp(frac, EImage.MinWidthFrac, 1f);
        }

        /// <param name="body">Paragraf body: setinggi isinya walau ribuan baris (kotaknya ikut gulir dokumen); isi sel tabel
        /// setinggi area teks bila melewati <see cref="MaxBoxHeight"/>.</param>
        internal int EstimatePara(EPara p, int width, bool body = false)
        {
            int textH = LayoutText(p, width, null) + 2;   // kotak 2 piksel lebih tinggi dari isinya (ParaBox.FitHeight)
            if (textH > MaxBoxHeight && !body) textH = TextAreaHeight;
            int h = textH;
            foreach (var im in p.Images)
            {
                int w = im.Cx > 0 ? (int)(im.Cx / 12700.0 * 96 / 72 * PxScale) : (int)(120 * PxScale);
                int ih = im.Cy > 0 ? (int)(im.Cy / 12700.0 * 96 / 72 * PxScale) : w;
                if (w > width && w > 0) ih = (int)(ih * (double)width / w);
                h += Math.Clamp(ih, 8, PageTextHeightPx) + 4;
            }
            if (p.HasObject) h += Theme.S(18);
            return Math.Max(h, MinBoxHeight(p));
        }

        /// <summary>
        /// Tinggi paling rendah kotak paragraf ini, seperti ParaBox.FitHeight: 1,1 × tinggi huruf kotaknya (kotak paragraf
        /// kosong memakai huruf paragraf itu, kotak lain huruf area kertas).
        /// </summary>
        internal int MinBoxHeight(EPara p)
        {
            var boxFont = p.Text.Length == 0 ? ParaBox.MakeFont(_doc.RunBase(p.Pf).Over(p.Fmts.FirstOrDefault()), _zoom) : _vp?.Font ?? Font;
            return (int)(boxFont.Height * 1.1);
        }

        // ================================================================ satuan tampilan: tabel besar dipecah per bagian
        private readonly Dictionary<ETable, TablePart[]> _parts = new(ReferenceEqualityComparer.Instance);
        private List<object> _units = new();
        private EBlock[] _unitsOf = Array.Empty<EBlock>();
        private bool _unitsStale = true;

        /// <summary>
        /// Isi kertas sebagai satuan tampilan: blok body apa adanya, kecuali tabel yang diganti bagian-bagiannya. Disusun ulang
        /// hanya bila body berubah (dibandingkan per referensi) atau ada tabel yang perlu dipecah ulang.
        /// </summary>
        private IReadOnlyList<object> Units()
        {
            var body = _doc.Body;
            if (!_unitsStale && _unitsOf.Length == body.Count)
            {
                int i = 0;
                while (i < body.Count && ReferenceEquals(body[i], _unitsOf[i])) i++;
                if (i == body.Count) return _units;
            }
            var units = new List<object>(body.Count);
            var keep = new Dictionary<ETable, TablePart[]>(ReferenceEqualityComparer.Instance);
            foreach (var b in body)
            {
                if (b is not ETable t) { units.Add(b); continue; }
                if (!keep.TryGetValue(t, out var parts))
                {
                    parts = _parts.TryGetValue(t, out var old) ? old : SplitTable(t);
                    keep[t] = parts;
                }
                units.AddRange(parts);
            }
            _parts.Clear();
            foreach (var (t, parts) in keep) _parts[t] = parts;
            _units = units;
            _unitsOf = body.ToArray();
            _unitsStale = false;
            return _units;
        }

        /// <summary>Bagian tampilan tabel ini (untuk uji dan navigasi).</summary>
        internal IReadOnlyList<TablePart> PartsOf(ETable t)
        {
            Units();
            return _parts.TryGetValue(t, out var parts) ? parts : Array.Empty<TablePart>();
        }

        /// <summary>Susunan tabel berubah (baris/kolom, atau paragraf sel di baris yang dipotong): bagian-bagiannya disusun ulang.</summary>
        internal void RebuildTable(ETable t)
        {
            _parts.Remove(t);
            _unitsStale = true;
            _vp.Sync();
        }

        /// <summary>Potongan bagian tabel sudah tidak cocok dengan isi sel: disusun ulang setelah pesan ini, kursor dipertahankan.</summary>
        internal void RequestTableResplit(ETable t)
        {
            if (!IsHandleCreated) { _parts.Remove(t); _unitsStale = true; return; }
            BeginInvoke(new Action(() =>
            {
                if (IsDisposed || !_doc.Body.Contains(t)) return;
                var cur = _current is { IsDisposed: false } c && ReferenceEquals(c.Table, t) ? c : null;
                var para = cur?.Para; int caret = cur?.SelectionStart ?? 0;
                RebuildTable(t);
                if (para != null && cur!.IsDisposed) GoToParagraph(para, caret);
            }));
        }

        /// <summary>
        /// Pecah tabel menjadi bagian tampilan. Tabel biasa tetap satu bagian (tampil persis seperti sebelumnya); tabel besar
        /// dipecah per beberapa baris, dan baris yang lebih tinggi dari ±2 layar dipotong per rentang paragraf.
        /// </summary>
        private TablePart[] SplitTable(ETable t)
        {
            int n = t.Rows.Count;
            if (n == 0) return new[] { new TablePart(t, 0, 0) };
            // sel kosong diberi paragraf kosong lebih dulu (seperti saat digambar), agar batas potongan selalu berupa paragraf
            foreach (var row in t.Rows)
                foreach (var cell in row.Cells)
                    if (!cell.VCont && cell.Paras.Count == 0) cell.Paras.Add(EPara.Blank(-1, new ParaFmt()));
            var colX = ColumnX(t);
            var rowH = new int[n];
            int total = 0, cells = 0, tallest = 0;
            for (int r = 0; r < n; r++)
            {
                rowH[r] = EstimateRow(t, r, colX);
                total += rowH[r];
                cells += t.Rows[r].Cells.Count;
                tallest = Math.Max(tallest, rowH[r]);
            }
            int sliceAbove = Theme.S(2400);
            if (total <= Theme.S(1600) && cells <= 160 && tallest <= sliceAbove) return new[] { new TablePart(t, 0, n) };
            int bandPx = Theme.S(240), bandCells = 24;   // bagian kecil: tiap kali menggulir hanya sedikit sel yang dibuat
            var parts = new List<TablePart>();
            for (int r = 0; r < n;)
            {
                if (rowH[r] > sliceAbove) { parts.AddRange(SliceRow(t, r, colX)); r++; continue; }
                int r0 = r, acc = 0, cc = 0;
                while (r < n && rowH[r] <= sliceAbove && (r == r0 || (acc + rowH[r] <= bandPx && cc + t.Rows[r].Cells.Count <= bandCells)))
                {
                    acc += rowH[r];
                    cc += t.Rows[r].Cells.Count;
                    r++;
                }
                parts.Add(new TablePart(t, r0, r));
            }
            return parts.ToArray();
        }

        /// <summary>
        /// Potong baris yang sangat tinggi per ±1 layar. Tiap sel dipotong di paragraf pertama yang mulai di bawah batas, jadi
        /// paragraf tidak pernah terbelah; batas yang tidak memajukan sel mana pun dilewati.
        /// </summary>
        private List<TablePart> SliceRow(ETable t, int r, int[] colX)
        {
            var row = t.Rows[r];
            int cn = row.Cells.Count, step = Theme.S(900), height = 0, col = 0;
            var tops = new int[cn][];
            for (int ci = 0; ci < cn; ci++)
            {
                var cell = row.Cells[ci];
                int span = Math.Max(1, cell.Span), w = CellTextWidth(colX, col, span);
                col += span;
                if (cell.VCont) { tops[ci] = Array.Empty<int>(); continue; }
                tops[ci] = new int[cell.Paras.Count];
                int y = cell.Locked ? Theme.S(18) : 0;
                for (int i = 0; i < cell.Paras.Count; i++) { tops[ci][i] = y; y += EstimatePara(cell.Paras[i], w); }
                height = Math.Max(height, y);
            }
            var starts = new List<int[]> { new int[cn] };   // per potongan: indeks paragraf pertamanya di tiap sel
            var cur = starts[0];
            for (int y = step; y < height; y += step)
            {
                var next = new int[cn];
                bool advances = false, remains = false;
                for (int ci = 0; ci < cn; ci++)
                {
                    int k = cur[ci];
                    while (k < tops[ci].Length && tops[ci][k] < y) k++;
                    next[ci] = k;
                    advances |= k > cur[ci];
                    remains |= k < tops[ci].Length;
                }
                if (!advances || !remains) continue;
                starts.Add(next);
                cur = next;
            }
            EPara? At(int ci, int k) => k < tops[ci].Length ? row.Cells[ci].Paras[k] : null;
            var parts = new List<TablePart>(starts.Count);
            for (int m = 0; m < starts.Count; m++)
            {
                var from = new EPara?[cn];
                var to = new EPara?[cn];
                for (int ci = 0; ci < cn; ci++)
                {
                    from[ci] = At(ci, starts[m][ci]);
                    to[ci] = m + 1 < starts.Count ? At(ci, starts[m + 1][ci]) : null;
                }
                parts.Add(new TablePart(t, r, m, starts.Count, from, to));
            }
            return parts;
        }

        /// <summary>Batas kolom tabel di kertas (piksel), dikecilkan seperlunya agar muat selebar teks halaman.</summary>
        internal int[] ColumnX(ETable t)
        {
            int cols = t.Grid.Count > 0 ? t.Grid.Count : Math.Max(1, t.Rows.Count == 0 ? 1 : t.Rows.Max(r => r.Cells.Sum(c => Math.Max(1, c.Span))));
            var grid = t.Grid.Count > 0 ? t.Grid : Enumerable.Repeat(2000, cols).ToList();
            double k = Math.Min(1.0, TextWidthPx / (double)Math.Max(1, Px(Math.Max(1, grid.Sum()))));
            var x = new int[grid.Count + 1];
            for (int i = 0; i < grid.Count; i++) x[i + 1] = x[i] + (int)(Px(grid[i]) * k);
            return x;
        }

        /// <summary>Lebar teks sel yang mulai di kolom <paramref name="col"/> selebar <paramref name="span"/> kolom.</summary>
        internal int CellTextWidth(int[] colX, int col, int span)
        {
            int x0 = colX[Math.Min(col, colX.Length - 1)], x1 = colX[Math.Min(col + span, colX.Length - 1)];
            return Math.Max(20, x1 - x0 - CellPadX * 2);
        }

        /// <summary>
        /// Jarak isi sel dari tepi kiri/kanan: 108 twip seperti tabel Word (tblCellMar bawaan) dan ikut zoom, jadi baris di sel
        /// terpenggal di tempat yang sama dengan Word dan hasil cetak pada zoom berapa pun.
        /// </summary>
        internal int CellPadX => Math.Max(2, Px(108));

        /// <summary>Jarak isi sel dari tepi atas/bawah: 0 seperti Word (ruang di atas huruf sudah ada di tinggi barisnya).</summary>
        internal const int CellPadY = 0;

        private int EstimateCell(ECell cell, int width, int from, int to)
        {
            int h = cell.Locked && from == 0 ? Theme.S(18) : 0;
            for (int i = from; i < to && i < cell.Paras.Count; i++) h += EstimatePara(cell.Paras[i], width);
            return h;
        }

        private int EstimateRow(ETable t, int r, int[] colX)
        {
            int h = 22, col = 0;
            foreach (var cell in t.Rows[r].Cells)
            {
                int span = Math.Max(1, cell.Span);
                if (!cell.VCont) h = Math.Max(h, EstimateCell(cell, CellTextWidth(colX, col, span), 0, cell.Paras.Count) + CellPadY * 2);
                col += span;
            }
            return h;
        }

        private int EstimatePart(TablePart tp)
        {
            var t = tp.Table;
            var colX = ColumnX(t);
            int h = 0;
            if (!tp.IsSlice)
                for (int r = tp.Row0; r < Math.Min(tp.Row1, t.Rows.Count); r++) h += EstimateRow(t, r, colX);
            else if (tp.Row0 < t.Rows.Count)
            {
                var row = t.Rows[tp.Row0];
                int col = 0;
                for (int ci = 0; ci < row.Cells.Count; ci++)
                {
                    var cell = row.Cells[ci];
                    int span = Math.Max(1, cell.Span);
                    if (!cell.VCont && tp.Range(ci, cell, out int from, out int to)) h = Math.Max(h, EstimateCell(cell, CellTextWidth(colX, col, span), from, to));
                    col += span;
                }
                h += (tp.Slice == 0 ? CellPadY : 0) + (tp.Slice == tp.Slices - 1 ? CellPadY : 0);
            }
            return Math.Max(1, h + (tp.Last ? 1 + 4 : 0) + (tp.First ? 2 : 0));
        }

        /// <summary>Kotak paragraf yang sedang punya kontrol (di sekitar layar), urut dokumen.</summary>
        internal IEnumerable<ParaBox> AllBoxes()
        {
            foreach (var c in _vp.LiveControls())
            {
                if (c is ParaHost { Box: { } box }) yield return box;
                else if (c is TableHost th) foreach (var b in th.Boxes().ToList()) yield return b;
            }
        }
    }
}
