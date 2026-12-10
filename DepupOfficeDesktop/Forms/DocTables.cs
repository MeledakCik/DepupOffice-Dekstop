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
    // =================================================================================================
    // Bagian tabel: beberapa baris utuh, atau potongan satu baris yang sangat tinggi
    // =================================================================================================
    /// <summary>
    /// Bagian tabel yang menjadi satu kontrol di kertas. Tabel biasa cukup satu bagian; tabel besar dipecah per beberapa
    /// baris, dan baris yang sangat tinggi (mis. tabel tata letak 1×1 berisi seluruh dokumen) dipotong per rentang paragraf.
    /// Dengan begitu tabel ribuan baris tidak membuat ribuan kotak sekaligus, dan tidak ada kontrol yang melewati batas
    /// koordinat jendela.
    /// </summary>
    internal sealed class TablePart
    {
        public readonly ETable Table;
        /// <summary>Baris [Row0, Row1).</summary>
        public readonly int Row0, Row1;
        /// <summary>Potongan ke berapa dari baris <see cref="Row0"/> (0 sampai <see cref="Slices"/> − 1); baris utuh: 0 dari 1.</summary>
        public readonly int Slice, Slices;
        // per sel baris yang dipotong: paragraf pertama potongan ini dan paragraf pertama potongan berikutnya (null = akhir sel)
        private readonly EPara?[]? _from, _to;

        public TablePart(ETable table, int row0, int row1)
        {
            Table = table; Row0 = row0; Row1 = row1; Slice = 0; Slices = 1;
        }

        public TablePart(ETable table, int row, int slice, int slices, EPara?[] from, EPara?[] to)
        {
            Table = table; Row0 = row; Row1 = row + 1; Slice = slice; Slices = slices; _from = from; _to = to;
        }

        public bool IsSlice => Slices > 1;
        /// <summary>Bagian pertama tabel: jarak atas tabel ada di sini.</summary>
        public bool First => Row0 == 0 && Slice == 0;
        /// <summary>Bagian terakhir tabel: garis bawah dan jarak bawah tabel ada di sini.</summary>
        public bool Last => Row1 >= Table.Rows.Count && Slice == Slices - 1;

        /// <summary>
        /// Rentang paragraf sel ke-<paramref name="ci"/> baris <see cref="Row0"/> yang tampil di bagian ini. false = potongan
        /// sudah tidak cocok dengan isi sel (paragraf batasnya terhapus): perlu disusun ulang.
        /// </summary>
        public bool Range(int ci, ECell cell, out int from, out int to)
        {
            from = 0; to = cell.Paras.Count;
            if (!IsSlice || _from == null || _to == null || ci >= _from.Length) return true;
            int a = _from[ci] is { } f ? IndexOf(cell.Paras, f) : cell.Paras.Count;
            int b = _to[ci] is { } t ? IndexOf(cell.Paras, t) : cell.Paras.Count;
            if (a < 0 || b < a) { from = to = cell.Paras.Count; return false; }
            from = a; to = b;
            return true;
        }

        private static int IndexOf(List<EPara> list, EPara p)
        {
            for (int i = 0; i < list.Count; i++) if (ReferenceEquals(list[i], p)) return i;
            return -1;
        }
    }

    // =================================================================================================
    // Tabel: sel berisi paragraf yang bisa diedit, garis tepi digambar sendiri
    // =================================================================================================
    internal sealed class TableHost : Panel
    {
        private sealed record CellBox(ECell Cell, CellPanel Panel, int Col, int Span);

        private readonly DocEditorForm _ed;
        private readonly ETable _t;
        /// <summary>Baris (atau potongan baris) tabel yang digambar kontrol ini.</summary>
        public readonly TablePart Part;
        private readonly List<List<CellBox>> _rows = new();
        private bool _layoutPending;
        private int[] _colX = Array.Empty<int>();

        public TableHost(DocEditorForm ed, TablePart part)
        {
            _ed = ed; Part = part; _t = part.Table;
            // sel diletakkan sendiri (DoLayout): tata letak bawaan WinForms tidak perlu berjalan setiap kali tinggi satu sel
            // berubah, dan itu yang paling mahal saat ratusan sel dibuat sambil menggulir
            SuspendLayout();
            DoubleBuffered = true; BackColor = Color.White; Cursor = Cursors.IBeam;
            Margin = new Padding(0, part.First ? 2 : 0, 0, part.Last ? 4 : 0);
            Width = ed.TextWidthPx;
            Build();
            DoLayout();
        }

        /// <summary>Kotak paragraf yang sudah dibuat (isi sel lain masih digambar tanpa kotak).</summary>
        public IEnumerable<ParaBox> Boxes()
        {
            foreach (var h in Hosts()) if (h.Box is { } b) yield return b;
        }

        /// <summary>Semua paragraf sel di bagian ini, urut baris lalu sel.</summary>
        public IEnumerable<ParaHost> Hosts()
        {
            foreach (var row in _rows) foreach (var c in row) foreach (Control k in c.Panel.Controls) if (k is ParaHost ph) yield return ph;
        }

        public ParaHost? HostOf(EPara p) => Hosts().FirstOrDefault(h => ReferenceEquals(h.Para, p));

        /// <summary>Paragraf sel di bawah titik ini (koordinat bagian tabel), atau yang terdekat di sel itu.</summary>
        public ParaHost? HostAt(Point pt)
        {
            for (int i = 0; i < _rows.Count && i + 1 < _rowY.Count; i++)
            {
                if (pt.Y >= _rowY[i + 1] && i + 2 < _rowY.Count) continue;
                foreach (var c in _rows[i])
                {
                    int x1 = _colX[Math.Min(c.Col + c.Span, _colX.Length - 1)];
                    if (pt.X >= x1 && !ReferenceEquals(c, _rows[i][^1])) continue;
                    return c.Cell.VCont ? null : c.Panel.HostAt(new Point(pt.X - c.Panel.Left, pt.Y - c.Panel.Top));
                }
            }
            return null;
        }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            base.OnMouseDown(e);
            HostAt(e.Location)?.TakeMouseDown(this, e);
        }

        private void Build()
        {
            _colX = _ed.ColumnX(_t);
            Width = Math.Max(_colX[^1] + 1, 40);
            bool stale = false;
            for (int ri = Part.Row0; ri < Math.Min(Part.Row1, _t.Rows.Count); ri++)
            {
                var row = _t.Rows[ri];
                var cells = new List<CellBox>(row.Cells.Count);
                int col = 0;
                for (int ci = 0; ci < row.Cells.Count; ci++)
                {
                    var cell = row.Cells[ci];
                    int span = Math.Max(1, cell.Span);
                    int w = _ed.CellTextWidth(_colX, col, span);
                    Color? fill = cell.Fill is { } f ? ParaBox.ColorOf(f, Color.White) : null;
                    var panel = new CellPanel(fill ?? Color.White);
                    if (!cell.VCont)
                    {
                        if (cell.Locked && Part.Slice == 0)
                            panel.Controls.Add(new Label
                            {
                                Text = "⊞ berisi tabel di dalam sel — teks bisa diedit, susunan tabel dalamnya tetap utuh saat disimpan",
                                AutoSize = true, MaximumSize = new Size(w, 0), ForeColor = Theme.PAPER_MUTED, Font = Theme.FontBody(8f), Margin = new Padding(0, 0, 0, 4)
                            });
                        if (cell.Paras.Count == 0 && !Part.IsSlice) cell.Paras.Add(EPara.Blank(-1, new ParaFmt()));
                        if (!Part.Range(ci, cell, out int from, out int to)) stale = true;
                        for (int i = from; i < to; i++)
                        {
                            panel.Controls.Add(new ParaHost(_ed, cell.Paras[i], cell.Paras, _t, cell, w, paint: true, fill: fill));
                        }
                    }
                    panel.SizeChanged += (s, e) => RequestLayout();
                    Controls.Add(panel);
                    cells.Add(new CellBox(cell, panel, col, span));
                    col += span;
                }
                _rows.Add(cells);
            }
            if (stale) _ed.RequestTableResplit(_t);
        }

        protected override void OnCreateControl()
        {
            base.OnCreateControl();
            DoLayout();   // semua kotak teks sudah dibuat dan digambar: tinggi bagian ini langsung benar
        }

        private void RequestLayout()
        {
            if (_layoutPending || !IsHandleCreated) { if (!IsHandleCreated) DoLayout(); return; }
            _layoutPending = true;
            BeginInvoke(new Action(() => { _layoutPending = false; if (!IsDisposed) DoLayout(); }));
        }

        private readonly List<int> _rowY = new();

        // potongan baris: jarak dalam sel hanya di atas potongan pertama dan di bawah potongan terakhir, agar isi sel menyambung
        private int PadTop => Part.Slice == 0 ? DocEditorForm.CellPadY : 0;
        private int PadBottom => Part.Slice == Part.Slices - 1 ? DocEditorForm.CellPadY : 0;

        private void DoLayout()
        {
            _rowY.Clear();
            int y = 0, minH = Part.IsSlice ? 0 : 22;
            foreach (var cells in _rows)
            {
                _rowY.Add(y);
                int h = minH;
                foreach (var c in cells) if (!c.Cell.VCont) h = Math.Max(h, c.Panel.Height + PadTop + PadBottom);
                int padX = _ed.CellPadX;
                foreach (var c in cells) c.Panel.Location = new Point(_colX[Math.Min(c.Col, _colX.Length - 1)] + padX, y + PadTop);
                y += h;
            }
            _rowY.Add(y);
            // garis bawah baris terakhir milik bagian ini hanya untuk bagian terakhir; bagian berikutnya menggambar garis atasnya
            Height = Math.Max(1, y + (Part.Last ? 1 : 0));
            Invalidate();
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            var g = e.Graphics;
            using var pen = new Pen(_t.Bordered ? Color.FromArgb(60, 60, 60) : Color.FromArgb(200, 205, 215)) { DashStyle = _t.Bordered ? System.Drawing.Drawing2D.DashStyle.Solid : System.Drawing.Drawing2D.DashStyle.Dot };
            bool top = Part.Slice == 0, bottom = Part.Slice == Part.Slices - 1;
            for (int i = 0; i < _rows.Count && i + 1 < _rowY.Count; i++)
            {
                int ri = Part.Row0 + i;
                var next = ri + 1 < _t.Rows.Count ? _t.Rows[ri + 1] : null;
                int y0 = _rowY[i], y1 = _rowY[i + 1];
                foreach (var c in _rows[i])
                {
                    int x0 = _colX[Math.Min(c.Col, _colX.Length - 1)], x1 = _colX[Math.Min(c.Col + c.Span, _colX.Length - 1)];
                    if (c.Cell.Fill is { } f) { using var b = new SolidBrush(ParaBox.ColorOf(f, Color.White)); g.FillRectangle(b, x0, y0, x1 - x0, y1 - y0); }
                    // sel gabungan vertikal: tanpa garis atas agar tampak menyatu dengan sel di atasnya
                    if (top && !c.Cell.VCont) g.DrawLine(pen, x0, y0, x1, y0);
                    g.DrawLine(pen, x0, y0, x0, y1);
                    g.DrawLine(pen, x1, y0, x1, y1);
                    if (bottom && !ContinuesBelow(next, c.Col)) g.DrawLine(pen, x0, y1, x1, y1);
                }
            }
            // isi sel yang panelnya tanpa jendela (semua paragrafnya masih digambar tanpa kotak)
            IntPtr hdc = IntPtr.Zero;
            try
            {
                foreach (var cells in _rows)
                    foreach (var c in cells)
                    {
                        if (c.Panel.Shown || c.Panel.Controls.Count == 0 || !c.Panel.Bounds.IntersectsWith(e.ClipRectangle)) continue;
                        if (hdc == IntPtr.Zero) hdc = g.GetHdc();
                        c.Panel.PaintParas(hdc, c.Panel.Left, c.Panel.Top, e.ClipRectangle);
                    }
            }
            finally { if (hdc != IntPtr.Zero) g.ReleaseHdc(hdc); }
        }

        /// <summary>Sel yang mulai di kolom ini pada baris berikutnya adalah lanjutan sel gabungan vertikal.</summary>
        private static bool ContinuesBelow(ERow? next, int col)
        {
            if (next == null) return false;
            int c = 0;
            foreach (var cell in next.Cells)
            {
                if (c == col) return cell.VCont;
                if (c > col) return false;
                c += Math.Max(1, cell.Span);
            }
            return false;
        }
    }

    // =================================================================================================
    // Isi satu sel tabel
    // =================================================================================================
    /// <summary>
    /// Isi satu sel tabel: paragraf disusun dari atas ke bawah menurut urutannya, dan tinggi panel mengikuti isinya. Sama
    /// seperti FlowLayoutPanel, tetapi tanpa mesin tata letak WinForms yang ikut berjalan setiap kali satu kotak berubah tinggi.
    /// </summary>
    internal sealed class CellPanel : Panel
    {
        /// <param name="back">Warna sel: latar panel tidak tembus pandang, karena teks yang digambar sendiri tidak ikut
        /// tergeser saat WinForms menggambar latar induk untuk anak yang tembus pandang.</param>
        public CellPanel(Color back)
        {
            SuspendLayout();
            Margin = Padding.Empty; Padding = Padding.Empty; BackColor = back;
            Size = new Size(1, 0);
            Cursor = Cursors.IBeam;
            DoubleBuffered = true;
            Visible = false;   // jendelanya dibuat hanya bila ada anak yang butuh jendela (ShowWindow)
        }

        /// <summary>
        /// Panel punya jendela: ada kotak teks yang sudah dibuat atau label. Selama tidak, panel ini hanya mengatur letak
        /// paragrafnya dan isinya digambar tabel induknya: ratusan sel tabel tanpa satu jendela pun.
        /// </summary>
        public bool Shown { get; private set; }

        public void ShowWindow()
        {
            if (Shown) return;
            Shown = true;
            Visible = true;
        }

        /// <summary>Gambar paragraf anak yang masih tanpa kotak, dengan pojok kiri atas panel ini di (ox, oy) pada <paramref name="hdc"/>.</summary>
        public void PaintParas(IntPtr hdc, int ox, int oy, Rectangle clip)
        {
            foreach (Control c in Controls)
                if (c is ParaHost { Box: null } ph && clip.IntersectsWith(new Rectangle(ox + ph.Left, oy + ph.Top, ph.Width, ph.Height)))
                    ph.PaintText(hdc, ox + ph.Left, oy + ph.Top);
        }

        /// <summary>Paragraf anak di titik ini (koordinat panel), atau yang terdekat: di atas paragraf pertama / di bawah yang terakhir.</summary>
        public ParaHost? HostAt(Point pt)
        {
            ParaHost? last = null;
            foreach (Control c in Controls)
            {
                if (c is not ParaHost ph) continue;
                if (pt.Y < ph.Bottom) return ph;
                last = ph;
            }
            return last;
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            IntPtr hdc = IntPtr.Zero;
            try
            {
                foreach (Control c in Controls)
                {
                    if (c is not ParaHost { Box: null } ph || !e.ClipRectangle.IntersectsWith(ph.Bounds)) continue;
                    if (hdc == IntPtr.Zero) hdc = e.Graphics.GetHdc();
                    ph.PaintText(hdc, ph.Left, ph.Top);
                }
            }
            finally { if (hdc != IntPtr.Zero) e.Graphics.ReleaseHdc(hdc); }
        }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            base.OnMouseDown(e);
            // di atas paragraf yang masih digambar tanpa kotak (kotak yang sudah ada menerima kliknya sendiri)
            if (HostAt(e.Location) is { Box: null } ph) ph.TakeMouseDown(this, e);
        }

        /// <summary>Sisipkan kotak paragraf tepat di bawah <paramref name="after"/>.</summary>
        public void InsertAfter(Control c, Control after)
        {
            Controls.Add(c);
            Controls.SetChildIndex(c, Controls.GetChildIndex(after) + 1);
            Stack();
        }

        protected override void OnControlAdded(ControlEventArgs e)
        {
            base.OnControlAdded(e);
            if (e.Control is { } c)
            {
                c.SizeChanged += ChildSized;
                if (c is not ParaHost { Box: null }) ShowWindow();
            }
            Stack();
        }

        protected override void OnControlRemoved(ControlEventArgs e)
        {
            base.OnControlRemoved(e);
            if (e.Control is { } c) c.SizeChanged -= ChildSized;
            Stack();
        }

        private void ChildSized(object? sender, EventArgs e) => Stack();

        /// <summary>Susun anak-anak dari atas ke bawah sesuai urutannya, lalu sesuaikan ukuran panel.</summary>
        public void Stack()
        {
            int y = 0, w = 1;
            bool movedPainted = false;
            foreach (Control c in Controls)
            {
                y += c.Margin.Top;
                if (c.Left != c.Margin.Left || c.Top != y)
                {
                    c.Location = new Point(c.Margin.Left, y);
                    movedPainted |= c is ParaHost { Box: null };
                }
                y += c.Height + c.Margin.Bottom;
                w = Math.Max(w, c.Margin.Left + c.Width + c.Margin.Right);
            }
            if (Width != w || Height != y) Size = new Size(w, y);
            if (movedPainted && Shown) Invalidate();   // paragraf tanpa jendela tidak menggambar ulang dirinya sendiri
        }
    }
}
