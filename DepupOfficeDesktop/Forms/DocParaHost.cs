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
    // Paragraf: wadah (label daftar + kotak teks + gambar)
    // =================================================================================================
    internal sealed class ParaHost : Panel, IWindowedBlock
    {
        private readonly DocEditorForm _ed;
        public readonly EPara Para;
        /// <summary>
        /// Kotak teks paragraf. null = paragraf sel tabel yang masih digambar dari tata letaknya oleh panel sel / tabel
        /// induknya, tanpa jendela sama sekali; kotaknya dibuat <see cref="Realize"/> saat sel diklik, dituju, atau disunting.
        /// </summary>
        public ParaBox? Box { get; private set; }
        private DocEditorForm.ParaLayout? _layout;
        private Color? _fill;
        // label daftar dan deretan gambar dibuat hanya bila paragrafnya punya: sebagian besar paragraf (dan hampir semua
        // isi sel tabel) tidak punya, dan kotak paragraf dibuat terus selama menggulir
        private Label? _label;
        private FlowLayoutPanel? _imgs;
        private readonly int _width;
        private readonly System.Collections.IList _container;
        private readonly ETable? _table; private readonly ECell? _cell;

        /// <param name="paint">Paragraf sel tabel: bila tata letaknya bisa digambar persis, belum dibuatkan kotak.</param>
        public ParaHost(DocEditorForm ed, EPara p, System.Collections.IList container, ETable? table, ECell? cell, int width, bool paint = false, Color? fill = null)
        {
            _ed = ed; Para = p; _width = width; _container = container; _table = table; _cell = cell; _fill = fill;
            Width = width; Margin = Padding.Empty; Padding = Padding.Empty;
            // di sel tabel latarnya warna sel (tidak tembus pandang): panel sel menggambar paragraf lain di sekitarnya
            BackColor = table != null ? fill ?? Color.White : Color.Transparent;
            if (paint && (_layout = ed.PaintLayout(p, width)) != null)
            {
                Visible = false;   // tanpa jendela: digambar panel sel atau tabelnya
                Height = Math.Max(_layout.TextHeight + 2, ed.MinBoxHeight(p));
                return;
            }
            CreateBox();
        }

        private void CreateBox()
        {
            var box = new ParaBox(_ed, Para, _container, _table, _cell) { Width = _width, Location = Point.Empty };
            if (_fill is { } f) box.BackColor = f;
            Box = box;
            Controls.Add(box);
            box.SizeChanged += (s, e) => Relayout();
            BuildImages();
            UpdateLabel();
            box.RenderAll();
            Relayout();
        }

        /// <summary>Kotak teks paragraf ini, dibuat sekarang bila masih digambar tanpa kotak.</summary>
        public ParaBox Realize()
        {
            if (Box != null) return Box;
            _layout = null;
            CreateBox();
            Visible = true;
            (Parent as CellPanel)?.ShowWindow();
            return Box!;
        }

        /// <summary>Paragraf yang masih digambar tanpa kotak: gambar teksnya dengan pojok kiri atas di (x, y).</summary>
        public void PaintText(IntPtr hdc, int x, int y)
        {
            if (Box == null && _layout != null) DocEditorForm.PaintLayout(hdc, Para, _layout, x, y);
        }

        /// <summary>
        /// Tombol mouse ditekan di atas paragraf ini selagi digambar tanpa kotak (di panel sel atau tabel induknya): kotaknya
        /// dibuat di tempat yang sama, lalu tekanan itu diteruskan ke sana, jadi kursor, seret untuk memilih, dan menu klik
        /// kanan bekerja seperti mengeklik kotak yang sudah ada.
        /// </summary>
        public void TakeMouseDown(Control from, MouseEventArgs e)
        {
            int msg = e.Button switch { MouseButtons.Left => 0x0201, MouseButtons.Right => 0x0204, _ => 0 };
            if (msg == 0) return;
            var screen = from.PointToScreen(e.Location);
            from.Capture = false;   // WinForms menangkap mouse untuk panel yang diklik; kini kotak teks yang menangkapnya
            var box = Realize();
            var mods = Control.ModifierKeys;
            int keys = (msg == 0x0201 ? 1 : 2) | ((mods & Keys.Shift) != 0 ? 4 : 0) | ((mods & Keys.Control) != 0 ? 8 : 0);
            box.ForwardMouseDown(msg, keys, screen);
        }

        public ParaHost CloneFor(EPara p) => new(_ed, p, _container, _table, _cell, _width, fill: _fill);

        public void Rebuild()
        {
            if (Box == null)
            {
                // isi berubah (mis. Ganti semua) selagi digambar tanpa kotak: tata letak baru, atau kotak bila tak bisa digambar
                _layout = _ed.PaintLayout(Para, _width);
                if (_layout == null) { Realize(); return; }
                Height = Math.Max(_layout.TextHeight + 2, _ed.MinBoxHeight(Para));
                Parent?.Invalidate(Bounds);
                if (Parent is { Visible: false } hidden) hidden.Parent?.Invalidate(new Rectangle(hidden.Left + Left, hidden.Top + Top, Width, Height));
                return;
            }
            BuildImages(); Box.RenderAll(); UpdateLabel(); Relayout();
        }

        private void BuildImages()
        {
            var p = Para;
            if (_imgs == null)
            {
                if (p.Images.Count == 0 && !p.HasObject) return;
                _imgs = new FlowLayoutPanel { AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, WrapContents = true, MaximumSize = new Size(_width, 0), BackColor = Color.Transparent, Margin = Padding.Empty };
                _imgs.SizeChanged += (s, e) => Relayout();
                Controls.Add(_imgs);
            }
            foreach (Control c in _imgs.Controls.Cast<Control>().ToList()) { _imgs.Controls.Remove(c); c.Dispose(); }
            foreach (var im in p.Images)
            {
                var bytes = _ed.Doc.ImageBytes(im.RId);
                Image? img = null;
                if (bytes != null) { try { using var ms = new MemoryStream(bytes); using var raw = Image.FromStream(ms); img = new Bitmap(raw); } catch { } }
                int w = im.Cx > 0 ? (int)(im.Cx / 12700.0 * 96 / 72 * _ed.PxScale) : _ed.PxScale > 0 ? (int)(120 * _ed.PxScale) : 120;
                int h = im.Cy > 0 ? (int)(im.Cy / 12700.0 * 96 / 72 * _ed.PxScale) : w;
                if (w > _width) { h = (int)(h * (double)_width / w); w = _width; }
                int maxH = _ed.PageTextHeightPx;   // seperti Word: gambar paling tinggi setinggi area teks halaman
                if (h > maxH) { w = Math.Max(8, (int)(w * (double)maxH / h)); h = maxH; }
                var pb = new PictureBox { Size = new Size(Math.Max(8, w), Math.Max(8, h)), SizeMode = PictureBoxSizeMode.Zoom, Image = img, BackColor = img == null ? Theme.PAPER_SOFT : Color.Transparent, Margin = new Padding(0, 2, 6, 2), Cursor = Cursors.Hand };
                var m = new ContextMenuStrip();
                var imRef = im;
                // setelah menu tertutup: gambar beserta menunya dibuang saat daftar gambar dibangun ulang
                m.Items.Add("Hapus gambar", null, (s, e) => _ed.BeginInvoke(new Action(() =>
                {
                    if (IsDisposed) return;
                    _ed.Snapshot(); Para.Images.Remove(imRef); _ed.MarkDirty(); BuildImages(); Relayout();
                })));
                pb.ContextMenuStrip = m;
                pb.Disposed += (s, e) => { m.Dispose(); img?.Dispose(); };
                _imgs.Controls.Add(pb);
            }
            if (p.HasObject)
                _imgs.Controls.Add(new Label { Text = "▣ kotak teks / bentuk dipertahankan", AutoSize = true, ForeColor = Theme.PAPER_MUTED, Font = Theme.FontBody(8f), Margin = new Padding(0, 2, 0, 2) });
            _imgs.Visible = _imgs.Controls.Count > 0;
        }

        public void UpdateLabel()
        {
            if (Box == null) return;   // digambar tanpa kotak hanya bila tidak berlabel daftar
            var lbl = _ed.LabelFor(Para);
            bool hasLabel = !string.IsNullOrEmpty(lbl);   // bukan _label.Visible: false selama jendela belum tampil
            if (hasLabel && _label == null)
            {
                _label = new Label { AutoSize = true, BackColor = Color.Transparent, UseMnemonic = false };
                Controls.Add(_label);
                _label.BringToFront();
            }
            if (_label != null) _label.Visible = hasLabel;
            if (hasLabel && _label != null)
            {
                var eff = _ed.Doc.EffPara(Para.Pf);
                var bf = _ed.Doc.RunBase(Para.Pf).Over(Para.Fmts.FirstOrDefault());
                _label.Text = lbl;
                _label.Font = ParaBox.MakeFont(bf, _ed.Zoom);
                _label.ForeColor = ParaBox.ColorOf(bf.Color, Color.Black);
                int first = (eff.Left ?? 0) + (eff.FirstLine ?? 0);
                _label.Left = Math.Max(0, _ed.Px(first));
                _labelTop = _ed.Px(eff.Before ?? 0) + 1;
                _label.Top = _labelTop - (Box is { Windowed: true } b ? b.InnerOffset : 0);
            }
            Box.HasLabel = hasLabel;
            Box.ApplyParaFormat();
        }

        // ---------------------------------------------------------------- paragraf raksasa: kotak setinggi layar (IWindowedBlock)
        private int _labelTop;
        private int ImagesHeight => _imgs is { Controls.Count: > 0 } ? _imgs.Height : 0;

        int IWindowedBlock.WindowedHeight => Box is { Windowed: true } b ? b.ContentHeight + ImagesHeight : 0;
        int IWindowedBlock.ShownOffset => Box is { Windowed: true } b ? b.InnerOffset : 0;

        int IWindowedBlock.ShowFrom(int offset)
        {
            int shown = Box?.ShowFrom(offset) ?? 0;
            if (_label != null) _label.Top = _labelTop - shown;   // label daftar ikut tergulir bersama baris pertama
            return shown;
        }

        /// <summary>Tinggi isi paragraf raksasa berubah walau kotaknya tetap setinggi layar: kertas mengukur ulang satuannya.</summary>
        public void WindowedContentChanged()
        {
            if (Parent is DocViewport vp) vp.Remeasure(this);
        }

        private void Relayout()
        {
            if (Box == null) return;
            int y = Box.Height;
            if (_imgs != null) _imgs.Location = new Point(_ed.Px(_ed.Doc.EffPara(Para.Pf).Left ?? 0), y);
            Height = y + (_imgs is { Controls.Count: > 0 } ? _imgs.Height : 0);
            _label?.BringToFront();
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            if (Para.PageBreak)
            {
                using var pen = new Pen(Theme.BLUE_LINE) { DashStyle = System.Drawing.Drawing2D.DashStyle.Dash };
                e.Graphics.DrawLine(pen, 0, 0, Width, 0);
            }
        }
    }
}
