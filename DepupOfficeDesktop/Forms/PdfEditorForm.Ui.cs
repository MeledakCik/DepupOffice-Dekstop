using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Drawing.Text;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using System.Windows.Forms;
using DepupOfficeDesktop.Controls;
using DepupOfficeDesktop.Core;

namespace DepupOfficeDesktop.Forms
{
    // Editor PDF: membangun tampilan editor. Bagian lain kelas ini ada di PdfEditorForm*.cs.
    public sealed partial class PdfEditorForm
    {
        // ---------- bangun UI ----------
        /// <summary>Tombol ikon bilah atas; label = tooltip dan nama untuk pembaca layar.</summary>
        private IconButton Tool(string icon, string label, Action click)
        {
            var b = new IconButton(icon, Theme.TEXT, label, 20) { Size = new Size(S(38), S(38)) };
            b.Click += (s, e) => { if (b.Enabled) click(); };
            _tips.SetToolTip(b, label);
            return b;
        }

        private void BuildUi()
        {
            // ---- Bilah atas: nama & status simpan | urungkan · ulangi | zoom | halaman | Lainnya · Simpan ----
            _bar = new ToolbarStrip { TitleMinWidth = S(170) };
            var title = new Panel { Height = S(44), BackColor = Color.Transparent };
            bool isPdf = string.Equals(Path.GetExtension(_src), ".pdf", StringComparison.OrdinalIgnoreCase);
            var chip = new IconChip
            {
                Size = new Size(S(36), S(36)), Radius = S(10), Location = new Point(0, S(4)),
                Bg = isPdf ? Theme.RED_BG : Theme.INDIGO_BG, Fg = isPdf ? Theme.RED : Theme.INDIGO, Icon = isPdf ? CardIcon.Pdf : CardIcon.Image
            };
            _docName = new Label
            {
                Text = Path.GetFileName(_origin), Font = Theme.FontHead(11.5f), ForeColor = Theme.TEXT, AutoEllipsis = true, UseMnemonic = false,
                Location = new Point(S(46), S(1)), Height = S(24)
            };
            _docState = new Label
            {
                Font = Theme.FontBody(9f), ForeColor = Theme.MUTED, AutoEllipsis = true, UseMnemonic = false,
                Location = new Point(S(46), S(25)), Height = S(19)
            };
            title.Controls.AddRange(new Control[] { chip, _docName, _docState });
            title.Resize += (s, e) => _docName.Width = _docState.Width = Math.Max(S(20), title.ClientSize.Width - S(46));
            _tips.SetToolTip(_docName, _origin);
            _bar.Title = title;

            _btnUndo = Tool("undo", "Urungkan (Ctrl+Z)", Undo);
            _btnRedo = Tool("redo", "Ulangi (Ctrl+Y)", Redo);
            _bar.Add(ToolbarStrip.Group(_btnUndo, _btnRedo), 80);

            var zoomOut = Tool("zoom_out", "Perkecil (Ctrl −)", () => ZoomBy(1f / 1.15f));
            var zoomIn = Tool("zoom_in", "Perbesar (Ctrl +)", () => ZoomBy(1.15f));
            _zoomLabel = new Label
            {
                AutoSize = false, Size = new Size(S(54), S(32)), TextAlign = ContentAlignment.MiddleCenter, Font = Theme.FontLabel(10f),
                ForeColor = Theme.TEXT, UseMnemonic = false, Cursor = Cursors.Hand, Text = "100%"
            };
            _zoomLabel.Click += (s, e) => ZoomTrueSize();
            _tips.SetToolTip(_zoomLabel, "Klik untuk ukuran asli (100%)");
            _bar.Add(ToolbarStrip.Group(zoomOut, _zoomLabel, zoomIn), 60, separatorBefore: true);
            _bar.Add(Tool("fit_width", "Pas lebar", () => FitWidth(atMostTrueSize: false)), 40, menuText: "Pas lebar", menuIcon: "fit_width", menuAction: () => FitWidth(atMostTrueSize: false));

            _pagePrev = Tool("up", "Halaman sebelumnya (Page Up)", () => { if (_cur > 0) GoTo(_cur - 1); });
            _pageNext = Tool("down", "Halaman berikutnya (Page Down)", () => { if (_cur < _pages.Count - 1) GoTo(_cur + 1); });
            _pageLabel = new Label
            {
                AutoSize = false, Size = new Size(S(74), S(32)), TextAlign = ContentAlignment.MiddleCenter, Font = Theme.FontLabel(10f),
                ForeColor = Theme.TEXT, UseMnemonic = false
            };
            _bar.Add(ToolbarStrip.Group(_pagePrev, _pageLabel, _pageNext), 50, separatorBefore: true).Shown = _pages.Count > 1;

            IconButton? more = null;
            more = Tool("more", "Lainnya", () => ShowMoreMenu(more!));
            _bar.Add(more, ToolbarStrip.Pinned, separatorBefore: true);
            var save = Theme.CreateButton("Simpan", true, Theme.ACCENT, S(38));
            save.Margin = Padding.Empty;
            save.Width = TextRenderer.MeasureText("Simpan", save.Font).Width + S(40);
            save.Click += async (s, e) => await SaveAsync();
            _btnSave = save;
            _bar.Add(save, ToolbarStrip.Pinned);

            // ---- Baris alat: alat berikon + label (ringkas jadi ikon saja bila sempit) | properti teks kontekstual ----
            _toolRow = new Panel { Dock = DockStyle.Top, Height = S(46), BackColor = Theme.SURFACE };
            _toolRow.Paint += (s, e) => { using var p = new Pen(Theme.LINE); e.Graphics.DrawLine(p, 0, _toolRow.Height - 1, _toolRow.Width, _toolRow.Height - 1); };
            _toolFlow = new FlowLayoutPanel { AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, WrapContents = false, BackColor = Color.Transparent, Margin = Padding.Empty };
            Control Sep() => new Panel { Width = Math.Max(1, S(1)), Height = S(22), BackColor = Theme.LINE, Margin = new Padding(S(6), S(2), S(6), S(2)) };
            OfficeButton ToolBtn(string glyph, string label, string tip, Action click)
            {
                var b = new OfficeButton(glyph, label, tip) { Accent = Theme.ACCENT, Margin = new Padding(S(1), 0, S(1), 0) };
                b.Click += (s, e) => click();
                _tips.SetToolTip(b, tip);
                _allToolButtons.Add(b);
                _toolFlow.Controls.Add(b);
                return b;
            }
            void AddTool(EditTool tool, string glyph, string label, string tip) => _toolButtons[tool] = ToolBtn(glyph, label, tip, () => SetTool(tool));
            AddTool(EditTool.Select, "cursor", "Pilih", "Pilih, geser, dan ubah ukuran objek (Esc)");
            _toolFlow.Controls.Add(Sep());
            AddTool(EditTool.EditText, "text_edit", "Edit teks", "Klik baris teks asli di halaman untuk mengubahnya");
            AddTool(EditTool.Text, "text", "Teks", "Klik di halaman untuk menambah teks baru");
            ToolBtn("image", "Gambar", "Sisipkan gambar atau foto", InsertImage);
            ToolBtn("sign", "Tanda tangan", "Gambar tanda tangan, atau ambil dari pustaka TTD & stempel", InsertSignature);
            _toolFlow.Controls.Add(Sep());
            AddTool(EditTool.Highlight, "highlight", "Sorot", "Seret di atas teks untuk menandai dengan stabilo");
            AddTool(EditTool.Pen, "edit", "Pena", "Coretan tangan bebas");
            AddTool(EditTool.Whiteout, "redact", "Sensor", "Sensor bagian rahasia; isi di bawahnya benar-benar dihapus saat disimpan");
            AddTool(EditTool.Box, "rect", "Kotak", "Gambar bingkai kotak");
            // warna pena & kotak tepat di sebelah alatnya (tampil saat Pena/Kotak dipakai); warna teks ada di properti teks
            _btnInk = new OfficeButton("edit", "", "Warna pena", OfficeButtonKind.Icon) { Accent = Theme.ACCENT, Margin = new Padding(S(1), 0, S(1), 0), Swatch = _ink, Visible = false };
            _btnInk.Click += (s, e) => PickInkColor();
            _tips.SetToolTip(_btnInk, "Warna pena");
            _toolFlow.Controls.Add(_btnInk);
            _toolFlow.Controls.Add(Sep());
            _btnDelete = ToolBtn("trash", "Hapus", "Hapus objek terpilih (Delete)", () => _canvas.DeleteSelected());

            _textGroup = new FlowLayoutPanel { AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, WrapContents = false, BackColor = Color.Transparent, Margin = Padding.Empty };
            _cmbFont = new ComboBox
            {
                DropDownStyle = ComboBoxStyle.DropDownList, Width = S(150), FlatStyle = FlatStyle.Flat, Font = Theme.FontBody(9.5f),
                BackColor = Theme.SURFACE, ForeColor = Theme.TEXT, Margin = new Padding(S(2), S(2), S(4), 0), AccessibleName = "Jenis huruf"
            };
            var wanted = new[] { "Segoe UI", "Arial", "Calibri", "Cambria", "Times New Roman", "Georgia", "Verdana", "Tahoma", "Trebuchet MS", "Courier New", "Consolas" };
            var installed = new HashSet<string>(FontFamily.Families.Select(f => f.Name));
            foreach (var n in wanted) if (installed.Contains(n)) _cmbFont.Items.Add(n);
            if (_cmbFont.Items.Count == 0) _cmbFont.Items.Add("Segoe UI");
            _cmbFont.SelectedIndex = 0;
            _cmbFont.SelectedIndexChanged += (s, e) => ApplyTextProps();
            _tips.SetToolTip(_cmbFont, "Jenis huruf");

            _numSize = new NumericUpDown
            {
                Minimum = 6, Maximum = 200, Value = 14, Width = S(58), Font = Theme.FontBody(9.5f), BorderStyle = BorderStyle.FixedSingle,
                BackColor = Theme.SURFACE, ForeColor = Theme.TEXT, Margin = new Padding(S(2), S(2), S(6), 0), AccessibleName = "Ukuran huruf (pt)"
            };
            Theme.StyleUpDown(_numSize);
            _numSize.ValueChanged += (s, e) => ApplyTextProps();
            _tips.SetToolTip(_numSize, "Ukuran huruf (pt)");

            OfficeButton Toggle(string glyph, string tip, Action click)
            {
                var b = new OfficeButton(glyph, "", tip, OfficeButtonKind.Icon) { Accent = Theme.ACCENT, Margin = new Padding(S(1), 0, S(1), 0) };
                b.Click += (s, e) => click();
                _tips.SetToolTip(b, tip);
                return b;
            }
            _chkB = Toggle("bold", "Tebal", () => { _chkB.Checked = !_chkB.Checked; ApplyTextProps(); });
            _chkI = Toggle("italic", "Miring", () => { _chkI.Checked = !_chkI.Checked; ApplyTextProps(); });
            _chkU = Toggle("underline", "Garis bawah", () => { _chkU.Checked = !_chkU.Checked; ApplyTextProps(); });
            _btnColor = Toggle("font_color", "Warna teks", PickInkColor);
            _btnColor.Swatch = _ink;
            for (int a = 0; a < 3; a++)
            {
                int align = a;
                _alignButtons[a] = Toggle(a switch { 1 => "align_center", 2 => "align_right", _ => "align_left" },
                    a switch { 1 => "Rata tengah", 2 => "Rata kanan", _ => "Rata kiri" }, () => { SetAlignUi(align); ApplyTextProps(); });
            }
            SetAlignUi(0);
            _textGroup.Controls.AddRange(new Control[] { _cmbFont, _numSize, _chkB, _chkI, _chkU, Sep(), _alignButtons[0]!, _alignButtons[1]!, _alignButtons[2]!, Sep(), _btnColor });

            _toolRow.Controls.Add(_toolFlow);
            _toolRow.Controls.Add(_textGroup);
            _toolRow.Resize += (s, e) => LayoutToolRow();

            // --- Gambar mini halaman ---
            for (int i = 0; i < _pages.Count; i++) _thumbBitmaps.Add(MakeThumb(i));
            _thumbs = new PageThumbList(_thumbBitmaps) { Dock = DockStyle.Left, Width = S(150), BackColor = Theme.SURFACE };
            _thumbs.Reset();
            _thumbs.PageSelected += idx => { if (idx != _cur) GoTo(idx); };
            _thumbs.Visible = _pages.Count > 1;
            var thumbEdge = new Panel { Dock = DockStyle.Left, Width = Math.Max(1, S(1)), BackColor = Theme.LINE, Visible = _pages.Count > 1 };

            // --- Area halaman ---
            _host = new Panel { Dock = DockStyle.Fill, AutoScroll = true, BackColor = Theme.CANVAS };
            Theme.DarkScrollbars(_host);
            _canvas = new EditCanvas();
            _host.Controls.Add(_canvas);
            _host.Resize += (s, e) => CenterCanvas();
            _host.MouseWheel += OnHostWheel;
            _canvas.MouseWheel += OnHostWheel;

            _canvas.SelectionChanged += SyncFromSelection;
            _canvas.Changing += PushUndo;
            _canvas.Changed += OnObjectsChanged;
            _canvas.PointClicked += OnCanvasPointClicked;
            _canvas.RectDrawn += OnRectDrawn;
            _canvas.StrokeDrawn += OnStrokeDrawn;

            _status = new Label
            {
                Dock = DockStyle.Bottom, Height = S(28), TextAlign = ContentAlignment.MiddleLeft, BackColor = Theme.SURFACE,
                ForeColor = Theme.MUTED, Font = Theme.FontBody(9f), Padding = new Padding(S(12), 0, 0, 0), AutoEllipsis = true, UseMnemonic = false
            };

            Controls.Add(_host);
            Controls.Add(thumbEdge);
            Controls.Add(_thumbs);
            Controls.Add(_status);
            if (_recovered != null)
            {
                _recoveredNotice = AutoRecover.RecoveredNotice(_recovered, _savePath,
                    "Periksa isinya, lalu pilih Simpan untuk menyimpan hasil edit sebagai PDF baru.");
                Controls.Add(_recoveredNotice);
            }
            Controls.Add(_toolRow);
            Controls.Add(_bar);

            SetTool(EditTool.Select);
            UpdateUndoButtons();
            UpdateDocState();
            LayoutToolRow();
        }

        /// <summary>Alat di kiri, properti teks di kanan. Bila tidak muat, label alat disembunyikan (ikon + tooltip).</summary>
        private void LayoutToolRow()
        {
            if (_toolRow == null || _toolRow.ClientSize.Width <= 0) return;
            int pad = S(10), h = _toolRow.ClientSize.Height - 1;
            foreach (var b in _allToolButtons) b.Compact = false;
            _textGroup.Visible = _textGroupWanted;
            int textW = _textGroupWanted ? _textGroup.PreferredSize.Width + pad : 0;
            if (_toolFlow.PreferredSize.Width + textW + pad * 2 > _toolRow.ClientSize.Width)
                foreach (var b in _allToolButtons) b.Compact = true;
            _toolFlow.Size = _toolFlow.PreferredSize;
            _toolFlow.Location = new Point(pad, (h - _toolFlow.Height) / 2);
            _textGroup.Size = _textGroup.PreferredSize;
            _textGroup.Location = new Point(Math.Max(_toolFlow.Right + pad, _toolRow.ClientSize.Width - pad - _textGroup.Width), (h - _textGroup.Height) / 2);
        }

        /// <summary>
        /// Properti teks hanya tampil saat berguna: alat Teks / Edit teks, atau teks terpilih. Pena &amp; Kotak memakai tombol
        /// warna di sebelah alatnya, dengan ikon alat itu.
        /// </summary>
        private void UpdateContextGroup()
        {
            if (_textGroup == null) return;
            bool text = _canvas.Tool is EditTool.Text or EditTool.EditText || _canvas.Selected is TextObj;
            bool box = _canvas.Tool == EditTool.Box;
            _btnInk.Visible = !text && (box || _canvas.Tool == EditTool.Pen);
            _btnInk.Glyph = box ? "rect" : "edit";
            string tip = box ? "Warna kotak" : "Warna pena";
            if (_btnInk.AccessibleName != tip) { _btnInk.AccessibleName = tip; _tips.SetToolTip(_btnInk, tip); }
            _textGroupWanted = text;
            LayoutToolRow();
        }

        private void SetAlignUi(int align)
        {
            _align = Math.Clamp(align, 0, 2);
            for (int a = 0; a < 3; a++) if (_alignButtons[a] is { } b) b.Checked = a == _align;
        }

        private StringAlignment AlignValue => _align == 1 ? StringAlignment.Center : _align == 2 ? StringAlignment.Far : StringAlignment.Near;

        private void PickInkColor()
        {
            using var cd = new ColorDialog { Color = _ink, FullOpen = true };
            if (cd.ShowDialog(this) != DialogResult.OK) return;
            _ink = cd.Color;
            _btnColor.Swatch = _btnInk.Swatch = _ink;
            _canvas.PenColor = _ink;
            if (_canvas.Tool != EditTool.Pen) ApplyTextProps();
        }

        private void ShowMoreMenu(Control anchor)
        {
            var menu = new ContextMenuStrip { Font = Theme.FontBody(10f) };
            var owned = new List<Image>();
            Image? Ico(string? name)
            {
                if (name == null || !DepupIcons.Has(name)) return null;
                var b = DepupIcons.Render(name, S(18), Theme.TEXT);
                owned.Add(b);
                return b;
            }
            foreach (var it in _bar.Overflow)
            {
                var act = it.MenuAction!;
                menu.Items.Add(it.MenuText!, Ico(it.MenuIcon), (s, e) => act());
            }
            if (menu.Items.Count > 0) menu.Items.Add(new ToolStripSeparator());
            menu.Items.Add(new ToolStripMenuItem("Simpan", Ico("save"), async (s, e) => await SaveAsync()) { ShortcutKeyDisplayString = "Ctrl+S" });
            menu.Items.Add(new ToolStripMenuItem("Simpan sebagai…", null, async (s, e) => await SaveAsAsync()) { ShortcutKeyDisplayString = "Ctrl+Shift+S" });
            menu.Items.Add(new ToolStripMenuItem("Cetak…", Ico("print"), (s, e) => PrintDocument()) { ShortcutKeyDisplayString = "Ctrl+P" });
            string? shown = _savePath ?? (File.Exists(_origin) ? _origin : null);
            if (shown != null)
            {
                menu.Items.Add(new ToolStripSeparator());
                menu.Items.Add("Tampilkan di folder", Ico("folder"), (s, e) => ShellOpen.Reveal(shown));
            }
            menu.Closed += (s, e) => BeginInvoke(new Action(() => { menu.Dispose(); foreach (var i in owned) i.Dispose(); }));
            menu.Show(anchor, new Point(anchor.Width, anchor.Height + S(2)), ToolStripDropDownDirection.BelowLeft);
        }

        /// <summary>Nama berkas + status simpan di bilah atas, dan judul jendela (tanda • = ada perubahan).</summary>
        private void UpdateDocState()
        {
            if (_docState == null) return;
            string target = _savePath != null ? Path.GetFileName(_savePath) : "";
            _docName.Text = _savePath != null ? Path.GetFileName(_savePath) : Path.GetFileName(_origin);
            _docState.Text = _dirty
                ? (_savePath != null ? "Perubahan belum disimpan" : "Perubahan belum disimpan · pilih lokasi saat menyimpan")
                : _savedAt is { } at ? $"Tersimpan pukul {at:HH.mm}" : "Belum ada perubahan";
            _docState.ForeColor = _dirty ? Theme.AMBER : Theme.MUTED;
            _tips.SetToolTip(_btnSave, _savePath != null ? $"Simpan ke {target} (Ctrl+S)" : "Simpan sebagai PDF baru (Ctrl+S)");
            string name = _docName.Text;
            Text = $"{(_dirty ? "• " : "")}{name} — Editor PDF — {Theme.AppName}";
        }

        private Bitmap MakeThumb(int i)
        {
            var bmp = new Bitmap(S(96), S(128), PixelFormat.Format32bppArgb);
            using var g = Graphics.FromImage(bmp);
            g.Clear(Color.White);
            g.InterpolationMode = InterpolationMode.HighQualityBicubic;
            var pg = _pages[i];
            float sc = Math.Min((bmp.Width - 4f) / pg.Width, (bmp.Height - 4f) / pg.Height);
            float w = pg.Width * sc, h = pg.Height * sc;
            float ox = (bmp.Width - w) / 2f, oy = (bmp.Height - h) / 2f;
            g.DrawImage(pg, ox, oy, w, h);
            if (_objs.Length > i)
            {
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.TextRenderingHint = TextRenderingHint.AntiAlias;
                g.TranslateTransform(ox, oy);
                g.ScaleTransform(sc, sc);
                foreach (var o in _objs[i]) o.Draw(g);
            }
            using var pen = new Pen(Theme.LINE);
            g.ResetTransform();
            g.DrawRectangle(pen, 0, 0, bmp.Width - 1, bmp.Height - 1);
            return bmp;
        }

        private void RefreshThumb(int i)
        {
            if (i < 0 || i >= _thumbBitmaps.Count) return;
            var old = _thumbBitmaps[i];
            _thumbBitmaps[i] = MakeThumb(i);
            old.Dispose();
            _thumbs.InvalidatePage(i);
        }
    }
}
