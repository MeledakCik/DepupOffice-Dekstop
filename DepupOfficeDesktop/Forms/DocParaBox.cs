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
    // Kotak teks satu paragraf (RichTextBox) yang terikat ke EPara
    // =================================================================================================
    internal sealed class ParaBox : RichTextBox
    {
        private readonly DocEditorForm _ed;
        public readonly EPara Para;
        public readonly System.Collections.IList OwnerList;
        public readonly ETable? Table; public readonly ECell? Cell;
        private bool _suppress;
        /// <summary>Format untuk teks yang akan diketik (tombol B/I/warna ditekan tanpa seleksi).</summary>
        public CharFmt? TypingFormat;
        public bool HasLabel;

        public ParaBox(DocEditorForm ed, EPara para, System.Collections.IList container, ETable? table, ECell? cell)
        {
            _ed = ed; Para = para; OwnerList = container; Table = table; Cell = cell;
            BorderStyle = BorderStyle.None; ScrollBars = RichTextBoxScrollBars.None; WordWrap = true; Multiline = true;
            DetectUrls = false; ShortcutsEnabled = true; AcceptsTab = true; BackColor = Color.White;
            Margin = Padding.Empty;
            Height = 20;
            ContentsResized += (s, e) => FitHeight(e.NewRectangle.Height);
            // dipanggil di tengah pembuatan handle, sebelum RichTextBox memulihkan seleksi yang diset sebelum ada handle
            HandleCreated += (s, e) => LoadPendingText();
        }

        protected override void WndProc(ref Message m)
        {
            // menu klik kanan dibuat saat pertama dibutuhkan: kotak paragraf dibuat dan dibuang terus selama menggulir
            const int WM_CONTEXTMENU = 0x007B, WM_LBUTTONDOWN = 0x0201, WM_LBUTTONDBLCLK = 0x0203;
            if (m.Msg == WM_CONTEXTMENU && ContextMenuStrip == null && !IsDisposed) ContextMenuStrip = BuildMenu();
            if (m.Msg == WM_LBUTTONDOWN && _forwarded is { } fw)
            {
                // klik pertama jatuh di sel yang masih digambar tanpa kotak dan diteruskan ke sini: Windows menganggap klik kedua
                // klik baru karena jendelanya lain, padahal bagi pengguna itu klik ganda (memilih satu kata)
                _forwarded = null;
                var at = PointToScreen(new Point((short)((long)m.LParam & 0xFFFF), (short)(((long)m.LParam >> 16) & 0xFFFF)));
                var size = SystemInformation.DoubleClickSize;
                if (Environment.TickCount64 - fw.Time <= SystemInformation.DoubleClickTime
                    && Math.Abs(at.X - fw.At.X) * 2 <= size.Width && Math.Abs(at.Y - fw.At.Y) * 2 <= size.Height)
                    m.Msg = WM_LBUTTONDBLCLK;
            }
            base.WndProc(ref m);
            if (_shownOff >= 0 && !_settingScroll && !_rendering && !_suppress && MayScrollContent(m.Msg) && Windowed && IsHandleCreated)
            {
                // paragraf raksasa: RichEdit menggulir isinya sendiri (kursor keluar dari kotak setinggi layar ini) → dokumen ikut
                int now = InnerOffset;
                if (now != _shownOff)
                {
                    int delta = now - _shownOff;
                    _shownOff = now;
                    if (Parent is ParaHost host) _ed.Viewport.FollowInner(host, delta);
                }
            }
        }

        private (long Time, Point At)? _forwarded;

        /// <summary>Tekan tombol mouse di titik layar ini, diteruskan dari sel tabel yang tadinya digambar tanpa kotak.</summary>
        internal void ForwardMouseDown(int msg, int keys, Point screen)
        {
            if (IsDisposed) return;
            if (!IsHandleCreated) { Focus(); return; }
            var p = PointToClient(screen);
            p = new Point(Math.Clamp(p.X, 0, Math.Max(0, Width - 1)), Math.Clamp(p.Y, 0, Math.Max(0, Height - 1)));
            SendMessage(Handle, msg, (IntPtr)keys, (IntPtr)((p.Y << 16) | (p.X & 0xFFFF)));
            _forwarded = msg == 0x0201 ? (Environment.TickCount64, screen) : null;
        }

        private bool _renderPending;
        /// <summary>Teks yang sudah dimuat saat handle dibuat; RenderAll pertama sesudahnya tidak perlu memuatnya lagi.</summary>
        private string? _streamed;
        /// <summary>Teks yang dimuat begitu handle dibuat (RenderAll sebelum kotak terpasang).</summary>
        private string? _pendingText;

        /// <summary>
        /// Pindah baris di dalam paragraf (w:br, '\n' di model) dimuat ke RichEdit sebagai VT, pindah baris lunak RichEdit (Shift+Enter).
        /// '\n' di RichEdit menjadi paragraf baru, sehingga spasi sebelum/sesudah paragraf dan indentasi baris pertama berulang di
        /// tiap baris, padahal Word tidak begitu. Satu karakter diganti satu karakter: posisi teks model dan kotak tetap sama.
        /// </summary>
        internal static string ToBox(string model) => model.Replace('\n', '\v');
        internal static string FromBox(string box) => box.Replace("\r", "").Replace('\v', '\n');

        /// <summary>Teks model ('\n' = pindah baris). Sebelum ada handle, teks yang akan dimuat sudah terbaca (panjang teks untuk menaruh kursor, misalnya).</summary>
        [System.Diagnostics.CodeAnalysis.AllowNull]
        public override string Text
        {
            get => !IsHandleCreated && _pendingText != null ? _pendingText : FromBox(base.Text);
            set { _pendingText = null; base.Text = ToBox(value ?? ""); }
        }

        private void LoadPendingText()
        {
            if (_pendingText is not { } t) return;
            _pendingText = null;
            bool sup = _suppress;
            _suppress = true;
            try { LoadText(t); _streamed = t; }
            finally { _suppress = sup; }
        }

        /// <summary>
        /// Ganti seluruh teks dengan satu pesan EM_SETTEXTEX. Properti Text milik RichTextBox mengalirkan teks lewat callback
        /// (EM_STREAMIN), dan itu bagian termahal saat kotak dibuat sambil menggulir tabel besar.
        /// </summary>
        private void LoadText(string text)
        {
            // teks yang diawali kode RTF akan dibaca sebagai RTF oleh EM_SETTEXTEX: muat sebagai teks biasa lewat aliran
            if (text.StartsWith("{\\rtf", StringComparison.Ordinal) || text.StartsWith("{urtf", StringComparison.Ordinal) || text.IndexOf('\0') >= 0) { base.Text = ToBox(text); return; }
            var st = new SETTEXTEX { flags = 0, codepage = 1200 };   // ST_DEFAULT: ganti semua, kosongkan urungan bawaan
            SendMessage(Handle, EM_SETTEXTEX, ref st, ToBox(text));
        }

        protected override void OnHandleCreated(EventArgs e)
        {
            // isi dan format diterapkan RenderAll di bawah: perubahan tinggi selama RichTextBox memuat teksnya sendiri tidak
            // perlu diterapkan (setiap perubahan tinggi ikut menggeser sel dan tabelnya)
            _rendering = _renderPending;
            try { base.OnHandleCreated(e); }
            finally { _rendering = false; }
            if (_renderPending) { _renderPending = false; RenderAll(); }
        }

        // ---------------------------------------------------------------- tinggi kotak
        private int _contentH;
        private bool _barsQueued, _rendering;

        /// <summary>Tinggi isi seluruhnya: tinggi kotak ini bila tidak dibatasi.</summary>
        public int ContentHeight => Math.Max(_contentH + 2, (int)(Font.Height * 1.1));

        private bool OverCap => ContentHeight > _ed.MaxBoxHeight;

        /// <summary>
        /// Paragraf body yang lebih tinggi dari <see cref="DocEditorForm.MaxBoxHeight"/>: kotaknya setinggi layar dan isinya
        /// digeser mengikuti gulir dokumen (ParaHost sebagai <see cref="IWindowedBlock"/>), seperti Word, tanpa bilah gulir sendiri.
        /// </summary>
        public bool Windowed => Table == null && OverCap;

        /// <summary>
        /// Tinggi kotak mengikuti isinya. Kotak yang lebih tinggi dari <see cref="DocEditorForm.MaxBoxHeight"/> tergambar di
        /// tempat yang salah, jadi paragraf body sepanjang itu menjadi kotak setinggi layar yang ikut gulir dokumen, dan isi sel
        /// tabel menjadi area teks setinggi layar dengan bilah gulir sendiri.
        /// </summary>
        private void FitHeight(int contentH)
        {
            _contentH = contentH;
            if (_rendering) return;
            int h = !OverCap ? ContentHeight : Table == null ? _ed.WindowedBoxHeight : _ed.TextAreaHeight;
            if (Height != h) Height = h;
            if (!Windowed && _shownOff >= 0) { if (_shownOff > 0) ShowFrom(0); _shownOff = -1; }
            if (Windowed ? _reported != ContentHeight : _reported >= 0)
            {
                // satuan di kertas setinggi isi, bukan setinggi kotak: kertas diberi tahu walau kotaknya tetap setinggi layar
                _reported = Windowed ? ContentHeight : -1;
                (Parent as ParaHost)?.WindowedContentChanged();
            }
            bool wantBar = OverCap && Table != null, bar = ScrollBars == RichTextBoxScrollBars.Vertical;
            if (wantBar != bar && !_barsQueued && IsHandleCreated)
            {
                _barsQueued = true;
                BeginInvoke(new Action(UpdateScrollBar));   // mengganti bilah gulir membuat ulang handle: tidak di tengah pesan kotak ini
            }
        }

        /// <summary>Kertas berubah tinggi: kotak paragraf raksasa ikut setinggi layar.</summary>
        public void RefitWindow()
        {
            if (Windowed) FitHeight(_contentH);
        }

        private int _shownOff = -1, _reported = -1;
        private bool _settingScroll;

        /// <summary>Paragraf raksasa: tampilkan isi mulai <paramref name="offset"/> piksel dari atas di tepi atas kotak; kembalikan posisi yang tampil.</summary>
        public int ShowFrom(int offset)
        {
            if (!IsHandleCreated) return 0;
            int cur = InnerOffset;
            if (cur != offset)
            {
                var pt = new SCROLLPT { Y = offset };
                _settingScroll = true;
                try { SendMessage(Handle, EM_SETSCROLLPOS, IntPtr.Zero, ref pt); }
                finally { _settingScroll = false; }
                cur = InnerOffset;
            }
            _shownOff = cur;
            return cur;
        }

        /// <summary>Posisi gulir isi kotak ini dalam piksel dari atas isi (RichEdit 4.1 ke atas: 32 bit, tepat per piksel).</summary>
        public int InnerOffset
        {
            get
            {
                if (!IsHandleCreated) return 0;
                var pt = new SCROLLPT();
                bool was = _settingScroll;
                _settingScroll = true;
                try { SendMessage(Handle, EM_GETSCROLLPOS, IntPtr.Zero, ref pt); }
                finally { _settingScroll = was; }
                return pt.Y;
            }
        }

        /// <summary>Pesan yang bisa membuat RichEdit menggulir isinya sendiri (kursor pindah, mengetik, seret memilih, menempel).</summary>
        private static bool MayScrollContent(int msg) => msg is 0x0100 or 0x0102 or 0x0104 or 0x010E or 0x010F or 0x0286
            or 0x0200 or 0x0201 or 0x0202 or 0x0203 or 0x0113 or 0x0300 or 0x0302 or 0x0303 or 0x0304
            or 0x000C or 0x00B1 or 0x00B5 or 0x00B6 or 0x00B7 or 0x00C2 or 0x00C7 or 0x0115 or 0x0437 or 0x0454 or 0x0461;

        private const int EM_GETSCROLLPOS = 0x04DD, EM_SETSCROLLPOS = 0x04DE;
        [StructLayout(LayoutKind.Sequential)] private struct SCROLLPT { public int X, Y; }
        [DllImport("user32.dll")] private static extern IntPtr SendMessage(IntPtr hWnd, int msg, IntPtr wParam, ref SCROLLPT lParam);

        private void UpdateScrollBar()
        {
            _barsQueued = false;
            if (IsDisposed) return;
            var bars = OverCap && Table != null ? RichTextBoxScrollBars.Vertical : RichTextBoxScrollBars.None;
            if (ScrollBars == bars) return;
            int start = SelectionStart, length = SelectionLength;
            bool focused = Focused, sup = _suppress;
            _suppress = true;
            try { ScrollBars = bars; }
            finally { _suppress = sup; }
            Select(Math.Min(start, TextLength), Math.Min(length, Math.Max(0, TextLength - start)));
            if (focused) Focus();
            if (bars != RichTextBoxScrollBars.None) ScrollToCaret();
        }

        private ContextMenuStrip BuildMenu()
        {
            var m = new ContextMenuStrip();
            m.Items.Add("Potong", null, (s, e) => { _ed.TypingSnapshot(); Cut(); });
            m.Items.Add("Salin", null, (s, e) => Copy());
            m.Items.Add("Tempel", null, (s, e) => _ed.PasteText(this));
            if (Table != null && Cell != null)
            {
                var row = Table.Rows.First(r => r.Cells.Contains(Cell));
                var table = Table; var cell = Cell;
                // dijalankan setelah menu tertutup: tabel dibangun ulang, kotak ini beserta menunya ikut dibuang
                void Op(string label, string op) => m.Items.Add(label, null, (s, e) => _ed.BeginInvoke(new Action(() => _ed.TableOp(table, row, cell, op))));
                m.Items.Add(new ToolStripSeparator());
                Op("Sisipkan baris di atas", "rowAbove");
                Op("Sisipkan baris di bawah", "rowBelow");
                if (table.Simple)
                {
                    Op("Sisipkan kolom di kanan", "colRight");
                    Op("Hapus kolom", "colDel");
                }
                Op("Hapus baris", "rowDel");
                m.Items.Add(new ToolStripSeparator());
                Op("Hapus tabel", "tableDel");
            }
            return m;
        }

        // ---------------------------------------------------------------- tampilan dari model
        /// <summary>
        /// Huruf dipakai bersama (tidak pernah dibuang): kotak paragraf dibuat ulang setiap kali digulir ke layar. Satu cache
        /// per thread UI: objek GDI+ yang sama tidak boleh dipakai dua thread sekaligus.
        /// </summary>
        [ThreadStatic] private static Dictionary<(string, float, FontStyle), Font>? _fonts;

        internal static Font MakeFont(CharFmt f, float zoom)
        {
            var style = FontStyle.Regular;
            if (f.B == true) style |= FontStyle.Bold;
            if (f.I == true) style |= FontStyle.Italic;
            if (f.U == true) style |= FontStyle.Underline;
            if (f.S == true) style |= FontStyle.Strikeout;
            // Ukuran titik dirender RichTextBox pada DPI layar; cukup dikalikan zoom editor
            float pt = (float)Math.Round(Math.Max(1f, (f.Sz ?? 22) / 2f * (f.Va is 1 or 2 ? 0.65f : 1f) * zoom), 2);
            var key = (string.IsNullOrWhiteSpace(f.Font) ? "Calibri" : f.Font!, pt, style);
            var fonts = _fonts ??= new();
            if (fonts.TryGetValue(key, out var hit)) return hit;
            Font font;
            try { font = new Font(key.Item1, pt, style, GraphicsUnit.Point); }
            catch { font = new Font("Calibri", pt, style, GraphicsUnit.Point); }
            if (fonts.Count > 512) fonts.Clear();   // hanya lupa; huruf yang masih dipakai kontrol tetap hidup
            fonts[key] = font;
            return font;
        }

        internal static Color ColorOf(int? argb, Color auto) => argb is null or CharFmt.AUTO ? auto : Color.FromArgb(argb.Value | unchecked((int)0xFF000000));

        private CharFmt Base => _ed.Doc.RunBase(Para.Pf);

        public void RenderAll()
        {
            if (!IsHandleCreated)
            {
                // belum terpasang: cukup teksnya; format lengkap diterapkan sekali saat handle dibuat di tempatnya (tidak
                // membuat handle di jendela parkir lalu memindahkannya, tidak menggambar dua kali)
                _pendingText = Para.Text;
                _renderPending = true;
                return;
            }
            _suppress = true;
            _rendering = true;
            int ss = SelectionStart, sl = SelectionLength, keep = _shownOff;
            try
            {
                // teks yang sama sudah dimuat RichTextBox saat handle dibuat: memuatnya lagi hanya membuang waktu
                if (_streamed == null || _streamed != Para.Text) LoadText(Para.Text);
                _streamed = null;
                var b = Base;
                int k = 0, n = Para.Text.Length;
                if (n == 0)
                {
                    var f0 = b.Over(TypingFormat ?? Para.Fmts.FirstOrDefault());
                    Font = MakeFont(f0, _ed.Zoom);
                    SelectAll(); SetSelectionFormat(Font, ColorOf(f0.Color, Color.Black), null, 0);
                }
                while (k < n)
                {
                    int j = k;
                    var fk = k < Para.Fmts.Length ? Para.Fmts[k] : CharFmt.EMPTY;
                    while (j < n && (j < Para.Fmts.Length ? Para.Fmts[j] : CharFmt.EMPTY) == fk) j++;
                    ApplyRun(k, j - k, b.Over(fk));
                    k = j;
                }
                ApplyParaFormat();
                Select(Math.Min(ss, TextLength), Math.Min(sl, Math.Max(0, TextLength - ss)));
            }
            finally { _suppress = false; _rendering = false; }
            // paragraf raksasa: memuat ulang teks menggulir isinya ke atas, padahal kotaknya tetap di bagian yang terlihat
            if (keep >= 0 && Windowed) ShowFrom(keep);
            FitHeight(_contentH);   // tinggi diterapkan sekali, bukan pada setiap perubahan format di atas
        }

        private void ApplyRun(int start, int len, CharFmt f)
        {
            Select(start, len);
            SetSelectionFormat(MakeFont(f, _ed.Zoom), ColorOf(f.Color, Color.Black),
                f.Bg is null or CharFmt.NONE ? BackColor : Color.FromArgb(f.Bg.Value | unchecked((int)0xFF000000)),
                f.Va switch { 1 => (int)(4 * _ed.PxScale), 2 => (int)(-3 * _ed.PxScale), _ => 0 });
        }

        /// <summary>
        /// Huruf, warna, warna latar, dan geser naik/turun untuk seleksi dalam satu pesan EM_SETCHARFORMAT: hasilnya sama
        /// dengan SelectionFont, SelectionColor, SelectionBackColor, lalu SelectionCharOffset, tanpa empat kali menata ulang
        /// baris. <paramref name="back"/> null = warna latar dan geser tidak diubah.
        /// </summary>
        private void SetSelectionFormat(Font font, Color fore, Color? back, int offsetPx)
        {
            var lf = LogFontOf(font);
            uint effects = (font.Bold ? 1u : 0) | (font.Italic ? 2u : 0) | (font.Underline ? 4u : 0) | (font.Strikeout ? 8u : 0);
            var cf = new CHARFORMAT2W
            {
                cbSize = Marshal.SizeOf<CHARFORMAT2W>(),
                dwMask = CFM_FACE | CFM_SIZE | CFM_BOLD | CFM_ITALIC | CFM_STRIKEOUT | CFM_UNDERLINE | CFM_CHARSET | CFM_COLOR,
                dwEffects = effects,   // tanpa CFE_AUTOCOLOR / CFE_AUTOBACKCOLOR: warna yang diberikan berlaku
                yHeight = (int)(font.SizeInPoints * 20),
                bCharSet = lf.CharSet, bPitchAndFamily = lf.Pitch, szFaceName = lf.Face,
                crTextColor = ColorTranslator.ToWin32(fore),
            };
            if (back is { } bc)
            {
                cf.dwMask |= CFM_BACKCOLOR | CFM_OFFSET;
                cf.crBackColor = ColorTranslator.ToWin32(bc);
                cf.yOffset = (int)(offsetPx / (double)LogPixelsY * 72.0 * 20.0);   // seperti SelectionCharOffset
            }
            SendMessage(Handle, EM_SETCHARFORMAT, (IntPtr)SCF_SELECTION, ref cf);
        }

        [ThreadStatic] private static Dictionary<Font, (byte CharSet, byte Pitch, string Face)>? _logFonts;
        private static int _logPixelsY;

        private static int LogPixelsY
        {
            get
            {
                if (_logPixelsY == 0)
                {
                    IntPtr dc = GetDC(IntPtr.Zero);
                    try { _logPixelsY = dc == IntPtr.Zero ? 96 : Math.Max(1, GetDeviceCaps(dc, 90)); }   // LOGPIXELSY
                    finally { if (dc != IntPtr.Zero) ReleaseDC(IntPtr.Zero, dc); }
                }
                return _logPixelsY;
            }
        }

        /// <summary>LOGFONT huruf ini (set karakter, keluarga, nama) seperti yang dipakai SelectionFont; dibaca sekali per huruf.</summary>
        private static (byte CharSet, byte Pitch, string Face) LogFontOf(Font f)
        {
            var map = _logFonts ??= new Dictionary<Font, (byte, byte, string)>(ReferenceEqualityComparer.Instance);
            if (map.TryGetValue(f, out var v)) return v;
            var lf = new LOGFONTW();
            f.ToLogFont(lf);
            v = (lf.lfCharSet, lf.lfPitchAndFamily, string.IsNullOrEmpty(lf.lfFaceName) ? f.Name : lf.lfFaceName);
            if (map.Count > 512) map.Clear();
            map[f] = v;
            return v;
        }

        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
        private sealed class LOGFONTW
        {
            public int lfHeight, lfWidth, lfEscapement, lfOrientation, lfWeight;
            public byte lfItalic, lfUnderline, lfStrikeOut, lfCharSet, lfOutPrecision, lfClipPrecision, lfQuality, lfPitchAndFamily;
            [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 32)] public string lfFaceName = "";
        }

        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
        private struct CHARFORMAT2W
        {
            public int cbSize; public uint dwMask; public uint dwEffects; public int yHeight; public int yOffset; public int crTextColor;
            public byte bCharSet; public byte bPitchAndFamily;
            [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 32)] public string szFaceName;
            public short wWeight; public short sSpacing; public int crBackColor; public int lcid; public int dwReserved;
            public short sStyle; public short wKerning; public byte bUnderlineType; public byte bAnimation; public byte bRevAuthor; public byte bUnderlineColor;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct SETTEXTEX { public uint flags; public uint codepage; }

        private const int EM_SETCHARFORMAT = 0x0444, EM_SETTEXTEX = 0x0461, SCF_SELECTION = 0x0001;
        private const uint CFM_BOLD = 0x1, CFM_ITALIC = 0x2, CFM_UNDERLINE = 0x4, CFM_STRIKEOUT = 0x8, CFM_SIZE = 0x80000000, CFM_COLOR = 0x40000000,
            CFM_FACE = 0x20000000, CFM_OFFSET = 0x10000000, CFM_CHARSET = 0x08000000, CFM_BACKCOLOR = 0x04000000;
        [DllImport("user32.dll", CharSet = CharSet.Unicode)] private static extern IntPtr SendMessage(IntPtr hWnd, int msg, IntPtr wParam, ref CHARFORMAT2W lParam);
        [DllImport("user32.dll")] private static extern IntPtr SendMessage(IntPtr hWnd, int msg, IntPtr wParam, IntPtr lParam);
        [DllImport("user32.dll", CharSet = CharSet.Unicode)] private static extern IntPtr SendMessage(IntPtr hWnd, int msg, ref SETTEXTEX wParam, string lParam);
        [DllImport("user32.dll")] private static extern IntPtr GetDC(IntPtr hwnd);
        [DllImport("user32.dll")] private static extern int ReleaseDC(IntPtr hwnd, IntPtr dc);
        [DllImport("gdi32.dll")] private static extern int GetDeviceCaps(IntPtr dc, int index);

        // PARAFORMAT2 (perataan rata kiri-kanan, indentasi, spasi) — tidak semua tersedia lewat properti RichTextBox
        [StructLayout(LayoutKind.Sequential)]
        private struct PARAFORMAT2
        {
            public int cbSize; public uint dwMask; public short wNumbering; public short wReserved; public int dxStartIndent; public int dxRightIndent; public int dxOffset;
            public short wAlignment; public short cTabCount; [MarshalAs(UnmanagedType.ByValArray, SizeConst = 32)] public int[] rgxTabs;
            public int dySpaceBefore; public int dySpaceAfter; public int dyLineSpacing; public short sStyle; public byte bLineSpacingRule; public byte bOutlineLevel;
            public short wShadingWeight; public short wShadingStyle; public short wNumberingStart; public short wNumberingStyle; public short wNumberingTab; public short wBorderSpace; public short wBorderWidth; public short wBorders;
        }
        [DllImport("user32.dll", CharSet = CharSet.Auto)] private static extern IntPtr SendMessage(IntPtr hWnd, int msg, IntPtr wParam, ref PARAFORMAT2 lParam);

        public void ApplyParaFormat()
        {
            if (!IsHandleCreated) { _renderPending = true; return; }   // diterapkan RenderAll saat handle dibuat
            var e = _ed.Doc.EffPara(Para.Pf);
            float z = _ed.Zoom;   // twip RichEdit sudah mengikuti DPI layar; kalikan zoom saja
            int T(int tw) => (int)Math.Round(tw * z);
            int left = e.Left ?? 0, first = e.FirstLine ?? 0;
            var pf = new PARAFORMAT2
            {
                cbSize = Marshal.SizeOf<PARAFORMAT2>(), rgxTabs = new int[32],
                dwMask = 0x1 | 0x2 | 0x4 | 0x8 | 0x40 | 0x80 | 0x100,
                dxStartIndent = T(HasLabel ? left : Math.Max(0, left + first)),
                dxOffset = HasLabel ? 0 : T(-first),
                dxRightIndent = T(e.Right ?? 0),
                wAlignment = (short)(e.Align switch { 1 => 3, 2 => 2, 3 => 4, _ => 1 }),
                dySpaceBefore = T(e.Before ?? 0),
                dySpaceAfter = T(e.After ?? 0),
            };
            int line = e.Line ?? 240;
            if (e.LineRule == "exact") { pf.bLineSpacingRule = 4; pf.dyLineSpacing = T(line); }
            else if (e.LineRule == "atLeast") { pf.bLineSpacingRule = 3; pf.dyLineSpacing = T(line); }
            else { pf.bLineSpacingRule = 5; pf.dyLineSpacing = (int)Math.Round(line / 240.0 * 20); }
            bool sup = _suppress; _suppress = true;
            int ss = SelectionStart, sl = SelectionLength;
            SelectAll();
            SendMessage(Handle, 0x447, IntPtr.Zero, ref pf);
            Select(ss, sl);
            _suppress = sup;
        }

        // ---------------------------------------------------------------- model dari ketikan
        protected override void OnTextChanged(EventArgs e)
        {
            base.OnTextChanged(e);
            if (_suppress || _ed.LoadingUi) return;
            var now = Text;
            var old = Para.Text;
            if (now == old) return;
            _ed.TypingSnapshot();
            var d = TextDiff.Align(old, now);
            var nf = new CharFmt[now.Length];
            for (int k = 0; k < old.Length; k++) { int j = d.OldToNew[k]; if (j >= 0 && j < nf.Length) nf[j] = k < Para.Fmts.Length ? Para.Fmts[k] : CharFmt.EMPTY; }
            var typed = new List<(int, int)>();
            foreach (var ins in d.Inserts)
            {
                CharFmt inherit = TypingFormat ?? (ins.At > 0 && ins.At - 1 < Para.Fmts.Length ? Para.Fmts[ins.At - 1] : Para.Fmts.Length > 0 ? Para.Fmts[0] : CharFmt.EMPTY);
                for (int j = ins.From; j < ins.To && j < nf.Length; j++) nf[j] = inherit;
                if (TypingFormat != null) typed.Add((ins.From, ins.To - ins.From));
            }
            for (int j = 0; j < nf.Length; j++) nf[j] ??= CharFmt.EMPTY;
            Para.Text = now; Para.Fmts = nf;
            if (typed.Count > 0)
            {
                _suppress = true;
                int ss = SelectionStart;
                foreach (var (s, l) in typed) ApplyRun(s, l, Base.Over(TypingFormat));
                Select(ss, 0);
                _suppress = false;
            }
            _ed.MarkDirty();
        }

        // ---------------------------------------------------------------- format seleksi
        public CharFmt FormatAtCaret()
        {
            int i = SelectionLength > 0 ? SelectionStart : SelectionStart - 1;
            var f = TypingFormat ?? (i >= 0 && i < Para.Fmts.Length ? Para.Fmts[i] : Para.Fmts.FirstOrDefault() ?? CharFmt.EMPTY);
            return Base.Over(f);
        }

        public CharFmt EffectiveAtSelection() => FormatAtCaret();

        public void ApplyCharFormat(Func<CharFmt, CharFmt> change)
        {
            int s = SelectionStart, l = SelectionLength;
            if (l == 0)
            {
                // tanpa seleksi: berlaku untuk ketikan berikutnya; bila paragraf kosong, juga tanda paragraf
                var cur = TypingFormat ?? (s > 0 && s - 1 < Para.Fmts.Length ? Para.Fmts[s - 1] : Para.Fmts.FirstOrDefault() ?? CharFmt.EMPTY);
                TypingFormat = change(cur);
                if (Para.Text.Length == 0) RenderAll();
                return;
            }
            var nf = (CharFmt[])Para.Fmts.Clone();
            if (nf.Length < Para.Text.Length) nf = nf.Concat(Enumerable.Repeat(CharFmt.EMPTY, Para.Text.Length - nf.Length)).ToArray();
            for (int k = s; k < s + l && k < nf.Length; k++) nf[k] = change(nf[k]);
            Para.Fmts = nf;
            RenderAll();
            Select(s, l);
            (Parent as ParaHost)?.UpdateLabel();
        }

        // ---------------------------------------------------------------- keyboard
        protected override void OnGotFocus(EventArgs e) { base.OnGotFocus(e); _ed.OnBoxFocused(this); }

        protected override void OnMouseDown(MouseEventArgs e) { TypingFormat = null; base.OnMouseDown(e); }

        protected override void OnSelectionChanged(EventArgs e)
        {
            base.OnSelectionChanged(e);
            if (!_suppress && Focused)
            {
                _ed.SyncToolbar();
                _ed.RevealCaret(this);   // mengetik / panah di paragraf yang sudah digulir menjauh: tampilkan lagi
            }
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                var m = ContextMenuStrip;
                ContextMenuStrip = null;
                m?.Dispose();
            }
            base.Dispose(disposing);
        }

        protected override void OnKeyDown(KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter && !e.Shift && !e.Control)
            {
                e.SuppressKeyPress = true; e.Handled = true;
                if (Cell != null && Cell.Locked) return;
                _ed.SplitParagraph(this);
                return;
            }
            if (e.KeyCode == Keys.Enter && e.Shift) { e.SuppressKeyPress = true; SelectedText = "\v"; return; }   // pindah baris di paragraf yang sama
            if (e.KeyCode == Keys.Back && SelectionLength == 0 && SelectionStart == 0 && !(Cell?.Locked ?? false)) { e.SuppressKeyPress = true; _ed.MergeWithPrevious(this); return; }
            if (e.KeyCode == Keys.Delete && SelectionLength == 0 && SelectionStart == TextLength && !(Cell?.Locked ?? false)) { e.SuppressKeyPress = true; _ed.MergeNext(this); return; }
            if (e.KeyCode == Keys.Up && !e.Shift && GetLineFromCharIndex(SelectionStart) == 0) { e.Handled = true; _ed.MoveFocus(this, -1); return; }
            if (e.KeyCode == Keys.Down && !e.Shift && GetLineFromCharIndex(SelectionStart) == GetLineFromCharIndex(TextLength)) { e.Handled = true; _ed.MoveFocus(this, 1); return; }
            if (e.KeyCode == Keys.Left && !e.Shift && SelectionStart == 0 && SelectionLength == 0) { e.Handled = true; _ed.MoveFocus(this, -1); return; }
            if (e.KeyCode == Keys.Right && !e.Shift && SelectionStart == TextLength && SelectionLength == 0) { e.Handled = true; _ed.MoveFocus(this, 1); return; }
            if (e.Control && e.KeyCode == Keys.V) { e.SuppressKeyPress = true; _ed.PasteText(this); return; }
            if (e.Shift && e.KeyCode == Keys.Insert) { e.SuppressKeyPress = true; _ed.PasteText(this); return; }
            if (e.KeyCode is Keys.Left or Keys.Right or Keys.Up or Keys.Down or Keys.Home or Keys.End) TypingFormat = null;
            base.OnKeyDown(e);
        }
    }
}
