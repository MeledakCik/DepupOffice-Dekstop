using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using DepupOfficeDesktop.Core;

namespace DepupOfficeDesktop.Controls
{
    /// <summary>
    /// Isi catatan teks dengan format yang sama dengan Android (NoteEditActivity): tebal &amp; miring tersimpan sebagai
    /// <see cref="Note.Marks"/>, daftar berpoin / bernomor otomatis (<see cref="NoteText"/>). Tempel selalu teks polos,
    /// dan pintasan bawaan RichEdit (rata, spasi baris, dll.) dimatikan agar isi tetap sesuai format catatan.
    /// </summary>
    public sealed class NoteBodyBox : RichTextBox
    {
        private readonly Font[] _fonts = new Font[4];
        private bool _muting;
        private (int at, char ch)? _typed;

        /// <summary>Isi atau format berubah oleh pengguna.</summary>
        public event EventHandler? BodyChanged;
        /// <summary>Kursor/pilihan pindah atau gaya ketikan berubah: tombol Tebal/Miring perlu dicat ulang.</summary>
        public event EventHandler? FormatStateChanged;

        public string Placeholder { get; set; } = "";

        public NoteBodyBox(Font baseFont)
        {
            _fonts[0] = baseFont;
            _fonts[Note.BOLD] = new Font(baseFont, FontStyle.Bold);
            _fonts[Note.ITALIC] = new Font(baseFont, FontStyle.Italic);
            _fonts[Note.BOLD | Note.ITALIC] = new Font(baseFont, FontStyle.Bold | FontStyle.Italic);
            Font = baseFont;
            BorderStyle = BorderStyle.None;
            DetectUrls = false;
            EnableAutoDragDrop = false;
            AcceptsTab = false;
            ScrollBars = RichTextBoxScrollBars.Vertical;
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing) for (int i = 1; i < _fonts.Length; i++) _fonts[i]?.Dispose();
            base.Dispose(disposing);
        }

        private static int StyleOf(Font? f) => f == null ? 0 : (f.Bold ? Note.BOLD : 0) | (f.Italic ? Note.ITALIC : 0);

        // ------------------------------------------------------------------ muat / simpan

        /// <summary>Tampilkan isi + format tersimpan (rentang di luar isi diabaikan).</summary>
        public void Load(string body, IEnumerable<int[]> marks)
        {
            // format RichEdit hanya bisa dipasang setelah handle ada (kontrol biasanya dimuat sebelum masuk form)
            if (!IsHandleCreated) { _pending = (body, marks.Select(m => (int[])m.Clone()).ToList()); Text = body.Replace("\r\n", "\n"); return; }
            _pending = null;
            _muting = true;
            try
            {
                Text = body.Replace("\r\n", "\n");
                var styles = new int[Text.Length];
                foreach (var m in marks)
                {
                    int a = Math.Clamp(m[0], 0, styles.Length), z = Math.Clamp(m[1], a, styles.Length);
                    for (int i = a; i < z; i++) styles[i] |= m[2] & (Note.BOLD | Note.ITALIC);
                }
                ApplyStyles(0, styles);
                Select(0, 0);
                SelectionFont = _fonts[0];
                ClearUndo();
            }
            finally { _muting = false; }
        }

        private (string body, List<int[]> marks)? _pending;

        protected override void OnHandleCreated(EventArgs e)
        {
            base.OnHandleCreated(e);
            if (_pending is { } p) Load(p.body, p.marks);
        }

        /// <summary>Gaya per karakter isi saat ini.</summary>
        public int[] Styles()
        {
            string t = Text;
            var output = new int[t.Length];
            if (t.Length == 0) return output;
            if (!IsHandleCreated)
            {
                foreach (var m in _pending?.marks ?? new List<int[]>())
                    for (int i = Math.Clamp(m[0], 0, t.Length); i < Math.Clamp(m[1], 0, t.Length); i++) output[i] |= m[2] & (Note.BOLD | Note.ITALIC);
                return output;
            }
            Freeze(() =>
            {
                // galop: rentang bergaya seragam dibaca sekaligus (SelectionFont null = campuran)
                int i = 0;
                while (i < t.Length)
                {
                    int len = Math.Min(64, t.Length - i);
                    while (true)
                    {
                        Select(i, len);
                        // SelectionFont WinForms melaporkan "biasa" bila tebal/miring campuran: baca mask RichEdit langsung
                        var cf = new CHARFORMATW { cbSize = Marshal.SizeOf<CHARFORMATW>() };
                        SendMessage(Handle, EM_GETCHARFORMAT, (IntPtr)SCF_SELECTION, ref cf);
                        bool uniform = (cf.dwMask & (CFM_BOLD | CFM_ITALIC)) == (CFM_BOLD | CFM_ITALIC);
                        if (uniform || len == 1)
                        {
                            int st = ((cf.dwEffects & CFE_BOLD) != 0 ? Note.BOLD : 0) | ((cf.dwEffects & CFE_ITALIC) != 0 ? Note.ITALIC : 0);
                            for (int k = 0; k < len; k++) output[i + k] = st;
                            i += len;
                            break;
                        }
                        len = Math.Max(1, len / 2);
                    }
                }
            });
            return output;
        }

        public List<int[]> Marks() => NoteText.MarksFromStyles(Styles());

        private void ApplyStyles(int start, int[] styles)
        {
            int i = 0;
            while (i < styles.Length)
            {
                int j = i;
                while (j < styles.Length && styles[j] == styles[i]) j++;
                Select(start + i, j - i);
                SelectionFont = _fonts[styles[i]];
                i = j;
            }
        }

        // ------------------------------------------------------------------ tebal / miring

        /// <summary>Gaya di posisi kursor (atau ketikan berikutnya).</summary>
        public bool Has(int style)
        {
            if (SelectionLength > 0) { var f = SelectionFont; return f != null && (StyleOf(f) & style) != 0; }
            return (StyleOf(SelectionFont) & style) != 0;
        }

        /// <summary>Teks terpilih: dipasang, atau dilepas bila seluruhnya sudah. Tanpa pilihan: untuk ketikan berikutnya.</summary>
        public void ToggleStyle(int style)
        {
            int a = SelectionStart, n = SelectionLength;
            if (n == 0)
            {
                SelectionFont = _fonts[StyleOf(SelectionFont) ^ style];
                FormatStateChanged?.Invoke(this, EventArgs.Empty);
                return;
            }
            var all = Styles();
            var part = all.Skip(a).Take(n).ToArray();
            bool on = part.All(s => (s & style) != 0);
            for (int k = 0; k < part.Length; k++) part[k] = on ? part[k] & ~style : part[k] | style;
            Freeze(() => { ApplyStyles(a, part); Select(a, n); });
            BodyChanged?.Invoke(this, EventArgs.Empty);
            FormatStateChanged?.Invoke(this, EventArgs.Empty);
        }

        // ------------------------------------------------------------------ poin / nomor

        public void ToggleList(bool numbered)
        {
            var edits = NoteText.ToggleList(Text, SelectionStart, SelectionStart + SelectionLength, numbered);
            if (edits.Count == 0) return;
            int caretLine = Text.LastIndexOf('\n', Math.Max(0, SelectionStart - 1)) + 1;
            _muting = true;
            try { foreach (var e in edits) Replace(e); }
            finally { _muting = false; }
            // kursor ke akhir baris pertama yang diubah
            int end = Text.IndexOf('\n', Math.Min(caretLine, Text.Length));
            Select(end < 0 ? Text.Length : end, 0);
            BodyChanged?.Invoke(this, EventArgs.Empty);
        }

        private void Replace(NoteText.Edit e)
        {
            Select(e.Start, e.Length);
            SelectedText = e.Text;
            // awalan poin/nomor selalu polos
            if (e.Text.Length > 0) { Select(e.Start, e.Text.Length); SelectionFont = _fonts[0]; }
        }

        // ------------------------------------------------------------------ ketikan

        protected override void OnKeyPress(KeyPressEventArgs e)
        {
            if (e.KeyChar is ' ' or '\r' && !ReadOnly) _typed = (SelectionStart, e.KeyChar == '\r' ? '\n' : ' ');
            base.OnKeyPress(e);
        }

        protected override void OnTextChanged(EventArgs e)
        {
            base.OnTextChanged(e);
            if (_muting) return;
            if (_typed is { } t)
            {
                _typed = null;
                string text = Text;
                var edit = t.at < text.Length && text[t.at] == t.ch
                    ? (t.ch == ' ' ? NoteText.AutoBullet(text, t.at) : NoteText.AutoContinue(text, t.at))
                    : null;
                if (edit is { } ed)
                {
                    var font = SelectionFont;
                    _muting = true;
                    try
                    {
                        Select(ed.Start, ed.Length);
                        SelectedText = ed.Text;
                        Select(ed.Start + ed.Text.Length, 0);
                        if (font != null) SelectionFont = font;
                    }
                    finally { _muting = false; }
                }
            }
            BodyChanged?.Invoke(this, EventArgs.Empty);
        }

        protected override void OnSelectionChanged(EventArgs e)
        {
            base.OnSelectionChanged(e);
            if (!_muting) FormatStateChanged?.Invoke(this, EventArgs.Empty);
        }

        protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
        {
            switch (keyData)
            {
                case Keys.Control | Keys.B: ToggleStyle(Note.BOLD); return true;
                case Keys.Control | Keys.I: ToggleStyle(Note.ITALIC); return true;
                case Keys.Control | Keys.V:
                case Keys.Shift | Keys.Insert:
                    PastePlain(); return true;
                // pintasan RichEdit yang mengubah tata letak paragraf — tidak dikenal format catatan
                case Keys.Control | Keys.E: case Keys.Control | Keys.L: case Keys.Control | Keys.R: case Keys.Control | Keys.J:
                case Keys.Control | Keys.D1: case Keys.Control | Keys.D2: case Keys.Control | Keys.D5:
                case Keys.Control | Keys.Oemplus: case Keys.Control | Keys.Shift | Keys.Oemplus:
                case Keys.Control | Keys.Shift | Keys.A: case Keys.Control | Keys.Shift | Keys.L:
                case Keys.Control | Keys.Shift | Keys.Oemcomma: case Keys.Control | Keys.Shift | Keys.OemPeriod:
                    return true;
            }
            return base.ProcessCmdKey(ref msg, keyData);
        }

        /// <summary>Tempel sebagai teks polos (gaya mengikuti posisi kursor), seperti Android.</summary>
        public void PastePlain()
        {
            if (ReadOnly) return;
            string? clip = null;
            try { if (Clipboard.ContainsText()) clip = Clipboard.GetText(); } catch (ExternalException) { }
            if (string.IsNullOrEmpty(clip)) return;
            var font = SelectionLength == 0 ? SelectionFont : _fonts[StyleOf(SelectionFont)];
            int at = SelectionStart;
            string plain = clip.Replace("\r\n", "\n").Replace('\r', '\n');
            SelectedText = plain;
            if (font != null) { Select(at, plain.Length); SelectionFont = font; Select(at + plain.Length, 0); }
        }

        // ------------------------------------------------------------------ placeholder & redraw

        protected override void WndProc(ref Message m)
        {
            base.WndProc(ref m);
            if (m.Msg == 0x000F && TextLength == 0 && Placeholder.Length > 0)   // WM_PAINT
            {
                using var g = CreateGraphics();
                var c = Color.FromArgb(150, ForeColor);
                TextRenderer.DrawText(g, Placeholder, _fonts[0], new Point(1, 1), c, BackColor, TextFormatFlags.NoPrefix);
            }
        }

        protected override void OnEnter(EventArgs e) { base.OnEnter(e); Invalidate(); }
        protected override void OnLeave(EventArgs e) { base.OnLeave(e); Invalidate(); }

        [DllImport("user32.dll")] private static extern IntPtr SendMessage(IntPtr h, int msg, IntPtr w, IntPtr l);
        [DllImport("user32.dll")] private static extern IntPtr SendMessage(IntPtr h, int msg, IntPtr w, ref Point l);
        private const int WM_SETREDRAW = 0x000B, EM_GETSCROLLPOS = 0x04DD, EM_SETSCROLLPOS = 0x04DE;
        private const int EM_GETCHARFORMAT = 0x043A, SCF_SELECTION = 0x0001;
        private const uint CFM_BOLD = 0x1, CFM_ITALIC = 0x2, CFE_BOLD = 0x1, CFE_ITALIC = 0x2;

        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
        private struct CHARFORMATW
        {
            public int cbSize;
            public uint dwMask;
            public uint dwEffects;
            public int yHeight;
            public int yOffset;
            public int crTextColor;
            public byte bCharSet;
            public byte bPitchAndFamily;
            [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 32)] public string szFaceName;
        }

        [DllImport("user32.dll", CharSet = CharSet.Unicode)] private static extern IntPtr SendMessage(IntPtr h, int msg, IntPtr w, ref CHARFORMATW l);

        /// <summary>Jalankan tanpa kedip &amp; tanpa menggeser gulungan; pilihan dikembalikan.</summary>
        private void Freeze(Action a)
        {
            bool was = _muting;
            _muting = true;
            int s = SelectionStart, n = SelectionLength;
            var font = n == 0 ? SelectionFont : null;
            var pos = Point.Empty;
            bool live = IsHandleCreated;
            if (live) { SendMessage(Handle, EM_GETSCROLLPOS, IntPtr.Zero, ref pos); SendMessage(Handle, WM_SETREDRAW, IntPtr.Zero, IntPtr.Zero); }
            try
            {
                a();
                Select(s, n);
                if (font != null) SelectionFont = font;
            }
            finally
            {
                if (live)
                {
                    SendMessage(Handle, EM_SETSCROLLPOS, IntPtr.Zero, ref pos);
                    SendMessage(Handle, WM_SETREDRAW, (IntPtr)1, IntPtr.Zero);
                    Invalidate();
                }
                _muting = was;
            }
        }
    }
}
