using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Runtime.InteropServices;
using DepupOfficeDesktop.Core;
using DepupOfficeDesktop.Core.Office;

namespace DepupOfficeDesktop.Forms
{
    // =================================================================================================
    // Tata letak teks paragraf tanpa RichEdit
    // =================================================================================================
    // Dipakai untuk dua hal: perkiraan tinggi paragraf yang belum dibuatkan kotak (bilah gulir tepat sejak dokumen dibuka),
    // dan menggambar isi sel tabel yang belum disunting. Kotak RichEdit beserta jendelanya mahal dibuat (±3 ms per kotak),
    // jadi sel tabel besar digambar dari tata letak ini dan baru dibuatkan kotak saat diklik atau dituju. Pemenggalan baris,
    // posisi huruf, dan tinggi baris mengikuti RichEdit, sehingga sel tampak sama persis sebelum dan sesudah disunting.
    public partial class DocEditorForm
    {
        /// <summary>Lebar tiap huruf (U+0020–U+00FF), ascent dan descent di layar untuk satu huruf, dibaca dari GDI.</summary>
        internal sealed class GlyphMetrics
        {
            public readonly int[] Width = new int[224];
            public int Avg, Ascent, Descent;
            public int LineH => Ascent + Descent;
            public string Face = "Calibri";
            public int Px;
            public bool Bold, Italic;
            private IntPtr _font;

            public int Of(char c) => c >= ' ' && c <= 'ÿ' ? Width[c - ' '] : Avg;

            /// <summary>Huruf GDI untuk menggambar, dengan ukuran dan ketebalan yang sama seperti yang dipakai RichEdit.</summary>
            public IntPtr DrawFont()
            {
                if (_font == IntPtr.Zero) _font = CreateFontW(-Px, 0, 0, 0, Bold ? 700 : 400, Italic ? 1u : 0u, 0, 0, 1, 0, 0, 0, 0, Face);
                return _font;
            }

            public void ReleaseFont()
            {
                if (_font != IntPtr.Zero) { DeleteObject(_font); _font = IntPtr.Zero; }
            }
        }

        private readonly Dictionary<(string Face, int Px, bool Bold, bool Italic), GlyphMetrics> _glyphs = new();
        /// <summary>Huruf yang dilepas dari cache tetapi mungkin masih dipegang tata letak yang sedang digambar.</summary>
        private readonly List<GlyphMetrics> _retiredGlyphs = new();

        internal GlyphMetrics GlyphsOf(CharFmt f)
        {
            // ukuran yang sama dengan ParaBox.MakeFont: titik × zoom pada DPI layar
            float pt = (float)Math.Round(Math.Max(1f, (f.Sz ?? 22) / 2f * (f.Va is 1 or 2 ? 0.65f : 1f) * _zoom), 2);
            var key = (string.IsNullOrWhiteSpace(f.Font) ? "Calibri" : f.Font!, Math.Max(1, (int)Math.Round(pt * DeviceDpi / 72f)), f.B == true, f.I == true);
            if (_glyphs.TryGetValue(key, out var g)) return g;
            g = new GlyphMetrics { Face = key.Item1, Px = key.Item2, Bold = key.Item3, Italic = key.Item4 };
            IntPtr dc = GetDC(IntPtr.Zero), font = IntPtr.Zero, old = IntPtr.Zero;
            try
            {
                font = CreateFontW(-key.Item2, 0, 0, 0, key.Item3 ? 700 : 400, key.Item4 ? 1u : 0u, 0, 0, 1, 0, 0, 0, 0, key.Item1);
                if (dc == IntPtr.Zero || font == IntPtr.Zero) throw new InvalidOperationException();
                old = SelectObject(dc, font);
                if (!GetCharWidth32W(dc, 32, 255, g.Width) || !GetTextMetricsW(dc, out var tm)) throw new InvalidOperationException();
                g.Avg = Math.Max(1, tm.tmAveCharWidth);
                g.Ascent = Math.Max(1, tm.tmAscent);
                g.Descent = Math.Max(0, tm.tmDescent);
            }
            catch (InvalidOperationException)
            {
                // tanpa ukuran dari GDI: perkiraan kasar dari ukuran huruf
                g.Avg = Math.Max(1, (int)(key.Item2 * 0.45f));
                Array.Fill(g.Width, g.Avg);
                int lineH = (int)Math.Ceiling(key.Item2 * 1.22f);
                g.Ascent = Math.Max(1, (int)Math.Round(lineH * 0.78));
                g.Descent = Math.Max(0, lineH - g.Ascent);
            }
            finally
            {
                if (old != IntPtr.Zero) SelectObject(dc, old);
                if (font != IntPtr.Zero) DeleteObject(font);
                if (dc != IntPtr.Zero) ReleaseDC(IntPtr.Zero, dc);
            }
            if (_glyphs.Count > 256)
            {
                // huruf GDI untuk menggambar dilepas saat editor ditutup (bisa masih dipakai tata letak yang tersimpan)
                _retiredGlyphs.AddRange(_glyphs.Values);
                _glyphs.Clear();
            }
            _glyphs[key] = g;
            return g;
        }

        private void ReleaseGlyphFonts()
        {
            foreach (var g in _glyphs.Values) g.ReleaseFont();
            foreach (var g in _retiredGlyphs) g.ReleaseFont();
            _retiredGlyphs.Clear();
        }

        /// <summary>Satu baris teks: huruf [Start, End), posisi dalam kotak paragraf (Top dari atas kotak, X dari tepi kiri teks).</summary>
        internal sealed class LaidLine
        {
            public int Start, End, Top, Height, Ascent, Natural, X, Avail;
            /// <summary>Lebar huruf di baris ini tanpa spasi di akhir baris (untuk rata tengah / kanan).</summary>
            public int Width;
            /// <summary>Baris terakhir paragraf atau sebelum ganti baris (Shift+Enter): rata kiri-kanan tidak meregang di sini.</summary>
            public bool EndsSegment;
        }

        /// <summary>Hasil tata letak lengkap untuk digambar: baris, lebar dan huruf tiap karakter, format efektif tiap karakter.</summary>
        internal sealed class ParaLayout
        {
            public readonly List<LaidLine> Lines = new();
            public int[] W = Array.Empty<int>();
            public GlyphMetrics[] G = Array.Empty<GlyphMetrics>();
            public CharFmt[] F = Array.Empty<CharFmt>();
            public int TextHeight;
            public int Align;
            public string? LineRule;
        }

        /// <summary>
        /// Penggal teks paragraf menjadi baris seperti RichEdit lalu kembalikan tingginya (termasuk spasi sebelum/sesudah, tanpa
        /// 2 piksel tepi bawah kotak). Kata pindah baris utuh (setelah spasi atau tanda hubung), kata yang lebih panjang dari
        /// baris dipenggal per huruf, spasi di akhir baris menggantung, tiap baris setinggi ascent + descent terbesar di baris
        /// itu dikali aturan spasi barisnya, dan ganti baris (Shift+Enter) memulai paragraf RichEdit baru: indentasi baris
        /// pertama dan spasi sebelum/sesudah berlaku lagi.
        /// </summary>
        private int LayoutText(EPara p, int width, ParaLayout? into)
        {
            var eff = _doc.EffPara(p.Pf);
            // indentasi seperti ParaBox.ApplyParaFormat: baris pertama mulai di kiri + baris pertama, baris berikutnya di kiri;
            // paragraf berlabel daftar mulai di kiri (labelnya digambar terpisah di kiri + baris pertama)
            int left = eff.Left ?? 0, first = eff.FirstLine ?? 0;
            bool label = _labels.ContainsKey(p);
            int startFirst = label ? Px(Math.Max(0, left)) : Px(Math.Max(0, left + first));
            int startRest = label ? startFirst : Px(Math.Max(0, Math.Max(0, left + first) - first));
            int inner = width - Px(Math.Max(0, eff.Right ?? 0)) - 2;
            int availFirst = Math.Max(4, inner - startFirst), availRest = Math.Max(4, inner - startRest);
            int before = Px(eff.Before ?? 0), after = Px(eff.After ?? 0);
            string? lineRule = eff.LineRule;
            int line = eff.Line ?? 240;
            int rulePx = Px(line);
            // spasi kelipatan dalam 1/20 baris, sama dengan dyLineSpacing PARAFORMAT2 di ParaBox.ApplyParaFormat
            int twentieths = (int)Math.Max(1, Math.Round(line / 240.0 * 20));
            int LineHeight(int natural) => lineRule switch
            {
                "exact" => Math.Max(1, rulePx),
                "atLeast" => Math.Max(natural, rulePx),
                // dibulatkan seperti RichEdit: tepat setengah piksel ke atas (spasi 1,5 dengan tinggi alami 15 = 23, bukan 22)
                _ => (natural * twentieths + 10) / 20,
            };

            string t = p.Text;
            int n = t.Length;
            var W = new int[n];
            var G = new GlyphMetrics[n];
            var F = into != null ? new CharFmt[n] : null;
            var b = _doc.RunBase(p.Pf);
            var g0 = GlyphsOf(b.Over(p.Fmts.FirstOrDefault()));   // paragraf kosong: tinggi barisnya dari huruf tanda paragraf
            for (int k = 0; k < n;)
            {
                var fk = k < p.Fmts.Length ? p.Fmts[k] : CharFmt.EMPTY;
                int j = k;
                while (j < n && (j < p.Fmts.Length ? p.Fmts[j] : CharFmt.EMPTY) == fk) j++;
                var ef = b.Over(fk);
                var g = GlyphsOf(ef);
                for (int i = k; i < j; i++) { G[i] = g; W[i] = g.Of(t[i]); if (F != null) F[i] = ef; }
                k = j;
            }

            int total = before, avail = availFirst, start = startFirst, lineStart = 0, lineW = 0, trail = 0, lineA = 0, lineD = 0;
            int wordStart = -1, wordW = 0, tab = Math.Max(4, Px(720));
            void Grow(GlyphMetrics g)
            {
                if (g.Ascent > lineA) lineA = g.Ascent;
                if (g.Descent > lineD) lineD = g.Descent;
            }
            void EndLine(int end, GlyphMetrics emptyG, bool endsSegment)
            {
                int a = lineA, d = lineD;
                if (a == 0 && d == 0) { a = emptyG.Ascent; d = emptyG.Descent; }
                int h = LineHeight(a + d);
                into?.Lines.Add(new LaidLine
                {
                    Start = lineStart, End = end, Top = total, Height = h, Ascent = a, Natural = a + d,
                    X = start, Avail = avail, Width = lineW - trail, EndsSegment = endsSegment,
                });
                total += h;
                lineStart = end; lineW = 0; trail = 0; lineA = 0; lineD = 0; avail = availRest; start = startRest;
            }
            void Take(int from, int to, int w)
            {
                for (int i = from; i < to; i++) Grow(G[i]);
                lineW += w; trail = 0;
            }
            void Commit(int end)
            {
                if (wordStart < 0) return;
                if (lineW > 0 && lineW + wordW > avail) EndLine(wordStart, G[wordStart], false);
                while (wordW > avail)
                {
                    // kata lebih panjang dari baris: sebanyak mungkin huruf di baris ini, paling sedikit satu
                    int acc = 0, k = wordStart;
                    while (k < end && acc + W[k] <= avail) acc += W[k++];
                    if (k == wordStart) acc = W[k++];
                    Take(wordStart, k, acc);
                    EndLine(k, G[k - 1], false);
                    wordStart = k; wordW -= acc;
                }
                Take(wordStart, end, wordW);
                wordStart = -1; wordW = 0;
            }
            for (int i = 0; i < n; i++)
            {
                char c = t[i];
                switch (c)
                {
                    case '\n':
                        // pindah baris di paragraf yang sama (VT di ParaBox): tanpa spasi paragraf, baris berikutnya memakai
                        // indentasi baris lanjutan, sama dengan Word dan RichEdit
                        Commit(i);
                        EndLine(i, G[i], true);
                        lineStart = i + 1;
                        break;
                    case ' ':
                        Commit(i);
                        lineW += W[i]; trail += W[i];   // spasi di akhir baris tidak memindahkan baris
                        Grow(G[i]);
                        break;
                    case '\t':
                        Commit(i);
                        Grow(G[i]);
                        lineW = (lineW / tab + 1) * tab; trail = 0;
                        if (lineW > avail) { EndLine(i, G[i], false); lineW = tab; Grow(G[i]); }
                        break;
                    default:
                        if (wordStart < 0) wordStart = i;
                        wordW += W[i];
                        if (c == '-') Commit(i + 1);   // baris boleh dipenggal setelah tanda hubung
                        break;
                }
            }
            Commit(n);
            EndLine(n, n > 0 ? G[n - 1] : g0, true);
            total += after;
            if (into != null)
            {
                into.W = W; into.G = G; into.F = F!;
                into.TextHeight = total;
                into.Align = eff.Align ?? 0;
                into.LineRule = lineRule;
            }
            return total;
        }

        /// <summary>
        /// Tata letak untuk menggambar paragraf ini tanpa kotak RichEdit; null = paragraf perlu kotak sungguhan untuk tampil
        /// tepat (gambar, label daftar, tab, garis bawah/coret, sorotan, superskrip, huruf di luar Latin-1, spasi baris yang
        /// memotong huruf, atau rata kiri-kanan yang meregang).
        /// </summary>
        internal ParaLayout? PaintLayout(EPara p, int width)
        {
            if (p.Images.Count > 0 || p.HasObject || p.PageBreak || _labels.ContainsKey(p)) return null;
            foreach (char c in p.Text) if (c != '\n' && (c < ' ' || c > 'ÿ')) return null;
            var lay = new ParaLayout();
            int h = LayoutText(p, width, lay);
            if (h + 2 > MaxBoxHeight || lay.Align is < 0 or > 3) return null;
            for (int i = 0; i < lay.F.Length; i++)
            {
                var f = lay.F[i];
                if (f.U == true || f.S == true || f.Va is 1 or 2 || f.Bg is not (null or CharFmt.NONE)) return null;
            }
            var eff = _doc.EffPara(p.Pf);
            if (lay.LineRule is not ("exact" or "atLeast") && Math.Round((eff.Line ?? 240) / 240.0 * 20) < 20) return null;   // baris lebih rapat dari tunggal
            foreach (var ln in lay.Lines)
            {
                if (ln.Height < ln.Natural) return null;                  // spasi tepat lebih kecil dari huruf: terpotong
                if (lay.Align == 3 && !ln.EndsSegment) return null;       // rata kiri-kanan meregangkan baris ini
            }
            return lay;
        }

        /// <summary>
        /// Gambar paragraf dari tata letaknya pada <paramref name="hdc"/>, dengan (ox, oy) = pojok kiri atas kotak paragraf.
        /// Huruf diletakkan per karakter dengan lebar yang sama seperti saat memenggal baris, di garis dasar yang sama
        /// seperti RichEdit: spasi tambahan "kelipatan" di bawah teks, spasi "tepat" dan "paling sedikit" di atasnya.
        /// </summary>
        internal static void PaintLayout(IntPtr hdc, EPara p, ParaLayout lay, int ox, int oy)
        {
            string t = p.Text;
            int oldMode = SetBkMode(hdc, 1);            // TRANSPARENT
            uint oldAlign = SetTextAlign(hdc, 24);      // TA_BASELINE | TA_LEFT
            IntPtr oldFont = IntPtr.Zero;
            bool below = lay.LineRule is "exact" or "atLeast";
            int[] dx = new int[Math.Max(1, t.Length)];
            try
            {
                foreach (var ln in lay.Lines)
                {
                    int end = ln.End;
                    while (end > ln.Start && (t[end - 1] == ' ' || t[end - 1] == '\n')) end--;
                    if (end <= ln.Start) continue;
                    int x = ox + 1 + ln.X + lay.Align switch { 1 => (ln.Avail - ln.Width) / 2, 2 => ln.Avail - ln.Width, _ => 0 };
                    int baseline = oy + ln.Top + (below ? ln.Height - ln.Natural : 0) + ln.Ascent;
                    for (int i = ln.Start; i < end;)
                    {
                        var g = lay.G[i];
                        var color = lay.F[i].Color;
                        int j = i, w = 0;
                        while (j < end && ReferenceEquals(lay.G[j], g) && lay.F[j].Color == color) { dx[j - i] = lay.W[j]; w += lay.W[j]; j++; }
                        var font = g.DrawFont();
                        if (font != IntPtr.Zero)
                        {
                            var prev = SelectObject(hdc, font);
                            if (oldFont == IntPtr.Zero) oldFont = prev;
                            SetTextColor(hdc, ColorTranslator.ToWin32(ParaBox.ColorOf(color, Color.Black)));
                            ExtTextOutW(hdc, x, baseline, 0, IntPtr.Zero, t.Substring(i, j - i), (uint)(j - i), dx);
                        }
                        x += w; i = j;
                    }
                }
            }
            finally
            {
                if (oldFont != IntPtr.Zero) SelectObject(hdc, oldFont);
                SetTextAlign(hdc, oldAlign);
                SetBkMode(hdc, oldMode);
            }
        }

        /// <summary>Uji: gambar paragraf selebar <paramref name="width"/> ke bitmap seperti saat tampil di sel tabel.</summary>
        internal Bitmap? RenderParaForTest(EPara p, int width, int height, Color back)
        {
            var lay = PaintLayout(p, width);
            if (lay == null) return null;
            // DC memori GDI seperti penyangga gambar WinForms: ClearType butuh permukaan GDI sungguhan, bukan HDC sementara GDI+
            IntPtr screen = GetDC(IntPtr.Zero), mem = CreateCompatibleDC(screen), hbmp = CreateCompatibleBitmap(screen, width, height);
            IntPtr old = SelectObject(mem, hbmp), brush = CreateSolidBrush(ColorTranslator.ToWin32(back));
            try
            {
                var r = new RECT { Right = width, Bottom = height };
                FillRect(mem, ref r, brush);
                PaintLayout(mem, p, lay, 0, 0);
                SelectObject(mem, old);
                return Image.FromHbitmap(hbmp);
            }
            finally
            {
                DeleteObject(brush);
                DeleteObject(hbmp);
                DeleteDC(mem);
                ReleaseDC(IntPtr.Zero, screen);
            }
        }

        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
        private struct TEXTMETRICW
        {
            public int tmHeight, tmAscent, tmDescent, tmInternalLeading, tmExternalLeading, tmAveCharWidth, tmMaxCharWidth, tmWeight, tmOverhang, tmDigitizedAspectX, tmDigitizedAspectY;
            public char tmFirstChar, tmLastChar, tmDefaultChar, tmBreakChar;
            public byte tmItalic, tmUnderlined, tmStruckOut, tmPitchAndFamily, tmCharSet;
        }
        [DllImport("gdi32.dll", CharSet = CharSet.Unicode)] private static extern IntPtr CreateFontW(int height, int width, int escapement, int orientation, int weight, uint italic, uint underline, uint strikeOut, uint charSet, uint outPrecision, uint clipPrecision, uint quality, uint pitchAndFamily, string face);
        [DllImport("gdi32.dll")] private static extern IntPtr SelectObject(IntPtr dc, IntPtr obj);
        [DllImport("gdi32.dll")] private static extern bool DeleteObject(IntPtr obj);
        [DllImport("gdi32.dll", CharSet = CharSet.Unicode)] private static extern bool GetCharWidth32W(IntPtr dc, uint first, uint last, [Out] int[] widths);
        [DllImport("gdi32.dll", CharSet = CharSet.Unicode)] private static extern bool GetTextMetricsW(IntPtr dc, out TEXTMETRICW tm);
        [DllImport("gdi32.dll")] private static extern int SetBkMode(IntPtr dc, int mode);
        [DllImport("gdi32.dll")] private static extern uint SetTextAlign(IntPtr dc, uint align);
        [DllImport("gdi32.dll")] private static extern int SetTextColor(IntPtr dc, int color);
        [DllImport("gdi32.dll", CharSet = CharSet.Unicode)] private static extern bool ExtTextOutW(IntPtr dc, int x, int y, uint options, IntPtr rect, string text, uint count, int[] dx);
        [DllImport("user32.dll")] private static extern IntPtr GetDC(IntPtr hwnd);
        [DllImport("user32.dll")] private static extern int ReleaseDC(IntPtr hwnd, IntPtr dc);
        [StructLayout(LayoutKind.Sequential)] private struct RECT { public int Left, Top, Right, Bottom; }
        [DllImport("gdi32.dll")] private static extern IntPtr CreateCompatibleDC(IntPtr dc);
        [DllImport("gdi32.dll")] private static extern IntPtr CreateCompatibleBitmap(IntPtr dc, int w, int h);
        [DllImport("gdi32.dll")] private static extern bool DeleteDC(IntPtr dc);
        [DllImport("gdi32.dll")] private static extern IntPtr CreateSolidBrush(int color);
        [DllImport("user32.dll")] private static extern int FillRect(IntPtr dc, ref RECT r, IntPtr brush);
    }
}
