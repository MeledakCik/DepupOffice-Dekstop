using System;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Linq;
using System.Text.RegularExpressions;
using System.Windows.Forms;
using DepupOfficeDesktop.Core;
using DepupOfficeDesktop.Core.Office;

namespace DepupOfficeDesktop.Forms
{
    // Editor Word: header & footer, nomor halaman, dan tautan. Bagian lain kelas ini ada di DocEditorForm*.cs.
    public partial class DocEditorForm
    {
        // ================================================================ header & footer di margin kertas
        /// <summary>Margin header (1) / footer (2) di bawah mouse; 0 = bukan.</summary>
        private int _hfHover;
        /// <summary>Kertas selalu putih (juga di tema gelap), jadi warna penanda di atasnya tetap.</summary>
        private static readonly Color HfInk = Color.FromArgb(118, 118, 118), HfHint = Color.FromArgb(150, 150, 150), HfMark = Color.FromArgb(43, 87, 154);

        private void HookHeaderFooter()
        {
            _vp.PaperPainted += PaintHeaderFooter;
            _vp.MouseMove += (s, e) => SetHfHover(HfZoneAt(e.Location));
            _vp.MouseLeave += (s, e) => SetHfHover(0);
            _vp.MouseDoubleClick += (s, e) =>
            {
                if (e.Button != MouseButtons.Left) return;
                int zone = HfZoneAt(e.Location);
                if (zone > 0) BeginInvoke(new Action(() => HeaderFooterDialog(zone == 2)));
            };
        }

        private void SetHfHover(int zone)
        {
            if (zone == _hfHover) return;
            _hfHover = zone;
            _vp.Invalidate();
            UpdateHint();
        }

        /// <summary>Margin atas dan bawah kertas di layar: tempat header dan footer.</summary>
        private (Rectangle Header, Rectangle Footer) HfBands()
        {
            var paper = _vp.PaperBounds;
            int top = Math.Min(Px(Page.Top), paper.Height / 2), bottom = Math.Min(Px(Page.Bottom), paper.Height / 2);
            return (new Rectangle(paper.Left, paper.Top, paper.Width, top), new Rectangle(paper.Left, paper.Bottom - bottom, paper.Width, bottom));
        }

        internal int HfZoneAt(Point p)
        {
            var (h, f) = HfBands();
            return h.Contains(p) ? 1 : f.Contains(p) ? 2 : 0;
        }

        /// <summary>Baris header / footer: 1,27 cm dari tepi kertas seperti bawaan Word, tanpa menimpa teks dokumen.</summary>
        private Rectangle HfLine(Rectangle band, bool header, int lineH)
        {
            int off = Math.Min(Px(720), Math.Max(0, band.Height - lineH - Theme.S(4)));
            int y = header ? band.Top + off : band.Bottom - off - lineH;
            return new Rectangle(band.Left + Px(Page.Left), y, Math.Max(1, Px(Page.TextWidth)), lineH);
        }

        private void PaintHeaderFooter(object? sender, PaintEventArgs e)
        {
            var g = e.Graphics;
            var (hb, fb) = HfBands();
            var font = ParaBox.MakeFont(_doc.RunBase(new ParaFmt()) with { B = null, I = null, U = null, S = null, Va = null }, _zoom);
            const TextFormatFlags F = TextFormatFlags.SingleLine | TextFormatFlags.NoPrefix | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPadding;
            int lineH = TextRenderer.MeasureText(g, "Ag", font, Size.Empty, F).Height;
            var hf = _doc.Hf;
            Draw(hb, true, hf.Header, hf.KeepHeader, _doc.HeaderPreview, _doc.HeaderPicture);
            Draw(fb, false, hf.Footer, hf.KeepFooter, _doc.FooterPreview, _doc.FooterPicture);

            void Draw(Rectangle band, bool header, HfText t, bool keep, string preview, bool picture)
            {
                if (band.Height <= 0 || !band.IntersectsWith(e.ClipRectangle)) return;
                var line = HfLine(band, header, lineH);
                string what = header ? "Header" : "Footer";
                if (keep)
                {
                    // header bawaan berkas yang tidak bisa diwakili teks (mis. kop surat bergambar): ringkasannya saja
                    string note = preview.Length > 0 ? (picture ? "[gambar] " : "") + preview : what + (picture ? " bergambar dari berkas" : " dari berkas");
                    TextRenderer.DrawText(g, note, font, line, HfInk, F | TextFormatFlags.Left);
                }
                else
                {
                    var zones = new[] { t.Left, t.Center, t.Right };
                    int n = zones.Count(z => z.Length > 0);
                    for (int i = 0; i < 3; i++)
                    {
                        if (zones[i].Length == 0) continue;
                        var r = line;
                        // beberapa zona: masing-masing dibatasi bagiannya supaya teks panjang tidak saling menimpa
                        if (n > 1 && zones[1].Length > 0) r = new Rectangle(line.Left + i * line.Width / 3, line.Top, line.Width / 3, line.Height);
                        else if (n > 1) r = new Rectangle(line.Left + (i == 0 ? 0 : line.Width / 2), line.Top, line.Width / 2, line.Height);
                        var align = i switch { 0 => TextFormatFlags.Left, 1 => TextFormatFlags.HorizontalCenter, _ => TextFormatFlags.Right };
                        TextRenderer.DrawText(g, zones[i], font, r, HfInk, F | align);
                    }
                }
                if (_hfHover != (header ? 1 : 2)) return;
                // disorot saat ditunjuk mouse: kotak putus-putus dan label di margin kiri, seperti Word
                var box = Rectangle.Inflate(line, Theme.S(6), Theme.S(3));
                using (var pen = new Pen(HfMark) { DashStyle = DashStyle.Dash }) g.DrawRectangle(pen, box);
                if (!keep && t.IsEmpty)
                    TextRenderer.DrawText(g, "Klik dua kali untuk menambah " + what.ToLowerInvariant(), font, line, HfHint, F | TextFormatFlags.HorizontalCenter);
                const TextFormatFlags T = TextFormatFlags.SingleLine | TextFormatFlags.NoPrefix | TextFormatFlags.Right;
                var tag = TextRenderer.MeasureText(g, what, font, Size.Empty, T);
                if (box.Left - band.Left > tag.Width + Theme.S(12))
                    TextRenderer.DrawText(g, what, font, new Rectangle(box.Left - tag.Width - Theme.S(8), line.Top, tag.Width + Theme.S(2), line.Height), HfMark, T);
            }
        }

        // ================================================================ dialog header & footer
        internal void HeaderFooterDialog(bool footerFirst = false)
        {
            var hf = _doc.Hf;
            using var d = new Dlg("Header & footer", "Teks di bagian atas dan bawah setiap halaman. Tampil di pratinjau, hasil cetak, dan PDF.", 660, 760);
            TextBox? last = null;
            var parts = new (TextBox L, TextBox C, TextBox R, CheckBox? Replace, Control Grid)[2];
            for (int k = 0; k < 2; k++)
            {
                bool header = k == 0;
                string what = header ? "Header" : "Footer";
                bool complex = header ? _doc.HeaderComplex : _doc.FooterComplex;
                bool keep = header ? hf.KeepHeader : hf.KeepFooter;
                string preview = header ? _doc.HeaderPreview : _doc.FooterPreview;
                bool picture = header ? _doc.HeaderPicture : _doc.FooterPicture;
                d.Label(what, bold: true, top: header ? 0 : 10);
                CheckBox? replace = null;
                if (complex)
                {
                    string desc = what + " berkas ini " + (picture ? "berisi gambar atau tata letak khusus (mis. kop surat)" : "memakai tata letak khusus (beberapa baris, tabel, atau isian lain)");
                    if (preview.Length > 0) desc += ": “" + preview + "”";
                    d.Label(desc + ". Selama tidak diganti, isinya tetap dipakai apa adanya.", top: 0);
                    replace = d.Check("Ganti dengan teks di bawah (kosongkan untuk menghapus " + what.ToLowerInvariant() + " ini)", !keep);
                }
                var grid = ZoneGrid(d, what, header ? hf.Header : hf.Footer, tb => last = tb, out var l, out var c, out var r);
                if (replace != null)
                {
                    grid.Visible = replace.Checked;
                    replace.CheckedChanged += (s, e) => { grid.Visible = replace.Checked; d.Refit(); if (replace.Checked) c.Focus(); };
                }
                parts[k] = (l, c, r, replace, grid);
            }

            TextBox? Target()
            {
                if (last is { Visible: true }) return last;
                foreach (var k in footerFirst ? new[] { 1, 0 } : new[] { 0, 1 })
                    if (parts[k].Grid.Visible) return parts[k].C;
                return null;
            }
            void Insert(string token)
            {
                if (Target() is not { } tb) return;
                int ss = tb.SelectionStart, sl = tb.SelectionLength;
                if (!ReferenceEquals(tb, last)) { ss = tb.TextLength; sl = 0; }   // isian belum disentuh: di akhir teksnya
                tb.Focus();
                tb.Select(ss, sl);
                bool space = ss > 0 && sl == 0 && !char.IsWhiteSpace(tb.Text[ss - 1]);
                tb.SelectedText = (space ? " " : "") + token;
            }
            d.Row(d.SmallButton("Sisipkan nomor halaman", () => Insert(HeaderFooter.PAGE)), d.SmallButton("Sisipkan jumlah halaman", () => Insert(HeaderFooter.PAGES)));
            var skip = d.Check("Jangan tampilkan di halaman pertama (mis. halaman sampul)", hf.SkipFirst);
            d.Label("[halaman] dan [jumlah halaman] diganti angka saat dicetak atau diekspor ke PDF. Di editor, header tampil di atas lembar dan footer di akhir dokumen.", top: 2);
            bool ok = false;
            d.Action("Terapkan", true, () => { ok = true; d.Close(); });
            d.Action("Batal", false, d.Close, Theme.TEXT);
            d.Shown += (s, e) => { var p = parts[footerFirst ? 1 : 0]; if (p.Grid.Visible) p.C.Focus(); };
            d.ShowDialog(this);
            if (!ok || IsDisposed) return;

            static string Clean(string s) => s.Replace('\t', ' ').Replace('\r', ' ').Replace('\n', ' ').Trim();
            HfText Read(int k) => new(Clean(parts[k].L.Text), Clean(parts[k].C.Text), Clean(parts[k].R.Text));
            bool keepH = parts[0].Replace is { Checked: false }, keepF = parts[1].Replace is { Checked: false };
            // bagian yang dipertahankan memakai teks lamanya: Terapkan tanpa perubahan tidak menandai dokumen berubah
            SetHf(new HeaderFooter(keepH ? hf.Header : Read(0), keepF ? hf.Footer : Read(1), skip.Checked, keepH, keepF));
        }

        /// <summary>Tiga isian (kiri, tengah, kanan) sebaris, masing-masing dengan keterangan kecil di atasnya.</summary>
        private static TableLayoutPanel ZoneGrid(Dlg d, string what, HfText t, Action<TextBox> focused, out TextBox left, out TextBox center, out TextBox right)
        {
            int capH = Theme.S(20), boxH;
            using (var probe = new TextBox { Font = Theme.FontBody(10.5f), BorderStyle = BorderStyle.FixedSingle }) boxH = probe.PreferredHeight + Theme.S(2);
            var grid = new TableLayoutPanel { ColumnCount = 3, RowCount = 2, Height = capH + boxH, BackColor = Theme.SURFACE };
            for (int i = 0; i < 3; i++) grid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f / 3));
            grid.RowStyles.Add(new RowStyle(SizeType.Absolute, capH));
            grid.RowStyles.Add(new RowStyle(SizeType.Absolute, boxH));
            TextBox Box(int col, string caption, string value)
            {
                grid.Controls.Add(new Label { Text = caption, AutoSize = true, Font = Theme.FontBody(9f), ForeColor = Theme.MUTED, UseMnemonic = false, Margin = new Padding(0, 0, 0, Theme.S(2)) }, col, 0);
                var tb = new TextBox
                {
                    Text = value, Font = Theme.FontBody(10.5f), BackColor = Theme.FIELD, ForeColor = Theme.TEXT, BorderStyle = BorderStyle.FixedSingle,
                    Dock = DockStyle.Fill, Margin = new Padding(0, 0, col < 2 ? Theme.S(8) : 0, 0), AccessibleName = what + " " + caption.ToLowerInvariant()
                };
                tb.Enter += (s, e) => focused(tb);
                grid.Controls.Add(tb, col, 1);
                return tb;
            }
            left = Box(0, "Kiri", t.Left);
            center = Box(1, "Tengah", t.Center);
            right = Box(2, "Kanan", t.Right);
            d.Add(grid);
            return grid;
        }

        /// <summary>Header & footer tidak masuk riwayat urungkan (sama dengan pengaturan halaman).</summary>
        internal void SetHf(HeaderFooter hf)
        {
            if (hf == _doc.Hf) return;
            _doc.Hf = hf;
            MarkDirty();
            _vp.Invalidate();
        }

        // ================================================================ nomor halaman
        private void PageNumberMenu()
        {
            var hf = _doc.Hf;
            var m = new ContextMenuStrip();
            const string P = HeaderFooter.PAGE;
            void Item(string label, bool header, int zone, string text)
            {
                bool kept = header ? hf.KeepHeader : hf.KeepFooter;
                var part = header ? hf.Header : hf.Footer;
                var it = new ToolStripMenuItem(label) { Checked = !kept && string.Equals(part.Zone(zone), text, StringComparison.OrdinalIgnoreCase) };
                it.Click += (s, e) => PlacePageNumber(header, zone, text);
                m.Items.Add(it);
            }
            Item("Bawah tengah", false, 1, P);
            Item("Bawah kanan", false, 2, P);
            Item("Atas kanan", true, 2, P);
            Item("Halaman X dari Y, bawah tengah", false, 1, "Halaman " + P + " dari " + HeaderFooter.PAGES);
            m.Items.Add(new ToolStripSeparator());
            m.Items.Add("Header && footer…", null, (s, e) => BeginInvoke(new Action(() => HeaderFooterDialog(true))));
            var del = new ToolStripMenuItem("Hapus nomor halaman") { Enabled = (!hf.KeepHeader && hf.Header.HasPageNumber) || (!hf.KeepFooter && hf.Footer.HasPageNumber) };
            del.Click += (s, e) => RemovePageNumbers();
            m.Items.Add(del);
            m.Closed += (s, e) => BeginInvoke(new Action(m.Dispose));
            m.Show(Cursor.Position);
        }

        /// <summary>Nomor halaman di satu zona; nomor halaman lama (di header maupun footer) dipindah ke sana.</summary>
        internal void PlacePageNumber(bool header, int zone, string text, bool confirm = true)
        {
            var hf = _doc.Hf;
            bool kept = header ? hf.KeepHeader : hf.KeepFooter;
            if (kept && confirm && !ConfirmReplaceHf(header)) return;
            // bagian berkas yang diganti mulai kosong (teks hasil urai kop surat tidak ikut); bagian lain yang dipertahankan tidak disentuh
            HfText Start(bool isHeader, HfText t, bool keep) => keep ? (isHeader == header ? new HfText() : t) : NoPageNumber(t);
            var h = Start(true, hf.Header, hf.KeepHeader);
            var f = Start(false, hf.Footer, hf.KeepFooter);
            if (header) h = h.WithZone(zone, text); else f = f.WithZone(zone, text);
            SetHf(new HeaderFooter(h, f, hf.SkipFirst, hf.KeepHeader && !header, hf.KeepFooter && header));
            if (confirm) Theme.Toast(this, "Nomor halaman ditambahkan. Angkanya tampil di pratinjau, hasil cetak, dan PDF.");
        }

        /// <summary>Hapus nomor halaman dari header dan footer; bagian berkas yang dipertahankan (mis. kop surat) tidak disentuh.</summary>
        internal void RemovePageNumbers()
        {
            var hf = _doc.Hf;
            SetHf(hf with { Header = hf.KeepHeader ? hf.Header : NoPageNumber(hf.Header), Footer = hf.KeepFooter ? hf.Footer : NoPageNumber(hf.Footer) });
        }

        /// <summary>Zona berisi nomor/jumlah halaman dikosongkan seluruhnya (mis. "Halaman 1 dari 3").</summary>
        private static HfText NoPageNumber(HfText t)
        {
            static string Z(string z) => z.Contains(HeaderFooter.PAGE, StringComparison.OrdinalIgnoreCase) || z.Contains(HeaderFooter.PAGES, StringComparison.OrdinalIgnoreCase) ? "" : z;
            return new HfText(Z(t.Left), Z(t.Center), Z(t.Right));
        }

        private bool ConfirmReplaceHf(bool header)
        {
            string what = header ? "header" : "footer";
            bool picture = header ? _doc.HeaderPicture : _doc.FooterPicture;
            using var d = new Dlg("Ganti " + what + " berkas?", "", 470);
            d.Label((header ? "Header" : "Footer") + " berkas ini " + (picture ? "berisi gambar atau tata letak khusus (mis. kop surat)" : "memakai tata letak khusus")
                + ". Nomor halaman akan menggantikan seluruh isinya.", false, Theme.TEXT, 0);
            bool yes = false;
            d.Action("Ganti " + what, true, () => { yes = true; d.Close(); });
            d.Action("Batal", false, d.Close, Theme.TEXT);
            d.ShowDialog(this);
            return yes;
        }

        // ================================================================ keterangan bilah status
        /// <summary>Keterangan kanan bilah status: margin header/footer di bawah mouse, tautan di kursor, atau pintasan zoom.</summary>
        private string RightHint()
        {
            if (_hfHover > 0)
            {
                bool header = _hfHover == 1;
                var hf = _doc.Hf;
                bool empty = !(header ? hf.KeepHeader : hf.KeepFooter) && (header ? hf.Header : hf.Footer).IsEmpty;
                string act = "Klik dua kali untuk " + (empty ? "menambah " : "mengubah ") + (header ? "header" : "footer");
                return hf.SkipFirst && !empty ? act + " · tidak tampil di halaman pertama" : act;
            }
            if (_current is { IsDisposed: false } b && b.LinkAtCaret() is { } link) return ShortLink(link) + " · Ctrl+klik untuk membuka";
            return "Ctrl + roda mouse untuk zoom";
        }

        private void UpdateHint()
        {
            if (_statusBar == null) return;
            var h = RightHint();
            if (_statusBar.RightText != h) _statusBar.RightText = h;
        }

        private static string ShortLink(string link)
        {
            var s = link.StartsWith("mailto:", StringComparison.OrdinalIgnoreCase) ? link[7..] : link;
            return s.Length > 64 ? s[..63] + "…" : s;
        }

        // ================================================================ tautan
        /// <summary>Alamat dari isian pengguna: domain/www → https://, email → mailto:. null bila tidak valid.</summary>
        internal static string? NormalizeLink(string input)
        {
            var s = input.Trim();
            if (s.Length == 0 || s.Any(char.IsWhiteSpace)) return null;
            if (s[0] == '#') return s.Length > 1 ? s : null;   // ke bagian lain dokumen (penanda), mis. daftar isi
            if (s.Contains("://", StringComparison.Ordinal))
                return Uri.TryCreate(s, UriKind.Absolute, out var u) && (u.Scheme is not ("http" or "https") || u.Host.Length > 0) ? s : null;
            if (Regex.IsMatch(s, "^(mailto|tel):.+", RegexOptions.IgnoreCase)) return s;
            if (Regex.IsMatch(s, @"^[^@/:]+@[^@/:]+\.[^@/:.]+$")) return "mailto:" + s;
            if (Regex.IsMatch(s, @"^[\p{L}\p{N}-]+(\.[\p{L}\p{N}-]+)+(:\d+)?([/?#].*)?$") && Uri.TryCreate("https://" + s, UriKind.Absolute, out _)) return "https://" + s;
            return null;
        }

        /// <summary>Sisipkan tautan di kursor, jadikan teks pilihan tautan, atau ubah/hapus tautan di kursor (Ctrl+K).</summary>
        internal void LinkDialog(ParaBox? box = null)
        {
            var b = box ?? _current;
            if (b == null || b.IsDisposed) { Theme.Toast(this, "Klik di dalam dokumen dulu, lalu sisipkan tautan"); return; }
            int len = b.Para.Text.Length;
            int s = Math.Clamp(b.SelectionStart, 0, len), l = Math.Clamp(b.SelectionLength, 0, len - s);
            string? url = null;
            if (b.LinkRangeAt(s, l) is { } range) { s = range.Start; l = range.Length; url = range.Url; }
            var text = b.Para.Text.Substring(s, l);
            bool fixedText = text.IndexOfAny(new[] { '\n', '\t' }) >= 0;   // pilihan beberapa baris: teksnya dibiarkan

            using var d = new Dlg(url != null ? "Ubah tautan" : "Sisipkan tautan", "Ctrl+klik tautan di dokumen untuk membukanya.", 480);
            var shown = d.Field("Teks yang ditampilkan", fixedText ? "(teks pilihan)" : text);
            if (fixedText) { shown.ReadOnly = true; shown.ForeColor = Theme.MUTED; }
            // tautan yang ada: alamat email tanpa "mailto:"; teks pilihan yang berupa alamat langsung jadi alamatnya
            string start = url != null ? (url.StartsWith("mailto:", StringComparison.OrdinalIgnoreCase) ? url[7..] : url)
                : !fixedText && NormalizeLink(text) != null ? text.Trim() : "";
            var addr = d.Field("Alamat web atau email", start);
            addr.PlaceholderText = "contoh.id, https://contoh.id/halaman, atau nama@contoh.id";
            var err = d.Label("", false, Theme.ERROR, 0);
            err.Visible = false;
            string? result = null, typed = null;
            bool remove = false;
            d.Action(url != null ? "Simpan" : "Sisipkan", true, () =>
            {
                var u = NormalizeLink(addr.Text);
                if (u == null)
                {
                    err.Text = addr.Text.Trim().Length == 0 ? "Isi alamat tautan." : "Alamat belum benar. Contoh: contoh.id, https://contoh.id/halaman, atau nama@contoh.id";
                    err.Visible = true;
                    d.Refit();
                    addr.Focus(); addr.SelectAll();
                    return;
                }
                result = u;
                typed = addr.Text.Trim();
                d.Close();
            });
            if (url != null) d.Action("Hapus tautan", false, () => { remove = true; d.Close(); }, Theme.TEXT);
            d.Action("Batal", false, d.Close, Theme.TEXT);
            d.Shown += (_, _) =>
            {
                var f = shown.ReadOnly || shown.Text.Length > 0 || addr.Text.Length > 0 ? addr : shown;
                f.Focus(); f.SelectAll();
            };
            d.ShowDialog(this);
            if (b.IsDisposed || IsDisposed) return;
            if (remove) { RemoveLink(b, s, l); return; }
            if (result == null) return;
            var display = fixedText ? text : shown.Text.Replace('\r', ' ').Replace('\n', ' ').Replace('\t', ' ');
            if (display.Trim().Length == 0) display = ShortLink(typed ?? result);   // tanpa teks: alamat seperti yang diketik yang tampil
            ApplyLink(b, s, l, display, result, url != null);
        }

        /// <summary>Jadikan rentang teks tautan (teksnya diganti bila teks tampilan lain).</summary>
        internal void ApplyLink(ParaBox b, int s, int l, string display, string url, bool wasLink)
        {
            Snapshot();
            var fm = b.Para.Fmts;
            var text = b.Para.Text;
            CharFmt At(int i) => i >= 0 && i < fm.Length ? fm[i] : CharFmt.EMPTY;
            // tautan baru tampil biru bergaris bawah (gaya Hyperlink Word); tautan yang diubah tetap berupa seperti sebelumnya
            CharFmt Look(CharFmt f) => wasLink || f.Link != null ? f with { Link = url } : f with { Link = url, Color = CharFmt.LINK_COLOR, U = true };
            CharFmt[] nf;
            if (l > 0 && display == text.Substring(s, l)) nf = Enumerable.Range(s, l).Select(i => Look(At(i))).ToArray();   // teks tetap: format tiap huruf dipertahankan
            else
            {
                var basis = l > 0 ? At(s) : b.TypingFormat ?? (s > 0 ? At(s - 1) : At(0));
                if (!wasLink && basis.Link != null) basis = PlainLook(basis, b.Para.Pf);   // tepat di sebelah tautan lain: bukan bagian tautan itu
                nf = Enumerable.Repeat(Look(basis), display.Length).ToArray();
            }
            b.ReplaceRange(s, l, display, nf);
            b.Focus();
            MarkDirty();
            SyncToolbar();
        }

        private void RemoveLink(ParaBox b, int s, int l)
        {
            Snapshot();
            var fm = b.Para.Fmts;
            var nf = Enumerable.Range(s, l).Select(i => PlainLook(i < fm.Length ? fm[i] : CharFmt.EMPTY, b.Para.Pf)).ToArray();
            b.ReplaceRange(s, l, b.Para.Text.Substring(s, l), nf);
            b.Select(s, l);
            b.Focus();
            MarkDirty();
            SyncToolbar();
            Theme.Toast(this, "Tautan dihapus");
        }

        /// <summary>Hapus tautan di kursor (menu klik kanan).</summary>
        internal void RemoveLinkAt(ParaBox b)
        {
            if (b.LinkRangeAt(b.SelectionStart, b.SelectionLength) is { } r) RemoveLink(b, r.Start, r.Length);
        }

        /// <summary>Rupa teks biasa untuk huruf yang dilepas dari tautan: warna &amp; garis bawah tautan diganti milik paragrafnya.</summary>
        internal CharFmt PlainLook(CharFmt f, ParaFmt pf)
        {
            var hl = _doc.Styles.CharStyle("Hyperlink");
            var bas = _doc.RunBase(pf);
            bool linkColor = f.Color == CharFmt.LINK_COLOR || (hl.Color != null && f.Color == hl.Color);
            bool linkLine = f.U == true && (linkColor || hl.U == true);
            return f with { Link = null, Color = linkColor ? bas.Color ?? CharFmt.AUTO : f.Color, U = linkLine ? bas.U ?? false : f.U };
        }

        /// <summary>Buka tautan di peramban / aplikasi email. Hanya alamat web dan email: tautan lain (berkas, program) tidak dijalankan.</summary>
        internal void OpenLink(string url)
        {
            if (!Uri.TryCreate(url, UriKind.Absolute, out var u) || u.Scheme is not ("http" or "https" or "mailto"))
            {
                Theme.Toast(this, url.StartsWith('#') ? "Tautan ke bagian lain dokumen ini belum bisa dibuka dari editor" : "Hanya tautan web dan email yang bisa dibuka dari editor");
                return;
            }
            try { Process.Start(new ProcessStartInfo(u.AbsoluteUri) { UseShellExecute = true }); }
            catch (Exception ex) { Theme.Toast(this, "Tautan tidak bisa dibuka: " + ex.Message); }
        }
    }
}
