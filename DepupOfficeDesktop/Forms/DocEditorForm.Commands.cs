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
    // Editor Word: perintah format, cari dan ganti, serta sisip blok. Bagian lain kelas ini ada di DocEditorForm*.cs.
    public partial class DocEditorForm
    {
        // ================================================================ perintah format
        private void ApplyChar(Func<CharFmt, CharFmt> change)
        {
            var b = _current; if (b == null) return;
            Snapshot();
            b.ApplyCharFormat(change);
            MarkDirty();
            SyncToolbar();
        }

        private void ToggleChar(Func<CharFmt, bool> isOn, Func<CharFmt, bool, CharFmt> set)
        {
            var b = _current; if (b == null) return;
            bool on = isOn(b.EffectiveAtSelection());
            ApplyChar(c => set(c, !on));
        }

        private void ApplyPara(Func<ParaFmt, ParaFmt> change)
        {
            var b = _current; if (b == null) return;
            Snapshot();
            b.Para.Pf = change(b.Para.Pf);
            b.RenderAll();
            RefreshLabels();
            MarkDirty();
            SyncToolbar();
        }

        private void ApplyStyle(StdStyle s)
        {
            var id = _doc.StyleId(s);
            ApplyPara(p => p with { Style = id });
            SyncToolbar();
        }

        private void ToggleList(bool bullet)
        {
            var b = _current; if (b == null) return;
            var eff = _doc.EffPara(b.Para.Pf);
            bool isThis = eff.NumId is > 0 && _doc.IsBulletList(eff.NumId) == bullet;
            if (isThis) ApplyPara(p => p with { NumId = _doc.Styles.ParaBase(p.Style).NumId is > 0 ? 0 : null, Ilvl = null, Left = null, FirstLine = null });
            else { int id = _doc.NumIdFor(bullet); ApplyPara(p => p with { NumId = id, Ilvl = 0, Left = null, FirstLine = null }); }
        }

        private void Indent(int dir)
        {
            var b = _current; if (b == null) return;
            var eff = _doc.EffPara(b.Para.Pf);
            if (eff.NumId is > 0) ApplyPara(p => p with { Ilvl = Math.Clamp((eff.Ilvl ?? 0) + dir, 0, 8), Left = null, FirstLine = null });
            else ApplyPara(p => p with { Left = Math.Max(0, (eff.Left ?? 0) + dir * 720) });
        }

        private void LineSpacingMenu()
        {
            var m = new ContextMenuStrip();
            foreach (var (label, v) in new[] { ("1,0", 240), ("1,15", 276), ("1,5", 360), ("2,0", 480), ("2,5", 600), ("3,0", 720) })
                m.Items.Add(label, null, (s, e) => ApplyPara(p => p with { Line = v, LineRule = "auto" }));
            m.Items.Add(new ToolStripSeparator());
            m.Items.Add("Tambah spasi sesudah paragraf", null, (s, e) => ApplyPara(p => p with { After = 200 }));
            m.Items.Add("Hapus spasi sesudah paragraf", null, (s, e) => ApplyPara(p => p with { After = 0 }));
            m.Show(Cursor.Position);
        }

        private void PickColor()
        {
            if (_current == null) return;
            var m = new ContextMenuStrip();
            m.Items.Add("Otomatis (hitam)", null, (s, e) => ApplyChar(c => c with { Color = CharFmt.AUTO }));
            foreach (var (n, hex) in new[] { ("Merah", 0xC00000), ("Biru", 0x1F4E79), ("Biru terang", 0x2F5496), ("Hijau", 0x38761D), ("Oranye", 0xC55A11), ("Ungu", 0x7030A0), ("Abu-abu", 0x595959) })
            {
                var item = new ToolStripMenuItem(n) { Image = Swatch(Color.FromArgb(hex | unchecked((int)0xFF000000))) };
                int v = hex;
                item.Click += (s, e) => ApplyChar(c => c with { Color = unchecked((int)0xFF000000) | v });
                m.Items.Add(item);
            }
            m.Items.Add("Warna lain…", null, (s, e) =>
            {
                using var cd = new ColorDialog { FullOpen = true };
                if (cd.ShowDialog(this) == DialogResult.OK) ApplyChar(c => c with { Color = cd.Color.ToArgb() | unchecked((int)0xFF000000) });
            });
            m.Show(Cursor.Position);
        }

        private void PickHighlight()
        {
            if (_current == null) return;
            var m = new ContextMenuStrip();
            m.Items.Add("Tanpa stabilo", null, (s, e) => ApplyChar(c => c with { Bg = CharFmt.NONE }));
            foreach (var (n, key) in new[] { ("Kuning", "yellow"), ("Hijau", "green"), ("Biru muda", "cyan"), ("Merah muda", "magenta"), ("Abu-abu", "lightGray") })
            {
                int v = Fmt.HIGHLIGHT.First(h => h.Key == key).Value;
                var item = new ToolStripMenuItem(n) { Image = Swatch(Color.FromArgb(v)) };
                item.Click += (s, e) => ApplyChar(c => c with { Bg = v });
                m.Items.Add(item);
            }
            m.Show(Cursor.Position);
        }

        private void ChangeCase(bool upper)
        {
            var b = _current; if (b == null || b.SelectionLength == 0) { Theme.Toast(this, "Pilih teks terlebih dahulu"); return; }
            Snapshot();
            int s = b.SelectionStart, l = b.SelectionLength;
            var t = b.Para.Text;
            var seg = upper ? t.Substring(s, l).ToUpper(new System.Globalization.CultureInfo("id-ID")) : t.Substring(s, l).ToLower(new System.Globalization.CultureInfo("id-ID"));
            if (seg.Length != l) return;
            b.Para.Text = t[..s] + seg + t[(s + l)..];
            b.RenderAll(); b.Select(s, l);
            MarkDirty();
        }

        private void LockDocument()
        {
            using var dlg = new Form { Text = "Kunci dokumen", ClientSize = new Size(Theme.S(380), Theme.S(210)), FormBorderStyle = FormBorderStyle.FixedDialog, StartPosition = FormStartPosition.CenterParent, MaximizeBox = false, MinimizeBox = false, BackColor = Theme.SURFACE };
            var info = new Label { Text = "Dokumen hanya bisa dibaca di Word / Depup Office. Untuk mengedit perlu password ini.", Location = new Point(Theme.S(16), Theme.S(12)), Size = new Size(Theme.S(350), Theme.S(40)), Font = Theme.FontBody(9.5f), ForeColor = Theme.MUTED };
            var p1 = new TextBox { UseSystemPasswordChar = true, PlaceholderText = "Password", Location = new Point(Theme.S(16), Theme.S(60)), Width = Theme.S(348) };
            var p2 = new TextBox { UseSystemPasswordChar = true, PlaceholderText = "Ulangi password", Location = new Point(Theme.S(16), Theme.S(98)), Width = Theme.S(348) };
            var ok = Theme.CreateButton("Kunci", true, Theme.ACCENT, Theme.S(36), Theme.S(120)); ok.Location = new Point(Theme.S(244), Theme.S(150));
            ok.Click += (s, e) =>
            {
                if (p1.Text.Length < 4) { Theme.Toast(dlg, "Password minimal 4 karakter"); return; }
                if (p1.Text != p2.Text) { Theme.Toast(dlg, "Password tidak sama"); return; }
                dlg.DialogResult = DialogResult.OK;
            };
            dlg.Controls.AddRange(new Control[] { info, p1, p2, ok }); dlg.AcceptButton = ok;
            if (dlg.ShowDialog(this) != DialogResult.OK) return;
            _protectPw = p1.Text; _removeProtection = false;
            MarkDirty();
            Theme.Toast(this, "Dokumen dikunci saat disimpan");
        }

        // ================================================================ Cari & Ganti
        private Form? _findForm;

        private void ShowFindReplace(bool replace)
        {
            if (_findForm is { IsDisposed: false }) { _findForm.Activate(); return; }
            var f = new Form { Text = "Cari & ganti", ClientSize = new Size(Theme.S(420), Theme.S(196)), FormBorderStyle = FormBorderStyle.FixedToolWindow, StartPosition = FormStartPosition.Manual, Owner = this, ShowInTaskbar = false, BackColor = Theme.SURFACE };
            f.Location = new Point(Right - f.Width - Theme.S(40), Top + Theme.S(140));
            var q = new TextBox { PlaceholderText = "Cari…", Location = new Point(Theme.S(14), Theme.S(14)), Width = Theme.S(392), Font = Theme.FontBody(10.5f) };
            var r = new TextBox { PlaceholderText = "Ganti dengan…", Location = new Point(Theme.S(14), Theme.S(52)), Width = Theme.S(392), Font = Theme.FontBody(10.5f) };
            var cs = new CheckBox { Text = "Huruf besar/kecil sama persis", Location = new Point(Theme.S(14), Theme.S(90)), AutoSize = true, Font = Theme.FontBody(9.5f) };
            var info = new Label { Location = new Point(Theme.S(240), Theme.S(92)), AutoSize = true, ForeColor = Theme.MUTED, Font = Theme.FontBody(9f) };
            Button B(string t, int x, bool primary) { var b = Theme.CreateButton(t, primary, Theme.ACCENT, Theme.S(34), Theme.S(124)); b.Location = new Point(Theme.S(x), Theme.S(138)); if (!primary) b.BackColor = Theme.SOFT; return b; }
            var next = B("Berikutnya", 14, true); var rep = B("Ganti", 148, false); var all = B("Ganti semua", 282, false);
            StringComparison Cmp() => cs.Checked ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase;
            next.Click += (s, e) => info.Text = FindNext(q.Text, Cmp()) ? "" : "Tidak ditemukan";
            rep.Click += (s, e) =>
            {
                var b = _current;
                if (b != null && q.Text.Length > 0 && b.SelectionLength == q.Text.Length && string.Equals(b.SelectedText, q.Text, Cmp())) { b.SelectedText = r.Text; }
                info.Text = FindNext(q.Text, Cmp()) ? "" : "Tidak ada lagi";
            };
            all.Click += (s, e) => info.Text = $"{ReplaceAll(q.Text, r.Text, Cmp())} diganti";
            q.KeyDown += (s, e) => { if (e.KeyCode == Keys.Enter) { e.SuppressKeyPress = true; next.PerformClick(); } };
            f.Controls.AddRange(new Control[] { q, r, cs, info, next, rep, all });
            f.AcceptButton = next;
            if (_current?.SelectionLength > 0 && _current.SelectedText.IndexOfAny(new[] { '\n', '\v', '\r' }) < 0) q.Text = _current.SelectedText;
            _findForm = f;
            f.Show(this);
            (replace ? r : q).Focus();
        }

        /// <summary>Cari di model (seluruh dokumen, termasuk paragraf yang belum dibuatkan kotak), mulai dari kursor.</summary>
        private bool FindNext(string q, StringComparison cmp)
        {
            if (q.Length == 0) return false;
            var paras = DocOrderParas();
            if (paras.Count == 0) return false;
            var cur = _current is { IsDisposed: false } c ? c : null;
            int start = cur != null ? Math.Max(0, paras.IndexOf(cur.Para)) : 0;
            int from = cur != null ? cur.SelectionStart + Math.Max(1, cur.SelectionLength) : 0;
            for (int k = 0; k <= paras.Count; k++)
            {
                var p = paras[(start + k) % paras.Count];
                int pos = k == 0 ? (from <= p.Text.Length ? p.Text.IndexOf(q, from, cmp) : -1) : p.Text.IndexOf(q, cmp);
                if (k == paras.Count && pos >= from) pos = -1;
                if (pos < 0) continue;
                return GoToParagraph(p, pos, q.Length) != null;
            }
            return false;
        }

        private int ReplaceAll(string q, string rep, StringComparison cmp)
        {
            if (q.Length == 0) return 0;
            int count = 0;
            var paras = _doc.AllParas().Where(p => p.Text.IndexOf(q, cmp) >= 0).ToList();
            if (paras.Count == 0) return 0;
            Snapshot();
            foreach (var p in paras)
            {
                var sb = new System.Text.StringBuilder(); var fm = new List<CharFmt>();
                int i = 0;
                while (i < p.Text.Length)
                {
                    int at = p.Text.IndexOf(q, i, cmp);
                    if (at < 0) { sb.Append(p.Text, i, p.Text.Length - i); fm.AddRange(p.Fmts.Skip(i).Take(p.Text.Length - i)); break; }
                    sb.Append(p.Text, i, at - i); fm.AddRange(p.Fmts.Skip(i).Take(at - i));
                    var f = at < p.Fmts.Length ? p.Fmts[at] : CharFmt.EMPTY;
                    sb.Append(rep); fm.AddRange(Enumerable.Repeat(f, rep.Length));
                    i = at + q.Length; count++;
                }
                p.Text = sb.ToString(); p.Fmts = fm.ToArray();
            }
            MarkDirty();
            RebuildDocument(_current?.Para, _current?.SelectionStart ?? 0);
            return count;
        }

        private static Bitmap Swatch(Color c)
        {
            var b = new Bitmap(16, 16);
            using var g = Graphics.FromImage(b);
            g.Clear(c); g.DrawRectangle(Pens.Gray, 0, 0, 15, 15);
            return b;
        }

        // ================================================================ sisip blok
        /// <summary>Indeks blok tingkat-body tempat kursor berada (paragraf, atau tabel yang memuat sel aktif).</summary>
        private int CurrentBodyIndex()
        {
            var b = _current; if (b == null) return _doc.Body.Count - 1;
            if (b.Table != null) return _doc.Body.IndexOf(b.Table);
            return _doc.Body.IndexOf(b.Para);
        }

        private EPara NewNormalPara()
        {
            int tpl = _current?.Para.Origin >= 0 ? _current.Para.Origin : _current?.Para.Tpl ?? -1;
            return EPara.Blank(tpl, new ParaFmt());
        }

        private void InsertTable()
        {
            using var dlg = new Form { Text = "Sisipkan tabel", ClientSize = new Size(Theme.S(300), Theme.S(150)), FormBorderStyle = FormBorderStyle.FixedDialog, StartPosition = FormStartPosition.CenterParent, MaximizeBox = false, MinimizeBox = false, BackColor = Theme.SURFACE };
            var lr = new Label { Text = "Baris", Location = new Point(Theme.S(20), Theme.S(22)), AutoSize = true, Font = Theme.FontBody(10f) };
            var nr = new NumericUpDown { Minimum = 1, Maximum = 200, Value = 3, Location = new Point(Theme.S(110), Theme.S(18)), Width = Theme.S(80) };
            Theme.StyleUpDown(nr);
            var lc = new Label { Text = "Kolom", Location = new Point(Theme.S(20), Theme.S(58)), AutoSize = true, Font = Theme.FontBody(10f) };
            var nc = new NumericUpDown { Minimum = 1, Maximum = 20, Value = 3, Location = new Point(Theme.S(110), Theme.S(54)), Width = Theme.S(80) };
            Theme.StyleUpDown(nc);
            var ok = Theme.CreateButton("Sisipkan", true, Theme.ACCENT, Theme.S(36), Theme.S(120)); ok.Location = new Point(Theme.S(160), Theme.S(100)); ok.DialogResult = DialogResult.OK;
            dlg.Controls.AddRange(new Control[] { lr, nr, lc, nc, ok }); dlg.AcceptButton = ok;
            if (dlg.ShowDialog(this) != DialogResult.OK) return;
            int rows = (int)nr.Value, cols = (int)nc.Value;
            int tpl = _current?.Para.Origin >= 0 ? _current.Para.Origin : -1;
            int colW = Math.Max(400, Page.TextWidth / cols);
            var t = new ETable(-1, Enumerable.Range(0, rows).Select(_ => new ERow(-1, Enumerable.Range(0, cols).Select(_ => new ECell(-1, new List<EPara> { EPara.Blank(tpl, new ParaFmt(After: 0)) })).ToList())).ToList(),
                Enumerable.Repeat(colW, cols).ToList(), true);
            Snapshot();
            int at = CurrentBodyIndex() + 1;
            _doc.Body.Insert(at, t);
            if (at + 1 >= _doc.Body.Count || _doc.Body[at + 1] is not EPara) _doc.Body.Insert(at + 1, NewNormalPara());
            MarkDirty();
            _vp.Sync();
            RefreshLabels();
            GoToParagraph(t.Rows[0].Cells[0].Paras[0]);
        }

        private void InsertImage()
        {
            using var ofd = new OpenFileDialog { Title = "Pilih gambar", Filter = "Gambar (*.jpg;*.jpeg;*.png)|*.jpg;*.jpeg;*.png" };
            if (ofd.ShowDialog(this) != DialogResult.OK) return;
            try
            {
                var bytes = File.ReadAllBytes(ofd.FileName);
                using var ms = new MemoryStream(bytes);
                using var img = Image.FromStream(ms);
                var ext = Path.GetExtension(ofd.FileName).TrimStart('.').ToLowerInvariant() == "png" ? "png" : "jpeg";
                Snapshot();
                int at = CurrentBodyIndex() + 1;
                var block = new EImage(bytes, ext, img.Width, img.Height, FitImageFrac(0.6f, img.Width, img.Height));
                _doc.Body.Insert(at, block);
                MarkDirty();
                ShowInserted(block);
            }
            catch (Exception ex) { Msg.Show(this, "Gambar tidak dapat dibaca: " + ex.Message, "Editor Word", MessageBoxButtons.OK, MessageBoxIcon.Warning); }
        }

        private void InsertSignature()
        {
            using var sig = Ui.PickStamp(this, "Sisipkan tanda tangan / stempel");
            if (sig == null) return;
            using var ms = new MemoryStream();
            sig.Save(ms, System.Drawing.Imaging.ImageFormat.Png);
            Snapshot();
            int at = CurrentBodyIndex() + 1;
            // TTD kira-kira 4,5 cm lebarnya: pecahan dari lebar teks halaman
            float frac = Math.Clamp(2551f / Math.Max(1, Page.TextWidth), 0.12f, 0.5f);
            var block = new EImage(ms.ToArray(), "png", sig.Width, sig.Height, FitImageFrac(frac, sig.Width, sig.Height));
            _doc.Body.Insert(at, block);
            MarkDirty();
            ShowInserted(block);
        }

        /// <summary>Blok baru di bawah kursor: tampilkan, kursor tetap di paragrafnya.</summary>
        private void ShowInserted(EBlock block)
        {
            var keep = _current;
            _vp.Sync();
            RefreshLabels();
            _vp.RevealUnit(block);
            if (keep is { IsDisposed: false }) keep.Focus();
        }

        private void InsertPageBreak()
        {
            Snapshot();
            int at = CurrentBodyIndex() + 1;
            _doc.Body.Insert(at, new EBreak());
            var np = NewNormalPara();
            _doc.Body.Insert(at + 1, np);
            MarkDirty();
            _vp.Sync();
            RefreshLabels();
            GoToParagraph(np);
        }

        private void PageSetupDialog()
        {
            var pg = Page;
            using var dlg = new Form { Text = "Pengaturan halaman", ClientSize = new Size(Theme.S(380), Theme.S(250)), FormBorderStyle = FormBorderStyle.FixedDialog, StartPosition = FormStartPosition.CenterParent, MaximizeBox = false, MinimizeBox = false, BackColor = Theme.SURFACE };
            Label L(string t, int y) => new() { Text = t, Location = new Point(Theme.S(20), Theme.S(y + 4)), AutoSize = true, Font = Theme.FontBody(10f) };
            var size = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Location = new Point(Theme.S(150), Theme.S(20)), Width = Theme.S(200) };
            size.Items.AddRange(new object[] { "A4 (21 × 29,7 cm)", "Letter (21,6 × 27,9 cm)", "F4 / Folio (21,5 × 33 cm)", "Legal (21,6 × 35,6 cm)" });
            int sw = Math.Min(pg.W, pg.H), sh = Math.Max(pg.W, pg.H);
            size.SelectedIndex = (sw, sh) switch { (12240, 15840) => 1, (11907, 18720) => 2, (12240, 20160) => 3, _ => 0 };
            var orient = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Location = new Point(Theme.S(150), Theme.S(60)), Width = Theme.S(200) };
            orient.Items.AddRange(new object[] { "Potret", "Lanskap" }); orient.SelectedIndex = pg.W > pg.H ? 1 : 0;
            var margin = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Location = new Point(Theme.S(150), Theme.S(100)), Width = Theme.S(200) };
            margin.Items.AddRange(new object[] { "Biarkan seperti sekarang", "Normal (2,54 cm)", "Sempit (1,27 cm)", "Sedang (1,9 cm)", "Lebar (3,8 cm)" }); margin.SelectedIndex = 0;
            var ok = Theme.CreateButton("Terapkan", true, Theme.ACCENT, Theme.S(36), Theme.S(120)); ok.Location = new Point(Theme.S(230), Theme.S(190)); ok.DialogResult = DialogResult.OK;
            dlg.Controls.AddRange(new Control[] { L("Ukuran kertas", 20), size, L("Orientasi", 60), orient, L("Margin", 100), margin, ok });
            dlg.AcceptButton = ok;
            if (dlg.ShowDialog(this) != DialogResult.OK) return;
            (int w, int h) = size.SelectedIndex switch { 1 => (12240, 15840), 2 => (11907, 18720), 3 => (12240, 20160), _ => (11906, 16838) };
            bool land = orient.SelectedIndex == 1;
            if (land) (w, h) = (h, w);
            int? m = margin.SelectedIndex switch { 1 => 1440, 2 => 720, 3 => 1080, 4 => 2160, _ => null };
            Snapshot();
            _doc.Page = new PageSetup(w, h, land, m ?? pg.Top, m ?? pg.Right, m ?? pg.Bottom, m ?? pg.Left);
            MarkDirty();
            RebuildDocument(_current?.Para, _current?.SelectionStart ?? 0, keepHeights: 0);
        }
    }
}
