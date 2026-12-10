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
    // Editor Word: struktur paragraf dan tabel (dipanggil ParaBox dan TableHost). Bagian lain kelas ini ada di DocEditorForm*.cs.
    public partial class DocEditorForm
    {
        // ================================================================ struktur paragraf (dipanggil ParaBox)
        internal void SplitParagraph(ParaBox box)
        {
            var p = box.Para;
            var list = box.OwnerList;
            int pos = box.SelectionStart;
            if (box.SelectionLength > 0) { box.SelectedText = ""; pos = box.SelectionStart; }
            Snapshot();
            var eff = _doc.EffPara(p.Pf);
            // Enter pada butir daftar kosong = keluar dari daftar (seperti Word)
            if (p.Text.Length == 0 && eff.NumId is > 0)
            {
                p.Pf = p.Pf with { NumId = _doc.Styles.ParaBase(p.Pf.Style).NumId is > 0 ? 0 : null, Ilvl = null, Left = null, FirstLine = null };
                box.RenderAll(); RefreshLabels(); MarkDirty();
                return;
            }
            var right = p.Text[pos..];
            var rightF = p.Fmts.Skip(pos).ToArray();
            var carry = pos > 0 && p.Fmts.Length >= pos ? p.Fmts[pos - 1] : p.Fmts.FirstOrDefault() ?? CharFmt.EMPTY;
            p.Text = p.Text[..pos];
            p.Fmts = p.Fmts.Take(pos).ToArray();
            // judul → paragraf berikutnya kembali Normal (bila Enter di akhir judul)
            var pf = p.Pf;
            if (right.Length == 0 && _doc.Styles.HeadingLevel(pf.Style) > 0) pf = pf with { Style = null };
            var np = new EPara(-1, right, rightF, pf with { }, p.Origin >= 0 ? p.Origin : p.Tpl);
            if (right.Length == 0) np.Fmts = Array.Empty<CharFmt>();
            int idx = list.IndexOf(p);
            list.Insert(idx + 1, np);
            box.RenderAll();
            ParaBox? nb;
            if (box.Table == null) nb = BoxIn(_vp.Ensure(np), np);   // paragraf body: kotaknya dibuat area kertas
            else
            {
                var host = (ParaHost)box.Parent!;
                var newHost = host.CloneFor(np);
                ((CellPanel)host.Parent!).InsertAfter(newHost, host);
                nb = newHost.Box;
            }
            RefreshLabels();
            MarkDirty();
            if (nb == null) { RebuildDocument(np); return; }
            nb.TypingFormat = right.Length == 0 && carry != CharFmt.EMPTY ? carry : null;
            if (nb.TypingFormat != null) nb.RenderAll();   // paragraf kosong memakai huruf yang dibawa dari Enter
            nb.Focus(); nb.Select(0, 0);
            RevealCaret(nb);
        }

        internal void MergeWithPrevious(ParaBox box)
        {
            var list = box.OwnerList;
            int idx = list.IndexOf(box.Para);
            if (idx <= 0) { if (box.Para.Pf.NumId is > 0) ToggleListOff(box); return; }
            if (list[idx - 1] is not EPara prev) return;   // di atasnya tabel/gambar: tidak digabung
            if (box.Para.Locked) return;
            // Backspace di awal butir daftar: lepas daftar dulu
            if (_doc.EffPara(box.Para.Pf).NumId is > 0 && box.Para.Pf.NumId != 0) { ToggleListOff(box); return; }
            Snapshot();
            int caret = prev.Text.Length;
            prev.Text += box.Para.Text;
            prev.Fmts = prev.Fmts.Concat(box.Para.Fmts).ToArray();
            prev.Images.AddRange(box.Para.Images);
            list.RemoveAt(idx);
            ParaBox? pb;
            if (box.Table == null)
            {
                // paragraf body: kotak paragraf sebelumnya bisa saja belum dibuat (jauh dari layar)
                pb = BoxIn(_vp.ControlOf(prev), prev) ?? BoxIn(_vp.Ensure(prev), prev);
                if (pb == null) { RefreshLabels(); MarkDirty(); RebuildDocument(prev, caret); return; }
                ((ParaHost)pb.Parent!).Rebuild();
                pb.Focus(); pb.Select(caret, 0);
                _vp.Sync();   // kotak paragraf yang digabung dibuang
            }
            else
            {
                var host = (ParaHost)box.Parent!;
                var flow = (CellPanel)host.Parent!;
                var prevHost = flow.Controls.OfType<ParaHost>().FirstOrDefault(h => ReferenceEquals(h.Para, prev));
                if (prevHost == null)
                {
                    // paragraf sebelumnya ada di potongan lain dari baris tabel yang sama: potongannya disusun ulang
                    // setelah tombol ini selesai diproses (kotak ini ikut dibuang)
                    var table = box.Table;
                    RefreshLabels(); MarkDirty();
                    BeginInvoke(new Action(() => { RebuildTable(table); RefreshLabels(); GoToParagraph(prev, caret); }));
                    return;
                }
                flow.Controls.Remove(host); host.Dispose();
                if (prevHost.Box != null) prevHost.Rebuild();
                pb = prevHost.Realize();   // paragraf sebelumnya masih digambar tanpa kotak: kotaknya dibuat dengan isi gabungan
                pb.Focus(); pb.Select(caret, 0);
            }
            RefreshLabels();
            MarkDirty();
            RevealCaret(pb);
        }

        private void ToggleListOff(ParaBox box)
        {
            Snapshot();
            box.Para.Pf = box.Para.Pf with { NumId = _doc.Styles.ParaBase(box.Para.Pf.Style).NumId is > 0 ? 0 : null, Ilvl = null, Left = null, FirstLine = null };
            box.RenderAll(); RefreshLabels(); MarkDirty();
        }

        internal void MergeNext(ParaBox box)
        {
            var list = box.OwnerList;
            int idx = list.IndexOf(box.Para);
            if (idx < 0 || idx + 1 >= list.Count) return;
            if (list[idx + 1] is not EPara next || next.Locked) return;
            Snapshot();
            int caret = box.Para.Text.Length;
            box.Para.Text += next.Text;
            box.Para.Fmts = box.Para.Fmts.Concat(next.Fmts).ToArray();
            box.Para.Images.AddRange(next.Images);
            list.RemoveAt(idx + 1);
            var host = (ParaHost)box.Parent!;
            if (box.Table is not { } table) _vp.Sync();   // kotak paragraf berikutnya (bila sudah dibuat) dibuang
            else
            {
                var flow = (CellPanel)host.Parent!;
                var nextHost = flow.Controls.OfType<ParaHost>().FirstOrDefault(h => ReferenceEquals(h.Para, next));
                if (nextHost == null)
                {
                    // paragraf berikutnya ada di potongan lain dari baris tabel yang sama: potongannya disusun ulang
                    var para = box.Para;
                    RefreshLabels(); MarkDirty();
                    BeginInvoke(new Action(() => { RebuildTable(table); RefreshLabels(); GoToParagraph(para, caret); }));
                    return;
                }
                flow.Controls.Remove(nextHost); nextHost.Dispose();
            }
            host.Rebuild();
            RefreshLabels(); MarkDirty();
            box.Focus(); box.Select(caret, 0);
            RevealCaret(box);
        }

        /// <summary>
        /// Tempel teks polos; baris baru menjadi paragraf baru (format paragraf dan huruf di kursor ikut). Semua paragraf
        /// disisipkan ke model sekaligus, jadi menempel ribuan baris tidak membuat ribuan kotak satu per satu.
        /// </summary>
        internal void PasteText(ParaBox box)
        {
            string text;
            try { text = Clipboard.GetText(TextDataFormat.UnicodeText); } catch { return; }
            if (string.IsNullOrEmpty(text)) return;
            text = text.Replace("\r\n", "\n").Replace('\r', '\n');
            Snapshot();
            // sel berisi tabel bersarang: jumlah paragrafnya tetap, baris baru menjadi pindah baris biasa
            if (!text.Contains('\n') || box.Cell?.Locked == true) { box.SelectedText = ParaBox.ToBox(text); return; }
            var lines = text.Split('\n');
            box.SelectedText = lines[0];
            var p = box.Para;
            int pos = Math.Clamp(box.SelectionStart, 0, p.Text.Length);
            var carry = pos > 0 && pos - 1 < p.Fmts.Length ? p.Fmts[pos - 1] : p.Fmts.FirstOrDefault() ?? CharFmt.EMPTY;
            string right = p.Text[pos..];
            var rightF = p.Fmts.Skip(pos).ToArray();
            p.Text = p.Text[..pos];
            p.Fmts = p.Fmts.Take(pos).ToArray();
            var list = box.OwnerList;
            int at = list.IndexOf(p) + 1, tpl = p.Origin >= 0 ? p.Origin : p.Tpl;
            EPara last = p;
            for (int i = 1; i < lines.Length; i++)
            {
                bool end = i == lines.Length - 1;
                var fmts = Enumerable.Repeat(carry, lines[i].Length);
                last = new EPara(-1, end ? lines[i] + right : lines[i], (end ? fmts.Concat(rightF) : fmts).ToArray(), p.Pf with { }, tpl);
                list.Insert(at++, last);
            }
            box.RenderAll();
            MarkDirty();
            int caret = lines[^1].Length;
            if (box.Table is { } table)
            {
                // paragraf baru di sel tabel: tabelnya dibangun ulang setelah tombol selesai diproses (kotak ini ikut dibuang)
                BeginInvoke(new Action(() => { RebuildTable(table); RefreshLabels(); GoToParagraph(last, caret); }));
                return;
            }
            _vp.Sync();
            RefreshLabels();
            GoToParagraph(last, caret);
        }

        /// <summary>Panah di tepi paragraf: pindah ke paragraf sebelum / sesudahnya (kotaknya dibuat bila belum ada).</summary>
        internal void MoveFocus(ParaBox from, int dir)
        {
            var all = DocOrderParas();
            int i = all.IndexOf(from.Para), j = i + dir;
            if (i < 0 || j < 0 || j >= all.Count) return;
            GoToParagraph(all[j], dir > 0 ? 0 : int.MaxValue);
        }

        // ================================================================ tabel (dipanggil TableHost)
        internal void TableOp(ETable t, ERow row, ECell cell, string op)
        {
            int ri = t.Rows.IndexOf(row), ci = row.Cells.IndexOf(cell), bodyIdx = _doc.Body.IndexOf(t);
            if (ri < 0 || ci < 0 || bodyIdx < 0) return;   // tabel / baris sudah berubah sejak menu dibuka
            Snapshot();
            switch (op)
            {
                case "rowBelow":
                case "rowAbove":
                    {
                        var nr = new ERow(-1, row.Cells.Select(c => new ECell(-1, new List<EPara> { EPara.Blank(c.Paras.FirstOrDefault()?.Origin ?? c.Paras.FirstOrDefault()?.Tpl ?? -1, c.Paras.FirstOrDefault()?.Pf ?? new ParaFmt()) }, c.Span, false, null, c.Origin >= 0 ? c.Origin : c.TplCell)).ToList(), row.Origin >= 0 ? row.Origin : row.TplRow);
                        t.Rows.Insert(op == "rowBelow" ? ri + 1 : ri, nr);
                        break;
                    }
                case "rowDel":
                    if (t.Rows.Count <= 1) { _doc.Body.Remove(t); break; }
                    t.Rows.RemoveAt(ri);
                    break;
                case "colRight":
                    {
                        int w = t.Grid[ci];
                        int half = Math.Max(400, w / 2);
                        t.Grid[ci] = Math.Max(400, w - half); t.Grid.Insert(ci + 1, half);
                        foreach (var r in t.Rows)
                        {
                            var src = r.Cells[Math.Min(ci, r.Cells.Count - 1)];
                            r.Cells.Insert(Math.Min(ci + 1, r.Cells.Count), new ECell(-1, new List<EPara> { EPara.Blank(src.Paras.FirstOrDefault()?.Origin ?? -1, src.Paras.FirstOrDefault()?.Pf ?? new ParaFmt()) }, 1, false, null, src.Origin >= 0 ? src.Origin : src.TplCell));
                        }
                        break;
                    }
                case "colDel":
                    if (t.Grid.Count <= 1) { _doc.Body.Remove(t); break; }
                    {
                        int w = t.Grid[ci]; t.Grid.RemoveAt(ci);
                        t.Grid[Math.Min(ci, t.Grid.Count - 1)] += w;
                        foreach (var r in t.Rows) if (ci < r.Cells.Count) r.Cells.RemoveAt(ci);
                    }
                    break;
                case "tableDel":
                    _doc.Body.Remove(t);
                    break;
            }
            MarkDirty();
            if (_doc.Body.Contains(t) && t.Rows.Count > 0)
            {
                RebuildTable(t);
                RefreshLabels();
                var focus = t.Rows[Math.Clamp(ri, 0, t.Rows.Count - 1)].Cells.FirstOrDefault(c => !c.VCont)?.Paras.FirstOrDefault();
                if (focus != null) GoToParagraph(focus);
            }
            else
            {
                // tabel dihapus: kursor ke paragraf yang tadinya sesudah tabel
                _vp.Sync();
                RefreshLabels();
                var near = _doc.Body.Skip(bodyIdx).OfType<EPara>().FirstOrDefault() ?? _doc.Body.OfType<EPara>().LastOrDefault();
                if (near != null) GoToParagraph(near);
            }
        }
    }
}
