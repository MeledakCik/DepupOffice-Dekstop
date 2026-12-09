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
    // Editor Word: navigasi; kotak paragraf dibuat saat dituju. Bagian lain kelas ini ada di DocEditorForm*.cs.
    public partial class DocEditorForm
    {
        // ================================================================ navigasi (kotak paragraf dibuat saat dituju)
        /// <summary>Paragraf yang punya kotak teks, urut dokumen: paragraf body dan isi tabel baris demi baris (sel gabungan dilewati).</summary>
        internal List<EPara> DocOrderParas()
        {
            var list = new List<EPara>();
            foreach (var b in _doc.Body)
                if (b is EPara p) list.Add(p);
                else if (b is ETable t)
                    foreach (var r in t.Rows) foreach (var c in r.Cells) if (!c.VCont) list.AddRange(c.Paras);
            return list;
        }

        /// <summary>Satuan tampilan yang memuat paragraf ini: paragraf body itu sendiri, atau bagian tabel yang memuat selnya.</summary>
        internal object? UnitOf(EPara p)
        {
            foreach (var b in _doc.Body)
            {
                if (ReferenceEquals(b, p)) return b;
                if (b is not ETable t) continue;
                for (int ri = 0; ri < t.Rows.Count; ri++)
                {
                    var cells = t.Rows[ri].Cells;
                    for (int ci = 0; ci < cells.Count; ci++)
                    {
                        if (cells[ci].VCont) continue;
                        var paras = cells[ci].Paras;
                        for (int k = 0; k < paras.Count; k++)
                            if (ReferenceEquals(paras[k], p)) return PartAt(t, ri, ci, k);
                    }
                }
            }
            return null;
        }

        private TablePart? PartAt(ETable t, int row, int ci, int k)
        {
            TablePart? any = null;
            foreach (var tp in PartsOf(t))
            {
                if (row < tp.Row0 || row >= tp.Row1) continue;
                if (!tp.IsSlice) return tp;
                any ??= tp;
                if (tp.Range(ci, t.Rows[row].Cells[ci], out int from, out int to) && k >= from && k < to) return tp;
            }
            return any;
        }

        /// <summary>Kotak paragraf ini di dalam kontrol satuannya; isi sel yang masih digambar tanpa kotak dibuatkan kotaknya.</summary>
        private static ParaBox? BoxIn(Control? c, EPara p) => c switch
        {
            ParaHost ph when ReferenceEquals(ph.Para, p) => ph.Realize(),
            TableHost th => th.HostOf(p)?.Realize(),
            _ => null
        };

        /// <summary>Pindah ke paragraf (kotaknya dibuat bila belum ada), letakkan kursor atau pilih teks, lalu gulir seperlunya.</summary>
        internal ParaBox? GoToParagraph(EPara p, int caret = 0, int length = 0)
        {
            var unit = UnitOf(p);
            if (unit == null) return null;
            var box = BoxIn(_vp.Ensure(unit), p);
            if (box == null || box.IsDisposed) return null;
            int at = Math.Clamp(caret, 0, box.TextLength);
            box.Focus();
            box.Select(at, Math.Clamp(length, 0, box.TextLength - at));
            if (box.ScrollBars != RichTextBoxScrollBars.None) box.ScrollToCaret();   // isi sel yang sangat panjang: digulir di dalam kotaknya
            if (!ReferenceEquals(_current, box)) OnBoxFocused(box);   // jendela belum aktif: Focus() tidak memicu GotFocus
            RevealCaret(box);
            return box;
        }

        [DllImport("user32.dll")] private static extern bool GetCaretPos(out Point p);

        /// <summary>Gulir seperlunya agar kursor teks di kotak ini terlihat (mis. mengetik di paragraf yang sudah digulir menjauh).</summary>
        internal void RevealCaret(ParaBox box)
        {
            if (box.IsDisposed || !box.IsHandleCreated || !_vp.IsHandleCreated) return;
            if (!box.Focused || !GetCaretPos(out var pt))
                pt = box.GetPositionFromCharIndex(Math.Min(box.SelectionStart + box.SelectionLength, box.TextLength));
            int line = Math.Max(Theme.S(16), (int)((box.FormatAtCaret().Sz ?? 22) / 2f * _zoom * DeviceDpi / 72f * 1.35f));
            _vp.Reveal(box, new Rectangle(pt.X, pt.Y, 2, line), Theme.S(24));
        }

        /// <summary>Kotak paragraf yang terlihat dan paling dekat dengan titik ini (koordinat area kertas).</summary>
        private (ParaBox Box, Rectangle Rect)? BoxAt(Point pt)
        {
            (ParaBox, Rectangle)? best = null;
            long bestD = long.MaxValue;
            foreach (var b in AllBoxes())
            {
                if (b.IsDisposed || !b.IsHandleCreated || !b.Visible) continue;
                var r = _vp.RectangleToClient(b.RectangleToScreen(b.ClientRectangle));
                if (r.Bottom <= 0 || r.Top >= _vp.ClientSize.Height) continue;   // di luar layar, termasuk yang diparkir
                long dy = pt.Y < r.Top ? r.Top - pt.Y : pt.Y >= r.Bottom ? pt.Y - r.Bottom + 1 : 0;
                long dx = pt.X < r.Left ? r.Left - pt.X : pt.X >= r.Right ? pt.X - r.Right + 1 : 0;
                long d = dy * 4 + dx;
                if (d < bestD) { best = (b, r); bestD = d; }
            }
            return best;
        }

        /// <summary>Letakkan kursor di titik ini (koordinat area kertas) pada kotak paragraf terdekat.</summary>
        private bool PlaceCaretAt(Point pt)
        {
            RealizeAt(pt);
            var hit = BoxAt(pt);
            if (hit == null) return false;
            var (box, r) = hit.Value;
            int idx;
            if (pt.Y >= r.Bottom) idx = box.TextLength;   // di bawah paragraf: akhir paragraf
            else if (pt.Y < r.Top) idx = 0;
            else
            {
                var local = box.PointToClient(_vp.PointToScreen(pt));
                idx = box.GetCharIndexFromPosition(new Point(Math.Clamp(local.X, 0, Math.Max(0, box.Width - 1)), local.Y));
            }
            box.Focus();
            box.Select(Math.Clamp(idx, 0, box.TextLength), 0);
            if (!ReferenceEquals(_current, box)) OnBoxFocused(box);
            RevealCaret(box);
            return true;
        }

        /// <summary>
        /// Titik ini setinggi baris tabel yang isinya masih digambar tanpa kotak: buat kotak paragraf sel terdekat, agar kursor
        /// jatuh di sel itu dan bukan di kotak lain yang kebetulan sudah ada.
        /// </summary>
        private void RealizeAt(Point pt)
        {
            foreach (var c in _vp.LiveControls())
            {
                if (c is not TableHost th || !th.IsHandleCreated) continue;
                var local = th.PointToClient(_vp.PointToScreen(pt));
                if (local.Y < 0 || local.Y >= th.Height) continue;
                th.HostAt(new Point(Math.Clamp(local.X, 0, Math.Max(0, th.Width - 1)), local.Y))?.Realize();
                return;
            }
        }

        /// <summary>Klik di kertas di luar teks (margin, di bawah paragraf terakhir): kursor ke baris terdekat, seperti Word.</summary>
        private void OnPaperClick(Point pt)
        {
            if (_vp.PaperBounds.Contains(pt)) PlaceCaretAt(pt);
        }

        /// <summary>Page Up / Page Down: gulir satu layar, kursor ikut ke posisi layar yang sama.</summary>
        private void PageMove(ParaBox box, int dir)
        {
            if (!box.IsHandleCreated) return;
            if (!box.Focused || !GetCaretPos(out var cp)) cp = box.GetPositionFromCharIndex(box.SelectionStart);
            var at = _vp.PointToClient(box.PointToScreen(cp));
            int before = _vp.ScrollY;
            _vp.ScrollBy(0, dir * Math.Max(Theme.S(40), _vp.ClientSize.Height - Theme.S(40)));
            var pt = new Point(Math.Clamp(at.X, 0, Math.Max(0, _vp.ClientSize.Width - 1)), Math.Clamp(at.Y + Theme.S(4), 0, Math.Max(0, _vp.ClientSize.Height - 1)));
            if (_vp.ScrollY != before && PlaceCaretAt(pt)) return;
            // sudah di awal / akhir dokumen: kursor ke paragraf pertama / terakhir
            var paras = DocOrderParas();
            var target = dir > 0 ? paras.LastOrDefault() : paras.FirstOrDefault();
            if (target != null) GoToParagraph(target, dir > 0 ? int.MaxValue : 0);
        }

        internal string? LabelFor(EPara p) => _labels.TryGetValue(p, out var l) ? l : null;

        internal void RefreshLabels()
        {
            _labels = _doc.ListLabels();
            foreach (var c in _vp.LiveControls())
            {
                if (c is ParaHost ph) ph.UpdateLabel();
                else if (c is TableHost th)
                    foreach (var h in th.Hosts().ToList())
                        if (h.Box != null) h.UpdateLabel();
                        else if (_labels.ContainsKey(h.Para)) h.Realize();   // label daftar hanya tampil di kotak sungguhan
            }
        }
    }
}
