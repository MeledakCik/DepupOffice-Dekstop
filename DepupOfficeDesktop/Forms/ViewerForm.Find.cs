using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using DepupOfficeDesktop.Controls;
using DepupOfficeDesktop.Core;

namespace DepupOfficeDesktop.Forms
{
    /// <summary>
    /// Cari di Pembaca (Ctrl+F): bilah di bawah bilah alat. PDF &amp; presentasi: lompat ke halaman/slide yang memuat
    /// kata itu (teksnya dibaca sekali di latar, tanpa OCR). Word/Excel: semua temuan ditandai di halaman. Teks biasa
    /// dan tabel CSV: temuan dipilih. Enter / F3 = berikutnya, Shift+Enter / Shift+F3 = sebelumnya, Esc = tutup.
    /// </summary>
    public partial class ViewerForm
    {
        private Panel? _findBar;
        private TextBox? _findBox;
        private Label? _findStatus;
        private readonly System.Windows.Forms.Timer _findDelay = new() { Interval = 300 };
        private Task<List<string>>? _pageTextLoad;
        private List<int> _findPages = new();
        private int _findIndex = -1;
        private string _findQuery = "";
        /// <summary>Nomor pencarian terbaru: hasil pencarian lama yang selesai belakangan dibuang.</summary>
        private int _findSeq;

        /// <summary>Gambar dan tampilan Word cadangan (tanpa WebView2) tidak punya teks yang bisa dicari.</summary>
        private bool FindSupported => _isPdf || _isPptx || UseWebOffice || (!_mime.StartsWith("image/") && _mime != AppStorage.MIME_DOCX);

        internal bool FindBarVisible => _findBar is { Visible: true };
        internal string FindStatusText => _findStatus?.Text ?? "";

        internal void ShowFindBar()
        {
            if (!FindSupported) return;
            if (_findBar == null) BuildFindBar();
            _findBar!.Visible = true;
            _findBox!.Focus();
            _findBox.SelectAll();
        }

        internal void HideFindBar()
        {
            if (!FindBarVisible) return;
            _findDelay.Stop();
            _findSeq++;
            _findBar!.Visible = false;
            if (WebStageActive) _ = _office!.FindAsync("", 0);   // hapus tanda temuan
            _findQuery = ""; _findIndex = -1; _findPages = new();
            if (_pagedCanvas != null) _pagedCanvas.Focus(); else _stagePanel.Focus();
        }

        private void BuildFindBar()
        {
            var bar = new Panel { Dock = DockStyle.Top, Height = S(50), BackColor = Theme.SURFACE, Visible = false };
            bar.Controls.Add(new Panel { Dock = DockStyle.Bottom, Height = 1, BackColor = Theme.LINE });
            var field = new FieldCapsule { Size = new Size(S(340), S(34)), Fill = Theme.SURFACE };
            int ic = S(16);
            var icon = new IconGlyph("search", Theme.MUTED) { Size = new Size(ic, ic) };
            var box = new TextBox
            {
                BorderStyle = BorderStyle.None, Font = Theme.FontBody(10.5f), BackColor = Theme.SURFACE, ForeColor = Theme.TEXT,
                PlaceholderText = "Cari di dokumen", AccessibleName = "Cari di dokumen"
            };
            field.Controls.Add(icon);
            field.Controls.Add(box);
            icon.Location = new Point(S(12), (field.Height - ic) / 2);
            box.Width = field.Width - S(34) - S(16);
            box.Location = new Point(S(34), (field.Height - box.Height) / 2);
            var prev = Tool("up", "Sebelumnya (Shift+Enter)", () => FindStep(-1));
            var next = Tool("down", "Berikutnya (Enter)", () => FindStep(+1));
            var status = new Label { AutoSize = true, Font = Theme.FontBody(9.5f), ForeColor = Theme.MUTED, UseMnemonic = false };
            var close = Tool("close", "Tutup pencarian (Esc)", HideFindBar);
            bar.Controls.AddRange(new Control[] { field, prev, next, status, close });
            void Arrange()
            {
                int h = bar.ClientSize.Height - 1;
                field.Location = new Point(S(16), (h - field.Height) / 2);
                prev.Location = new Point(field.Right + S(6), (h - prev.Height) / 2);
                next.Location = new Point(prev.Right, (h - next.Height) / 2);
                status.Location = new Point(next.Right + S(10), (h - status.Height) / 2);
                close.Location = new Point(bar.ClientSize.Width - close.Width - S(10), (h - close.Height) / 2);
            }
            bar.Resize += (s, e) => Arrange();
            status.SizeChanged += (s, e) => Arrange();
            // mencari sambil mengetik (sedikit ditunda agar tidak mencari di setiap huruf)
            box.TextChanged += (s, e) => { _findDelay.Stop(); _findDelay.Start(); };
            _findDelay.Tick += (s, e) => { _findDelay.Stop(); FindStep(+1); };
            box.KeyDown += (s, e) =>
            {
                if (e.KeyCode != Keys.Enter) return;
                e.SuppressKeyPress = true;
                _findDelay.Stop();
                FindStep(e.Shift ? -1 : +1);
            };
            _findBar = bar; _findBox = box; _findStatus = status;
            // di antara bilah alat dan dokumen: kontrol berindeks lebih tinggi ditempel lebih dulu (lebih atas)
            Controls.Add(bar);
            Controls.SetChildIndex(bar, Controls.GetChildIndex(_stagePanel) + 1);
            Arrange();
        }

        /// <summary>Temuan berikutnya (+1) atau sebelumnya (−1). Kata yang berubah: mulai lagi dari posisi baca sekarang.</summary>
        internal async void FindStep(int step)
        {
            if (_findBox == null || _findStatus == null) return;
            string q = _findBox.Text;
            int seq = ++_findSeq;
            bool fresh = q != _findQuery;
            _findQuery = q;
            if (string.IsNullOrWhiteSpace(q))
            {
                _findPages = new(); _findIndex = -1;
                _findStatus.Text = "";
                if (WebStageActive) await _office!.FindAsync("", 0);
                return;
            }

            if (WebStageActive)
            {
                if (!_officeReady) { _findStatus.Text = "Tunggu sampai dokumen selesai dimuat"; _findQuery = ""; return; }
                var (cur, total) = await _office!.FindAsync(q, step);
                if (seq != _findSeq || IsDisposed) return;
                _findStatus.Text = total == 0 ? "Tidak ditemukan" : $"{cur} dari {total}";
                return;
            }

            if (_isPdf || _isPptx)
            {
                if (_pageTextLoad == null)
                {
                    var token = _readerLifetime.Token;
                    _pageTextLoad = Task.Run(() => ReadPageTexts(token));
                }
                if (!_pageTextLoad.IsCompleted) _findStatus.Text = "Membaca teks dokumen…";
                List<string> texts;
                try { texts = await _pageTextLoad; }
                catch (Exception ex) when (ex is not OutOfMemoryException) { AppLog.Write("Cari: teks dokumen tidak bisa dibaca", ex); texts = new(); }
                if (seq != _findSeq || IsDisposed || _closing) return;
                if (fresh || _findIndex < 0)
                {
                    string needle = Squash(q).Trim();
                    _findPages = Enumerable.Range(0, texts.Count).Where(i => texts[i].Contains(needle, StringComparison.OrdinalIgnoreCase)).ToList();
                    _findIndex = -1;
                }
                int n = _findPages.Count;
                if (n == 0)
                {
                    _findStatus.Text = texts.All(string.IsNullOrWhiteSpace) ? "Dokumen ini tidak berisi teks yang bisa dicari" : "Tidak ditemukan";
                    return;
                }
                bool onHit = _findIndex >= 0 && _findPages[_findIndex] == _curPage;
                int idx = onHit ? (_findIndex + step + n) % n
                    : step > 0 ? _findPages.FindIndex(p => _findIndex < 0 ? p >= _curPage : p > _curPage)
                    : _findPages.FindLastIndex(p => p < _curPage);
                if (idx < 0) idx = step > 0 ? 0 : n - 1;
                _findIndex = idx;
                GoToPage(_findPages[idx]);
                string unit = _isPptx ? "slide" : "halaman";
                _findStatus.Text = $"{(_isPptx ? "Slide" : "Halaman")} {_findPages[idx] + 1} · {idx + 1} dari {n} {unit}";
                return;
            }

            if (FindIn<RichTextBox>(_stagePanel) is { } rtb)
            {
                var hits = Hits(rtb.Text, q);
                if (hits.Count == 0) { _findStatus.Text = "Tidak ditemukan"; return; }
                int at = rtb.SelectionStart;
                int i = hits.IndexOf(at);
                bool onHit = !fresh && i >= 0 && rtb.SelectionLength == q.Length;
                int idx = onHit ? (i + step + hits.Count) % hits.Count
                    : step > 0 ? hits.FindIndex(h => fresh ? h >= at : h > at)
                    : hits.FindLastIndex(h => h < at);
                if (idx < 0) idx = step > 0 ? 0 : hits.Count - 1;
                rtb.HideSelection = false;   // temuan tetap tampak terpilih walau fokus di kotak cari
                rtb.Select(hits[idx], q.Length);
                rtb.ScrollToCaret();
                _findStatus.Text = $"{idx + 1} dari {hits.Count}";
                return;
            }

            if (FindIn<DataGridView>(_stagePanel) is { } grid && _spreadsheet is { } sheet)
            {
                var cells = new List<(int R, int C)>();
                for (int r = 0; r < sheet.Rows.Count; r++)
                    for (int c = 0; c < sheet.Rows[r].Count && c < grid.ColumnCount; c++)
                        if (sheet.Rows[r][c].Contains(q, StringComparison.OrdinalIgnoreCase)) cells.Add((r, c));
                if (cells.Count == 0) { _findStatus.Text = "Tidak ditemukan"; return; }
                var cur = grid.CurrentCell is { } cc ? (cc.RowIndex, cc.ColumnIndex) : (-1, -1);
                int i = cells.IndexOf(cur);
                static int Order((int R, int C) a, (int R, int C) b) => a.R != b.R ? a.R.CompareTo(b.R) : a.C.CompareTo(b.C);
                int idx = !fresh && i >= 0 ? (i + step + cells.Count) % cells.Count
                    : step > 0 ? cells.FindIndex(h => Order(h, cur) >= (fresh ? 0 : 1))
                    : cells.FindLastIndex(h => Order(h, cur) < 0);
                if (idx < 0) idx = step > 0 ? 0 : cells.Count - 1;
                grid.CurrentCell = grid.Rows[cells[idx].R].Cells[cells[idx].C];
                _findStatus.Text = $"{idx + 1} dari {cells.Count}";
            }
        }

        private List<string> ReadPageTexts(CancellationToken token)
        {
            var texts = new List<string>();
            if (_isPptx)
            {
                foreach (var t in PptxRenderer.SlideTexts(_filePath)) texts.Add(Squash(t));
                return texts;
            }
            PdfFile file;
            try { file = PdfToolsX.OpenPdf(_filePath); }
            catch (Exception ex) when (ex is not OutOfMemoryException) { AppLog.Write("Cari: PDF tidak bisa dibuka untuk dibaca teksnya", ex); return texts; }
            if (file.Encrypted && !file.CanExtract) return texts;
            foreach (var page in file.Pages())
            {
                token.ThrowIfCancellationRequested();
                string t = "";
                try { t = PdfLayout.ReadText(file, page); } catch (Exception ex) when (ex is not OutOfMemoryException) { }
                texts.Add(Squash(t));
            }
            return texts;
        }

        /// <summary>Spasi, tab, dan pindah baris jadi satu spasi: kata yang terpotong pindah baris tetap ketemu.</summary>
        private static string Squash(string s) => Regex.Replace(s, @"\s+", " ");

        private static List<int> Hits(string text, string q)
        {
            var hits = new List<int>();
            for (int at = text.IndexOf(q, StringComparison.OrdinalIgnoreCase); at >= 0 && at < text.Length;
                 at = text.IndexOf(q, at + q.Length, StringComparison.OrdinalIgnoreCase))
                hits.Add(at);
            return hits;
        }

        private static T? FindIn<T>(Control root) where T : Control
        {
            foreach (Control c in root.Controls)
                if (c is T hit) return hit;
                else if (FindIn<T>(c) is { } deep) return deep;
            return null;
        }
    }
}
