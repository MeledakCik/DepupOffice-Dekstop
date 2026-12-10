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
    /// <summary>
    /// Editor Dokumen Word (.docx) — port DocEditorActivity.kt Android v4.1 di atas <see cref="DocxDocument"/>.
    /// Berkas asli TIDAK ditulis ulang dari nol: hanya teks/format/paragraf/tabel/gambar yang diubah pengguna yang disunting,
    /// sehingga tabel kompleks, gambar, header/footer, kotak teks, dan format lain tetap utuh setelah disimpan.
    /// </summary>
    public partial class DocEditorForm : Form, IMessageFilter, IEditorWindow
    {
        public const string TEMPLATE_SURAT = "surat";
        public const string TEMPLATE_CV = "cv";
        public const string TEMPLATE_BLANK = "blank";
        // template organisasi & administrasi warga (DocTemplates.kt Android)
        public const string TEMPLATE_IZIN = "izin", TEMPLATE_KET_RTRW = "ket_rtrw", TEMPLATE_UNDANGAN = "undangan",
            TEMPLATE_NOTULEN = "notulen", TEMPLATE_HADIR = "hadir", TEMPLATE_PROPOSAL = "proposal";

        /// <summary>(kunci, judul, keterangan) template organisasi untuk galeri di tab Buat.</summary>
        public static readonly (string Key, string Title, string Sub)[] OrgTemplates =
        {
            (TEMPLATE_IZIN, "Surat izin", "Tidak masuk sekolah / kerja"),
            (TEMPLATE_KET_RTRW, "Surat keterangan RT/RW", "Domisili / pengantar"),
            (TEMPLATE_UNDANGAN, "Undangan rapat", "Rapat pengurus / warga"),
            (TEMPLATE_NOTULEN, "Notulen rapat", "Catatan hasil rapat"),
            (TEMPLATE_HADIR, "Daftar hadir", "Tabel nama & tanda tangan"),
            (TEMPLATE_PROPOSAL, "Proposal kegiatan", "Latar belakang s.d. anggaran"),
        };

        /// <summary>Password "Batasi Pengeditan" yang akan dipasang saat simpan (null = tidak diubah).</summary>
        private string? _protectPw;
        private bool _removeProtection;
        /// <summary>Dokumen terkunci & password tidak dimasukkan: editor ditutup, dokumen dibuka di Reader.</summary>
        private bool _readOnlyRejected;

        protected override void OnShown(EventArgs e)
        {
            base.OnShown(e);
            if (_readOnlyRejected && _savePath != null)
            {
                var path = _savePath;
                _dirty = false;
                BeginInvoke(new Action(() =>
                {
                    Hide();
                    using (var v = new ViewerForm(path)) v.ShowDialog(Owner ?? EditorWindows.HostOf(this));
                    Close();
                }));
            }
        }

        private DocxDocument _doc = null!;
        private string? _savePath;            // null = dokumen baru (Simpan → pilih nama)
        private AutoRecover? _recover;
        private Recovery.Entry? _recovered;
        private Controls.NoticeBar? _recoveredNotice;
        private string _displayName;
        private bool _dirty;
        private float _zoom = 1f;

        private DocViewport _vp = null!;
        private Label _titleLbl = null!, _statusLbl = null!;
        private ComboBox _cmbFont = null!, _cmbSize = null!;
        private ParaBox? _current;
        /// <summary>Satu titik urungkan: isi dokumen, header/footer, dan pengaturan halaman.</summary>
        private sealed record UndoState(List<EBlock> Body, HeaderFooter Hf, PageSetup? Page);
        private readonly List<UndoState> _undo = new(), _redo = new();
        private OfficeButton? _undoBtn, _redoBtn;
        private readonly System.Windows.Forms.Timer _snapTimer = new() { Interval = 900 };
        /// <summary>Jumlah kata di bilah status diperbarui setelah jeda mengetik (menghitung seluruh dokumen).</summary>
        private readonly System.Windows.Forms.Timer _statusTimer = new() { Interval = 700 };
        private bool _typingSnapshotTaken;
        private bool _loadingUi;
        private Dictionary<EPara, string> _labels = new();

        internal float PxScale => DeviceDpi / 96f * _zoom;
        internal int Px(int twips) => (int)Math.Round(twips / 15.0 * PxScale);

        public DocEditorForm(string? filePath = null, string? templateKey = null, Recovery.Entry? recovered = null)
        {
            Text = "Editor Word — " + Theme.AppName;
            Theme.SetDpi(DeviceDpi);   // ukuran tombol & teks mengikuti skala layar (juga bila dibuka langsung)
            Size = new Size(Theme.S(1180), Theme.S(820));
            MinimumSize = new Size(Theme.S(820), Theme.S(560));
            StartPosition = FormStartPosition.CenterParent;
            BackColor = Theme.BG;
            KeyPreview = true;
            _displayName = "Dokumen baru";

            if (!string.IsNullOrEmpty(filePath) && File.Exists(filePath))
            {
                var d = DocxDocument.Open(filePath);
                if (d == null)
                {
                    Msg.Show("Berkas ini bukan dokumen Word (.docx) yang valid.", "Editor Word", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    d = NewBlank();
                }
                else { _savePath = filePath; _displayName = Path.GetFileName(filePath); }
                _doc = d!;
                // "Batasi Pengeditan" (hanya-baca + password): seperti Word, mengedit butuh password
                if (_savePath != null && DocxProtect.Of(_savePath) is { } prot)
                {
                    string? msg = null;
                    while (true)
                    {
                        var pw = PdfPasswordDialog.Ask(null, _displayName + " (dikunci hanya-baca)", msg);
                        if (pw == null) { _readOnlyRejected = true; break; }
                        if (prot.Check(pw)) break;
                        msg = "Password salah. Coba lagi, atau Batal untuk membuka di Pembaca (hanya-baca).";
                    }
                }
            }
            else
            {
                _doc = NewBlank()!;
                ApplyTemplate(templateKey ?? TEMPLATE_BLANK);
            }

            // dokumen hasil pemulihan: sumbernya salinan sementara, tujuan Simpan tetap berkas aslinya
            if (recovered != null)
            {
                _recovered = recovered;
                _savePath = AutoRecover.UsableOriginal(recovered);
                if (!string.IsNullOrWhiteSpace(recovered.DisplayName)) _displayName = recovered.DisplayName;
                _dirty = true;
            }

            BuildUi();
            RebuildDocument();
            _snapTimer.Tick += (s, e) => { _snapTimer.Stop(); _typingSnapshotTaken = false; };
            _statusTimer.Tick += (s, e) => { _statusTimer.Stop(); if (!IsDisposed) UpdateStatus(); };
            Application.AddMessageFilter(this);
            _recover = new AutoRecover(this, "docx", () => _dirty, p => _doc.Save(p),
                e => { e.OriginalPath = _savePath; e.DisplayName = _displayName; }, recovered);
            FormClosed += (s, e) =>
            {
                Application.RemoveMessageFilter(this);
                _snapTimer.Dispose();
                _statusTimer.Dispose();
                _recover?.Closed();
                _recover?.Dispose();
                ReleaseGlyphFonts();
            };
        }

        // ================================================================ status & kotor
        internal void MarkDirty()
        {
            if (!_dirty) { _dirty = true; UpdateTitle(); }
            _recover?.Changed();
            _redo.Clear();
            PaintUndo();
            _statusTimer.Stop(); _statusTimer.Start();
        }

        private void UpdateTitle()
        {
            _titleLbl.Text = (_dirty ? "● " : "") + _displayName;
            Text = _displayName + " — Editor Word — " + Theme.AppName;
        }

        internal void UpdateStatus()
        {
            var pg = Page;
            string size = (pg.W, pg.H) switch
            {
                (11906, 16838) or (16838, 11906) => "A4",
                (12240, 15840) or (15840, 12240) => "Letter",
                (11907, 18720) or (18720, 11907) => "F4",
                _ => $"{pg.W / 567.0:0.#}×{pg.H / 567.0:0.#} cm"
            };
            int words = _doc.AllParas().Sum(p => CountWords(p.Text));
            _statusLbl.Text = $"{size} {(pg.Landscape || pg.W > pg.H ? "lanskap" : "potret")}     {words:N0} kata     Bahasa Indonesia";
            UpdateHint();
            _statusBar.SetZoom((int)Math.Round(_zoom * 100));
        }

        /// <summary>Jumlah kata (dipisah spasi), tanpa membuat larik potongan teks.</summary>
        private static int CountWords(string s)
        {
            int n = 0;
            bool inWord = false;
            foreach (char ch in s)
            {
                bool ws = char.IsWhiteSpace(ch);
                if (!ws && !inWord) n++;
                inWord = !ws;
            }
            return n;
        }

        private void SetZoom(float z)
        {
            z = Math.Clamp(z, 0.5f, 2.5f);
            if (Math.Abs(z - _zoom) < 0.001f) return;
            var focus = _current?.Para; int caret = _current?.SelectionStart ?? 0;
            float ratio = z / _zoom;
            _zoom = z;
            RebuildDocument(focus, caret, ratio);
        }

        // ================================================================ undo / redo
        private List<EBlock> CloneBody() => _doc.Body.Select(b => b.DeepCopy()).ToList();
        private UndoState CaptureState() => new(CloneBody(), _doc.Hf, _doc.Page);

        /// <summary>Simpan titik urungkan sebelum perubahan.</summary>
        internal void Snapshot()
        {
            _undo.Add(CaptureState());
            if (_undo.Count > 60) _undo.RemoveAt(0);
            PaintUndo();
        }

        /// <summary>Titik urungkan untuk mengetik: satu per jeda mengetik, bukan per huruf.</summary>
        internal void TypingSnapshot()
        {
            if (!_typingSnapshotTaken) { Snapshot(); _typingSnapshotTaken = true; }
            _snapTimer.Stop(); _snapTimer.Start();
        }

        private void Undo()
        {
            if (_undo.Count == 0) { Theme.Toast(this, "Tidak ada yang bisa diurungkan"); return; }
            _redo.Add(CaptureState());
            Restore(_undo[^1]); _undo.RemoveAt(_undo.Count - 1);
            PaintUndo();
        }

        private void Redo()
        {
            if (_redo.Count == 0) return;
            _undo.Add(CaptureState());
            Restore(_redo[^1]); _redo.RemoveAt(_redo.Count - 1);
            PaintUndo();
        }

        /// <summary>Urungkan/Ulangi redup bila riwayatnya kosong (sama dengan editor Spreadsheet).</summary>
        internal void PaintUndo()
        {
            if (_undoBtn != null) _undoBtn.Enabled = _undo.Count > 0;
            if (_redoBtn != null) _redoBtn.Enabled = _redo.Count > 0;
        }

        private void Restore(UndoState state)
        {
            var body = state.Body;
            bool pageChanged = state.Page != _doc.Page;
            _doc.Hf = state.Hf;
            _doc.Page = state.Page;
            // kursor tetap di paragraf ke-n yang sama dan posisi gulir dipertahankan, bukan kembali ke awal dokumen
            var cur = _current is { IsDisposed: false } c ? c : null;
            int idx = cur != null ? DocOrderParas().IndexOf(cur.Para) : -1;
            int caret = cur?.SelectionStart ?? 0;
            _doc.Body.Clear(); _doc.Body.AddRange(body);
            _typingSnapshotTaken = false;
            _dirty = true; UpdateTitle();
            _recover?.Changed();
            var paras = DocOrderParas();
            RebuildDocument(idx >= 0 && paras.Count > 0 ? paras[Math.Min(idx, paras.Count - 1)] : null, caret, pageChanged ? 0 : 1f);
        }

        // ================================================================ fokus & toolbar sinkron
        internal void OnBoxFocused(ParaBox b)
        {
            _current = b;
            SyncToolbar();
        }

        internal void SyncToolbar()
        {
            var b = _current; if (b == null) return;
            var p = b.Para;
            var lvl = _doc.Styles.HeadingLevel(p.Pf.Style);
            var name = _doc.Styles.Name(p.Pf.Style).ToLowerInvariant();
            int idx = name switch { "title" => 1, "subtitle" => 2, "quote" => 6, _ => lvl switch { 1 => 3, 2 => 4, 3 => 5, _ => 0 } };
            MarkStyle((StdStyle)idx);
            var f = b.FormatAtCaret();
            if (!_cmbFont.Focused) _cmbFont.Text = f.Font ?? "Calibri";
            if (!_cmbSize.Focused) _cmbSize.Text = ((f.Sz ?? 22) / 2.0).ToString("0.#", System.Globalization.CultureInfo.InvariantCulture);
            // tombol tertekan mengikuti teks & paragraf di kursor (seperti Word)
            var c = b.EffectiveAtSelection();
            var eff = _doc.EffPara(p.Pf);
            void M(string k, bool on) { if (_marks.TryGetValue(k, out var btn) && !btn.IsDisposed) btn.Checked = on; }
            M("b", c.B == true); M("i", c.I == true); M("u", c.U == true); M("s", c.S == true);
            M("sub", c.Va == 2); M("sup", c.Va == 1);
            bool list = eff.NumId is > 0;
            M("bul", list && _doc.IsBulletList(eff.NumId)); M("num", list && !_doc.IsBulletList(eff.NumId));
            int al = eff.Align ?? 0;
            for (int i = 0; i < 4; i++) M("a" + i, al == i);
            UpdateHint();   // tautan di kursor: alamatnya di bilah status
        }

        // ================================================================ menutup, pintasan keyboard, roda mouse
        protected override void OnFormClosing(FormClosingEventArgs e)
        {
            _recover?.Closing(e);
            if (_dirty && Ui.ShouldAskToSave(e))
            {
                var choice = Ui.AskSaveChanges(this, _displayName);
                if (choice == SaveChoice.Cancel || (choice == SaveChoice.Save && !Save())) { e.Cancel = true; return; }
            }
            base.OnFormClosing(e);
        }

        protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
        {
            switch (keyData)
            {
                case Keys.Control | Keys.V: case Keys.Shift | Keys.Insert: if (ActiveControlDeep() is ParaBox pb) { PasteText(pb); return true; } break;
                case Keys.Control | Keys.D1: case Keys.Control | Keys.D2: case Keys.Control | Keys.D5: case Keys.Control | Keys.Shift | Keys.L: return true;
                case Keys.Control | Keys.F: ShowFindReplace(false); return true;
                // dokumen panjang: Ctrl+Home/End ke awal/akhir dokumen, Page Up/Down satu layar (bukan hanya di dalam satu paragraf)
                case Keys.Control | Keys.Home:
                    if (ActiveControlDeep() is ParaBox && DocOrderParas().FirstOrDefault() is { } first) { GoToParagraph(first, 0); return true; }
                    break;
                case Keys.Control | Keys.End:
                    if (ActiveControlDeep() is ParaBox && DocOrderParas().LastOrDefault() is { } last) { GoToParagraph(last, int.MaxValue); return true; }
                    break;
                case Keys.PageDown: case Keys.PageUp:
                    if (ActiveControlDeep() is ParaBox pg) { PageMove(pg, keyData == Keys.PageDown ? 1 : -1); return true; }
                    break;
                case Keys.Control | Keys.OemCloseBrackets: StepFont(1); return true;
                case Keys.Control | Keys.OemOpenBrackets: StepFont(-1); return true;
                case Keys.Control | Keys.H: ShowFindReplace(true); return true;
                case Keys.Control | Keys.K:
                    // fokus di pita / kanvas: tautan di kursor dokumen terakhir; di isian lain (mis. kotak cari) tombolnya dibiarkan
                    if (ActiveControlDeep() is ParaBox lb) { LinkDialog(lb); return true; }
                    if (ActiveControlDeep() is not TextBoxBase and not ComboBox && _current is { IsDisposed: false }) { LinkDialog(); return true; }
                    break;
                case Keys.Control | Keys.S: Save(); return true;
                case Keys.Control | Keys.Shift | Keys.S: SaveAs(); return true;
                case Keys.Control | Keys.P: PrintDoc(); return true;
                case Keys.Control | Keys.Z: Undo(); return true;
                case Keys.Control | Keys.Y: case Keys.Control | Keys.Shift | Keys.Z: Redo(); return true;
                case Keys.Control | Keys.B: ToggleChar(c => c.B == true, (c, v) => c with { B = v }); return true;
                case Keys.Control | Keys.I: ToggleChar(c => c.I == true, (c, v) => c with { I = v }); return true;
                case Keys.Control | Keys.U: ToggleChar(c => c.U == true, (c, v) => c with { U = v }); return true;
                case Keys.Control | Keys.L: ApplyPara(p => p with { Align = 0 }); return true;
                case Keys.Control | Keys.E: ApplyPara(p => p with { Align = 1 }); return true;
                case Keys.Control | Keys.R: ApplyPara(p => p with { Align = 2 }); return true;
                case Keys.Control | Keys.J: ApplyPara(p => p with { Align = 3 }); return true;
                case Keys.Control | Keys.Oemplus: case Keys.Control | Keys.Add: SetZoom(_zoom + 0.1f); return true;
                case Keys.Control | Keys.OemMinus: case Keys.Control | Keys.Subtract: SetZoom(_zoom - 0.1f); return true;
            }
            return base.ProcessCmdKey(ref msg, keyData);
        }

        private Control? ActiveControlDeep() { Control? c = ActiveControl; while (c is ContainerControl cc && cc.ActiveControl != null) c = cc.ActiveControl; return c; }

        /// <summary>
        /// Roda mouse: Ctrl + roda di mana pun di editor ini = zoom; roda di atas kertas (juga di atas paragraf) menggulir
        /// dokumen, Shift + roda / roda miring menggeser ke samping.
        /// </summary>
        public bool PreFilterMessage(ref Message m)
        {
            const int WM_MOUSEWHEEL = 0x020A, WM_MOUSEHWHEEL = 0x020E;
            if (m.Msg != WM_MOUSEWHEEL && m.Msg != WM_MOUSEHWHEEL) return false;
            if (IsDisposed || Control.FromChildHandle(m.HWnd) is not { } target || !ReferenceEquals(target.FindForm(), this)) return false;
            int delta = (short)((long)m.WParam >> 16);
            if (m.Msg == WM_MOUSEWHEEL && (ModifierKeys & Keys.Control) != 0)
            {
                SetZoom(_zoom + (delta > 0 ? 0.1f : -0.1f));
                return true;
            }
            if (!ReferenceEquals(target, _vp) && !_vp.Contains(target)) return false;   // pita, kotak pilihan: roda milik mereka
            if (m.Msg == WM_MOUSEWHEEL && (ModifierKeys & Keys.Shift) == 0 && target is ParaBox { ScrollBars: RichTextBoxScrollBars.Vertical })
                return false;   // isi sel tabel yang sangat panjang: digulir di dalam kotaknya sendiri
            if (m.Msg == WM_MOUSEHWHEEL) _vp.Wheel(-delta, horizontal: true);
            else _vp.Wheel(delta, horizontal: (ModifierKeys & Keys.Shift) != 0);
            return true;
        }

        // ================================================================ akses untuk kontrol anak
        internal DocxDocument Doc => _doc;
        internal bool LoadingUi => _loadingUi;
        internal float Zoom => _zoom;
        internal DocViewport Viewport => _vp;

        // ================================================================ jendela editor (EditorWindows)
        private Action<string>? _documentSaved;
        string? IEditorWindow.DocumentPath => _savePath;
        event Action<string>? IEditorWindow.DocumentSaved { add => _documentSaved += value; remove => _documentSaved -= value; }
        void IEditorWindow.FlushRecovery() => _recover?.Flush();
    }
}
