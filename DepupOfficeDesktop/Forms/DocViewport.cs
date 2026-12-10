using System;
using System.Collections.Generic;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using DepupOfficeDesktop.Core;

namespace DepupOfficeDesktop.Forms
{
    /// <summary>
    /// Kontrol satuan yang isinya jauh lebih tinggi dari layar (paragraf ribuan baris). Satuannya di kertas setinggi isi,
    /// tetapi kontrolnya hanya sedikit lebih tinggi dari layar: diletakkan di bagian isi yang sedang terlihat lalu isinya
    /// digeser ke sana, sehingga isi ikut gulir dokumen seperti di Word tanpa kontrol yang melewati batas koordinat jendela.
    /// </summary>
    internal interface IWindowedBlock
    {
        /// <summary>Tinggi isi seluruhnya (tanpa margin kontrol); 0 = kontrol biasa yang setinggi isinya.</summary>
        int WindowedHeight { get; }
        /// <summary>Posisi isi yang sedang tampil di tepi atas kontrol (piksel dari atas isi).</summary>
        int ShownOffset { get; }
        /// <summary>Tampilkan isi mulai <paramref name="offset"/> piksel dari atasnya di tepi atas kontrol; kembalikan posisi yang benar-benar tampil.</summary>
        int ShowFrom(int offset);
    }

    /// <summary>
    /// Kertas Editor Word yang tetap ringan untuk dokumen ratusan halaman. Isi kertas adalah deretan satuan tampilan
    /// (paragraf, gambar, pemisah halaman, atau sekelompok baris tabel); hanya satuan di sekitar layar yang dibuatkan kontrol,
    /// yang lain cukup diingat tingginya. Posisi gulir disimpan sendiri sebagai angka, sehingga kontrol tidak pernah
    /// diletakkan di koordinat besar. Windows memotong posisi jendela di 32.767 piksel: editor lama yang menaruh semua
    /// paragraf di satu panel tinggi menumpuk isi setelah ±300 paragraf, akhir dokumen tak terjangkau, dan dokumen ±5.000
    /// paragraf gagal dibuka karena handle jendela habis.
    /// </summary>
    internal sealed class DocViewport : Control
    {
        private sealed class Slot
        {
            public readonly object Unit;
            public int Y, H;
            public Control? Ctl;
            public Slot(object unit, int h) { Unit = unit; H = Math.Max(1, h); }
        }

        private readonly Func<IReadOnlyList<object>> _units;
        private readonly Func<object, Control> _make;
        private readonly Func<object, int> _estimate;
        private List<Slot> _slots = new();
        private Dictionary<object, Slot> _map = new(ReferenceEqualityComparer.Instance);
        private readonly Dictionary<Control, Slot> _live = new();
        private int _scrollX, _scrollY, _shownX, _shownY, _wheelRest;
        private int _paperW, _paperMinH, _padL, _padT, _padB;
        private bool _yDirty = true, _inSync, _again, _tracking;
        private (int X, int H, int W) _paintedPaper;

        /// <summary>Kontrol blok yang tidak boleh dibuang walau jauh dari layar (memegang fokus atau paragraf aktif).</summary>
        public Func<Control, bool>? Keep;
        /// <summary>Kontrol blok akan dibuang: keluar dari jangkauan layar, bloknya dihapus dari dokumen, atau dibangun ulang.</summary>
        public event Action<Control>? Removing;
        /// <summary>Klik kiri di kertas atau kanvas yang tidak mengenai kontrol blok (titik dalam koordinat kontrol ini).</summary>
        public event Action<Point>? EmptyClick;
        /// <summary>Kertas selesai digambar (kontrol blok tergambar di atasnya): tempat menggambar isi margin, mis. header dan footer.</summary>
        public event PaintEventHandler? PaperPainted;

        /// <param name="units">Satuan tampilan urut dokumen; dibandingkan per referensi, jadi satuan yang sama harus objek yang sama.</param>
        /// <param name="make">Buat kontrol satuan.</param>
        /// <param name="estimate">Perkiraan tinggi satuan yang belum dibuatkan kontrol (dikoreksi begitu tampil).</param>
        public DocViewport(Func<IReadOnlyList<object>> units, Func<object, Control> make, Func<object, int> estimate)
        {
            _units = units; _make = make; _estimate = estimate;
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.UserPaint | ControlStyles.ResizeRedraw, true);
            SetStyle(ControlStyles.Selectable, false);   // klik di kanvas tidak mengambil kursor dari paragraf
            TabStop = false;
        }

        protected override CreateParams CreateParams
        {
            get
            {
                var cp = base.CreateParams;
                cp.Style |= WS_VSCROLL | WS_HSCROLL;   // bilah gulir jendela: tidak pernah mengambil fokus seperti kontrol ScrollBar
                return cp;
            }
        }

        // ================================================================ geometri (koordinat konten: 0 = tepi atas kanvas)
        private static int Gap => Theme.S(20);
        /// <summary>Kontrol berjendela (<see cref="IWindowedBlock"/>) mulai sejauh ini di atas tepi atas layar dan berakhir sejauh ini di bawahnya.</summary>
        public static int WindowSlack => Theme.S(48);
        private int ViewW => Math.Max(0, ClientSize.Width);
        private int ViewH => Math.Max(0, ClientSize.Height);
        private int BodyH { get { EnsureY(); return _slots.Count == 0 ? 0 : _slots[^1].Y + _slots[^1].H; } }
        private int PaperH => Math.Max(_paperMinH, _padT + BodyH + _padB);
        private int BodyTop => Gap + _padT;
        private int PaperLeftUnscrolled => Math.Max(Gap, (ViewW - _paperW) / 2);
        public int ContentHeight => Gap + PaperH + Gap;
        public int ContentWidth => _paperW + 2 * Gap;
        public int ScrollX => _scrollX;
        public int ScrollY => _scrollY;
        public int MaxScrollY { get { EnsureY(); return Math.Max(0, ContentHeight - ViewH); } }
        private int MaxScrollX => Math.Max(0, ContentWidth - ViewW);
        /// <summary>Kertas dalam koordinat kontrol ini (bisa jauh lebih tinggi dari layar).</summary>
        public Rectangle PaperBounds => new(PaperLeftUnscrolled - _scrollX, Gap - _scrollY, _paperW, PaperH);
        /// <summary>Jumlah satuan yang sedang punya kontrol.</summary>
        public int LiveCount => _live.Count;
        /// <summary>Jumlah satuan tampilan di kertas.</summary>
        public int UnitCount => _slots.Count;

        /// <summary>Ukuran kertas dan margin dalam piksel layar (sudah termasuk zoom). Dilanjutkan dengan <see cref="Reset"/>.</summary>
        public void SetPaper(int width, int minHeight, int padLeft, int padTop, int padBottom)
        {
            _paperW = Math.Max(1, width); _paperMinH = Math.Max(1, minHeight);
            _padL = padLeft; _padT = padTop; _padB = padBottom;
        }

        private void EnsureY()
        {
            if (!_yDirty) return;
            int y = 0;
            foreach (var s in _slots) { s.Y = y; y += s.H; }
            _yDirty = false;
        }

        /// <summary>Indeks blok pertama yang bagian bawahnya di bawah <paramref name="y"/> (koordinat isi kertas).</summary>
        private int IndexAt(int y)
        {
            EnsureY();
            int lo = 0, hi = _slots.Count;
            while (lo < hi)
            {
                int mid = (lo + hi) >> 1;
                if (_slots[mid].Y + _slots[mid].H <= y) lo = mid + 1; else hi = mid;
            }
            return lo;
        }

        // ================================================================ model → kontrol
        /// <summary>
        /// Buang semua kontrol blok lalu susun ulang dari model; posisi gulir dipertahankan. <paramref name="scale"/> &gt; 0:
        /// tinggi lama dipakai lagi sebagai perkiraan (dikali skala, mis. rasio zoom) untuk blok yang sama atau dokumen yang
        /// susunannya sama (dimuat ulang setelah disimpan, urungkan); 0 = perkirakan ulang semuanya (lebar teks berubah).
        /// </summary>
        public void Reset(float scale = 1f)
        {
            foreach (var s in _slots) if (s.Ctl != null) Drop(s);
            var units = _units();
            var old = _slots;
            var oldMap = _map;
            bool sameShape = scale > 0 && old.Count == units.Count;
            for (int i = 0; sameShape && i < units.Count; i++) sameShape = old[i].Unit.GetType() == units[i].GetType();
            _slots = new List<Slot>(units.Count);
            _map = new Dictionary<object, Slot>(ReferenceEqualityComparer.Instance);
            for (int i = 0; i < units.Count; i++)
            {
                var u = units[i];
                int h = scale > 0 && oldMap.TryGetValue(u, out var prev) ? (int)Math.Round(prev.H * scale)
                    : sameShape ? (int)Math.Round(old[i].H * scale)
                    : _estimate(u);
                var s = new Slot(u, h);
                _slots.Add(s);
                _map.TryAdd(u, s);
            }
            _yDirty = true;
            if (scale > 0 && Math.Abs(scale - 1f) > 0.0001f)
            {
                _scrollY = (int)Math.Round(_scrollY * scale);
                _scrollX = (int)Math.Round(_scrollX * scale);
            }
            Invalidate();
            Sync();
        }

        /// <summary>Kontrol satuan ini dibuat ulang (isinya berubah di model).</summary>
        public void Rebuild(object unit)
        {
            if (_map.TryGetValue(unit, out var s) && s.Ctl != null) Drop(s);
            Sync();
        }

        /// <summary>Kontrol satuan ini bila sedang dibuat; null = belum (jauh dari layar).</summary>
        public Control? ControlOf(object unit) => _map.TryGetValue(unit, out var s) ? s.Ctl : null;

        /// <summary>Kontrol satuan yang sedang dibuat, urut dokumen (salinan: aman dipakai walau isinya berubah).</summary>
        public List<Control> LiveControls()
        {
            var list = new List<Control>(_live.Count);
            foreach (var s in _slots) if (s.Ctl != null) list.Add(s.Ctl);
            return list;
        }

        /// <summary>Pastikan satuan punya kontrol: digulir ke dekatnya bila jauh dari layar.</summary>
        public Control? Ensure(object unit)
        {
            Sync();
            if (!_map.TryGetValue(unit, out var s)) return null;
            if (s.Ctl != null) return s.Ctl;
            if (IsHandleCreated && ViewH > 0)
            {
                EnsureY();
                ScrollTo(_scrollX, BodyTop + s.Y - ViewH / 3);
                if (s.Ctl != null) return s.Ctl;
            }
            Make(s);   // jendela belum tampil: posisinya dirapikan saat tampil
            Position();
            return s.Ctl;
        }

        /// <summary>Satuan di ketinggian <paramref name="viewY"/> (koordinat kontrol ini); null = di atas satuan pertama atau di bawah yang terakhir.</summary>
        public object? UnitAt(int viewY)
        {
            int y = viewY + _scrollY - BodyTop;
            if (y < 0) return null;
            int i = IndexAt(y);
            return i < _slots.Count ? _slots[i].Unit : null;
        }

        /// <summary>
        /// Selaraskan dengan model: blok baru dan yang terhapus, kontrol untuk blok di sekitar layar, posisi, dan bilah gulir.
        /// Dipanggil setelah model berubah; aman dipanggil berulang.
        /// </summary>
        public void Sync()
        {
            if (_inSync) { _again = true; return; }
            _inSync = true;
            SuspendLayout();
            try
            {
                for (int pass = 0; ; pass++)
                {
                    _again = false;
                    Reconcile();
                    ClampScroll();
                    bool made = Fill();
                    if ((made || _again) && pass < 64) continue;   // tinggi sebenarnya berbeda dari perkiraan: hitung ulang jendela
                    Trim();
                    Position();
                    UpdateScrollBars();                            // bilah gulir mendatar muncul/hilang → ukuran klien berubah → _again
                    if (!_again || pass >= 64) break;
                }
                RepaintIfMoved();
            }
            finally
            {
                ResumeLayout(false);
                _inSync = false;
            }
        }

        /// <summary>Daftar satuan mengikuti model (dibandingkan per referensi); satuan yang terlihat paling atas tetap di tempatnya.</summary>
        private void Reconcile()
        {
            var units = _units();
            if (units.Count == _slots.Count)
            {
                int i = 0;
                while (i < units.Count && ReferenceEquals(units[i], _slots[i].Unit)) i++;
                if (i == units.Count) return;
            }
            EnsureY();
            int ai = IndexAt(_scrollY - BodyTop);
            var anchor = ai < _slots.Count ? _slots[ai] : null;
            int anchorY = anchor?.Y ?? 0;

            var list = new List<Slot>(units.Count);
            var map = new Dictionary<object, Slot>(ReferenceEqualityComparer.Instance);
            var used = new HashSet<Slot>();
            foreach (var u in units)
            {
                var s = _map.TryGetValue(u, out var old) && used.Add(old) ? old : new Slot(u, _estimate(u));
                used.Add(s);
                list.Add(s);
                map.TryAdd(u, s);
            }
            foreach (var s in _slots) if (!used.Contains(s)) Drop(s);
            _slots = list; _map = map; _yDirty = true;
            if (anchor != null && used.Contains(anchor))
            {
                EnsureY();
                _scrollY += anchor.Y - anchorY;
            }
        }

        private void ClampScroll()
        {
            EnsureY();
            _scrollY = Math.Clamp(_scrollY, 0, MaxScrollY);
            _scrollX = Math.Clamp(_scrollX, 0, MaxScrollX);
        }

        /// <summary>Buat kontrol untuk blok di layar ditambah setengah layar di atas dan di bawahnya. true = ada yang dibuat.</summary>
        private bool Fill()
        {
            int viewH = ViewH;
            if (!IsHandleCreated || viewH <= 0) return false;
            int margin = _tracking ? 0 : viewH / 2;   // saat kenop digeser cukup yang terlihat
            bool made = false;
            for (int i = IndexAt(_scrollY - BodyTop - margin); i < _slots.Count; i++)
            {
                EnsureY();
                var s = _slots[i];
                int top = _scrollY - BodyTop;
                if (s.Y >= top + viewH + margin) break;
                if (s.Ctl != null || s.Y + s.H <= top - margin) continue;
                Make(s);
                made = true;
            }
            return made;
        }

        /// <summary>Buang kontrol blok yang sudah jauh dari layar (lebih dari 1,5 layar), kecuali yang memegang fokus.</summary>
        private void Trim()
        {
            int viewH = ViewH;
            if (!IsHandleCreated || viewH <= 0 || _live.Count == 0) return;
            EnsureY();
            int top = _scrollY - BodyTop;
            int lo = top - viewH * 3 / 2, hi = top + viewH * 5 / 2;
            List<Slot>? far = null;
            foreach (var (c, s) in _live)
                if ((s.Y + s.H < lo || s.Y > hi) && !(Keep?.Invoke(c) ?? false)) (far ??= new()).Add(s);
            if (far != null) foreach (var s in far) Drop(s);
        }

        private void Make(Slot s)
        {
            var c = _make(s.Unit);
            s.Ctl = c;
            _live[c] = s;
            c.Location = new Point(-Math.Min(c.Width, 30000) - Theme.S(64), -Math.Min(c.Height, 30000) - Theme.S(64));
            c.SizeChanged += OnBlockSize;
            Controls.Add(c);   // dibuat di luar layar (diparkir): kotak di dalamnya menyesuaikan tinggi tanpa digambar ulang
            Measure(c);   // handle dibuat saat ditambahkan: tingginya sudah sebenarnya
        }

        private void Drop(Slot s)
        {
            var c = s.Ctl;
            if (c == null) return;
            s.Ctl = null;
            _live.Remove(c);
            c.SizeChanged -= OnBlockSize;
            Removing?.Invoke(c);
            Controls.Remove(c);
            c.Dispose();
        }

        private void OnBlockSize(object? sender, EventArgs e)
        {
            if (sender is Control c) Measure(c);
        }

        /// <summary>Tinggi isi kontrol berjendela berubah walau kontrolnya tetap setinggi layar (mengetik di paragraf raksasa).</summary>
        public void Remeasure(Control c) => Measure(c);

        private void Measure(Control c)
        {
            if (!IsHandleCreated || !_live.TryGetValue(c, out var s)) return;   // sebelum tampil tinggi kontrol belum benar
            int h = Math.Max(1, (c is IWindowedBlock { WindowedHeight: > 0 } wb ? wb.WindowedHeight : c.Height) + c.Margin.Vertical);
            if (h == s.H) return;
            EnsureY();
            // blok yang seluruhnya di atas layar berubah tinggi: geser posisi gulir agar yang sedang dibaca tidak ikut bergeser
            if (s.Y + s.H <= _scrollY - BodyTop) _scrollY += h - s.H;
            s.H = h;
            _yDirty = true;
            if (_inSync) { _again = true; return; }
            // dipanggil dari peristiwa kontrol itu sendiri (mis. mengetik menambah baris): blok di bawahnya digeser sekarang,
            // membuat / membuang kontrol menunggu antrean pesan berikutnya (tetap sebelum layar digambar ulang)
            ClampScroll();
            Position();
            UpdateScrollBars();
            RepaintIfMoved();
            RequestSync();
        }

        private bool _syncQueued;

        private void RequestSync()
        {
            if (_syncQueued || !IsHandleCreated) return;
            _syncQueued = true;
            BeginInvoke(new Action(() =>
            {
                _syncQueued = false;
                if (!IsDisposed) Sync();
            }));
        }

        /// <summary>Letakkan kontrol blok di tempatnya; yang jauh dari layar (memegang fokus) diparkir di luar layar.</summary>
        private void Position()
        {
            EnsureY();
            int viewH = ViewH;
            int x0 = PaperLeftUnscrolled - _scrollX + _padL, y0 = BodyTop - _scrollY;
            int far = Math.Max(viewH, Theme.S(400)) * 3;
            foreach (var (c, s) in _live)
            {
                int x = x0 + c.Margin.Left;
                int y = y0 + s.Y + c.Margin.Top;
                if (c is IWindowedBlock wb && wb.WindowedHeight > 0)
                {
                    // isi setinggi ribuan baris: kontrol setinggi layar diletakkan di bagian yang terlihat (mulai sedikit di atas
                    // tepi atas layar), lalu isinya digeser ke bagian itu
                    int want = Math.Clamp(-y - WindowSlack, 0, Math.Max(0, wb.WindowedHeight - c.Height));
                    y += wb.ShowFrom(want);
                }
                if (y > viewH + far || y + c.Height < -far) y = -Math.Min(c.Height, 30000) - Theme.S(64);
                if (c.Left != x || c.Top != y) c.Location = new Point(x, y);
            }
        }

        // ================================================================ menggulir
        /// <summary>Gulir ke posisi isi (x, y); dibatasi ke ukuran isi.</summary>
        public void ScrollTo(int x, int y)
        {
            EnsureY();
            x = Math.Clamp(x, 0, MaxScrollX);
            y = Math.Clamp(y, 0, MaxScrollY);
            if (x == _scrollX && y == _scrollY) return;
            _scrollX = x; _scrollY = y;
            if (IsHandleCreated && Math.Abs(_shownY - y) < ViewH && Math.Abs(_shownX - x) < ViewW)
            {
                // geser gambar yang sudah ada beserta kontrol anaknya, cukup bagian yang baru terlihat yang digambar ulang
                ScrollWindowEx(Handle, _shownX - x, _shownY - y, IntPtr.Zero, IntPtr.Zero, IntPtr.Zero, IntPtr.Zero, SW_INVALIDATE | SW_ERASE | SW_SCROLLCHILDREN);
                _shownX = x; _shownY = y;
            }
            Sync();
        }

        public void ScrollBy(int dx, int dy) => ScrollTo(_scrollX + dx, _scrollY + dy);

        /// <summary>
        /// Kontrol berjendela menggulir isinya sendiri sejauh <paramref name="delta"/> (kursor melewati tepi jendelanya, seret
        /// untuk memilih): dokumen ikut digulir sebanyak itu, jadi isi yang sudah digeser tetap di tempatnya di layar.
        /// </summary>
        public void FollowInner(Control c, int delta)
        {
            if (delta == 0 || !_live.ContainsKey(c)) return;
            ScrollTo(_scrollX, _scrollY + delta);
            Position();   // di tepi dokumen gulirannya tertahan: isi kontrol diselaraskan lagi dengan letaknya
        }

        /// <summary>Roda mouse: <paramref name="delta"/> positif = menjauh dari pengguna (naik / ke kiri).</summary>
        public void Wheel(int delta, bool horizontal)
        {
            int lines = SystemInformation.MouseWheelScrollLines;
            int view = horizontal ? ViewW : ViewH;
            int step = lines <= 0 ? Math.Max(Theme.S(40), view - Theme.S(40)) : lines * Theme.S(20);   // -1 = satu layar per putaran
            _wheelRest += delta * step;
            int px = _wheelRest / 120;   // roda presisi (touchpad) mengirim kelipatan kecil: sisanya dikumpulkan
            _wheelRest -= px * 120;
            if (px == 0) return;
            if (horizontal) ScrollBy(-px, 0); else ScrollBy(0, -px);
        }

        /// <summary>Gulir seperlunya agar persegi <paramref name="r"/> (koordinat <paramref name="inner"/>) terlihat utuh.</summary>
        public void Reveal(Control inner, Rectangle r, int margin)
        {
            if (!IsHandleCreated || inner.IsDisposed) return;
            Control? c = inner;
            while (c != null && !ReferenceEquals(c.Parent, this)) c = c.Parent;
            if (c == null || !_live.TryGetValue(c, out var s)) return;
            EnsureY();
            // posisi di dalam kontrol blok tetap benar walau bloknya sedang diparkir
            var p = ReferenceEquals(inner, c) ? r.Location : c.PointToClient(inner.PointToScreen(r.Location));
            // kontrol berjendela: titik di dalamnya berada sejauh isi yang sedang tampil di bawah tepi atas satuannya
            if (c is IWindowedBlock wb && wb.WindowedHeight > 0) p.Y += wb.ShownOffset;
            int top = BodyTop + s.Y + c.Margin.Top + p.Y, bottom = top + r.Height;
            int left = PaperLeftUnscrolled + _padL + c.Margin.Left + p.X, right = left + r.Width;
            int y = _scrollY, x = _scrollX;
            if (bottom < y - ViewH / 2 || top > y + ViewH + ViewH / 2) y = top - ViewH / 3;   // lompatan jauh (Cari, Ctrl+End): sepertiga atas layar
            else
            {
                // dekat (mengetik, panah): gulir seperlunya saja
                if (bottom + margin > y + ViewH) y = bottom + margin - ViewH;
                if (top - margin < y) y = top - margin;
            }
            if (right + margin > x + ViewW) x = right + margin - ViewW;
            if (left - margin < x) x = left - margin;
            ScrollTo(x, y);
        }

        /// <summary>Gulir agar satuan terlihat (seluruhnya bila muat).</summary>
        public void RevealUnit(object unit)
        {
            if (Ensure(unit) is { } c) Reveal(c, new Rectangle(0, 0, 1, c.Height), Theme.S(12));
        }

        private void UpdateScrollBars()
        {
            if (!IsHandleCreated) return;
            var v = new SCROLLINFO
            {
                cbSize = (uint)Marshal.SizeOf<SCROLLINFO>(), fMask = SIF_RANGE | SIF_PAGE | SIF_POS | SIF_DISABLENOSCROLL,
                nMin = 0, nMax = Math.Max(0, ContentHeight - 1), nPage = (uint)ViewH, nPos = _scrollY,
            };
            SetScrollInfo(Handle, SB_VERT, ref v, true);
            var h = new SCROLLINFO
            {
                cbSize = (uint)Marshal.SizeOf<SCROLLINFO>(), fMask = SIF_RANGE | SIF_PAGE | SIF_POS,
                nMin = 0, nMax = Math.Max(0, ContentWidth - 1), nPage = (uint)ViewW, nPos = _scrollX,
            };
            SetScrollInfo(Handle, SB_HORZ, ref h, true);   // tanpa DISABLENOSCROLL: hilang sendiri bila kertas muat
        }

        private int TrackPos(int bar)
        {
            var si = new SCROLLINFO { cbSize = (uint)Marshal.SizeOf<SCROLLINFO>(), fMask = SIF_TRACKPOS };
            return GetScrollInfo(Handle, bar, ref si) ? si.nTrackPos : bar == SB_VERT ? _scrollY : _scrollX;
        }

        private void OnScrollMessage(int bar, int code)
        {
            bool vertical = bar == SB_VERT;
            int pos = vertical ? _scrollY : _scrollX;
            int view = vertical ? ViewH : ViewW;
            int page = Math.Max(Theme.S(40), view - Theme.S(40)), line = Theme.S(48);
            switch (code)
            {
                case SB_LINEUP: pos -= line; break;
                case SB_LINEDOWN: pos += line; break;
                case SB_PAGEUP: pos -= page; break;
                case SB_PAGEDOWN: pos += page; break;
                case SB_THUMBTRACK: _tracking = true; pos = TrackPos(bar); break;
                case SB_THUMBPOSITION: pos = TrackPos(bar); break;
                case SB_TOP: pos = 0; break;
                case SB_BOTTOM: pos = int.MaxValue / 2; break;
                case SB_ENDSCROLL:
                    if (_tracking) { _tracking = false; Sync(); }
                    return;
                default: return;
            }
            if (vertical) ScrollTo(_scrollX, pos); else ScrollTo(pos, _scrollY);
        }

        private void RepaintIfMoved()
        {
            if (!IsHandleCreated) return;
            var paper = (PaperLeftUnscrolled, PaperH, _paperW);
            if (_shownX != _scrollX || _shownY != _scrollY || paper != _paintedPaper)
            {
                _shownX = _scrollX; _shownY = _scrollY; _paintedPaper = paper;
                Invalidate();
            }
        }

        // ================================================================ Windows
        protected override void WndProc(ref Message m)
        {
            if ((m.Msg == WM_VSCROLL || m.Msg == WM_HSCROLL) && m.LParam == IntPtr.Zero)
            {
                OnScrollMessage(m.Msg == WM_VSCROLL ? SB_VERT : SB_HORZ, (int)(m.WParam.ToInt64() & 0xFFFF));
                return;
            }
            base.WndProc(ref m);
        }

        protected override void OnHandleCreated(EventArgs e)
        {
            base.OnHandleCreated(e);
            _shownX = _scrollX; _shownY = _scrollY;
            UpdateScrollBars();
            // kontrol anak baru dibuat setelah ini: ukur ulang setelah semuanya tampil
            BeginInvoke(new Action(() =>
            {
                if (IsDisposed) return;
                foreach (var c in new List<Control>(_live.Keys)) Measure(c);
                Sync();
            }));
        }

        protected override void OnResize(EventArgs e)
        {
            base.OnResize(e);
            Sync();
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            var paper = PaperBounds;
            var vis = Rectangle.Intersect(paper, Rectangle.Inflate(ClientRectangle, 4, 4));
            if (vis.Width <= 0 || vis.Height <= 0) return;
            var g = e.Graphics;
            g.FillRectangle(Brushes.White, vis);
            using var pen = new Pen(Color.FromArgb(40, 0, 0, 0));
            int right = paper.Right - 1, bottom = paper.Bottom - 1;
            if (paper.Left >= vis.Left) g.DrawLine(pen, paper.Left, vis.Top, paper.Left, vis.Bottom - 1);
            if (right <= vis.Right) g.DrawLine(pen, right, vis.Top, right, vis.Bottom - 1);
            if (paper.Top >= vis.Top) g.DrawLine(pen, paper.Left, paper.Top, right, paper.Top);
            if (bottom <= vis.Bottom) g.DrawLine(pen, paper.Left, bottom, right, bottom);
            PaperPainted?.Invoke(this, e);
        }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            base.OnMouseDown(e);
            if (e.Button == MouseButtons.Left) EmptyClick?.Invoke(e.Location);
        }

        protected override void OnMouseWheel(MouseEventArgs e)
        {
            base.OnMouseWheel(e);
            Wheel(e.Delta, (ModifierKeys & Keys.Shift) != 0);
        }

        private const int WS_VSCROLL = 0x00200000, WS_HSCROLL = 0x00100000;
        private const int WM_HSCROLL = 0x0114, WM_VSCROLL = 0x0115;
        private const int SB_HORZ = 0, SB_VERT = 1;
        private const int SB_LINEUP = 0, SB_LINEDOWN = 1, SB_PAGEUP = 2, SB_PAGEDOWN = 3, SB_THUMBPOSITION = 4, SB_THUMBTRACK = 5, SB_TOP = 6, SB_BOTTOM = 7, SB_ENDSCROLL = 8;
        private const uint SIF_RANGE = 0x1, SIF_PAGE = 0x2, SIF_POS = 0x4, SIF_DISABLENOSCROLL = 0x8, SIF_TRACKPOS = 0x10;
        private const uint SW_SCROLLCHILDREN = 0x1, SW_INVALIDATE = 0x2, SW_ERASE = 0x4;

        [StructLayout(LayoutKind.Sequential)]
        private struct SCROLLINFO
        {
            public uint cbSize, fMask;
            public int nMin, nMax;
            public uint nPage;
            public int nPos, nTrackPos;
        }

        [DllImport("user32.dll")] private static extern int SetScrollInfo(IntPtr hwnd, int bar, ref SCROLLINFO si, bool redraw);
        [DllImport("user32.dll")] [return: MarshalAs(UnmanagedType.Bool)] private static extern bool GetScrollInfo(IntPtr hwnd, int bar, ref SCROLLINFO si);
        [DllImport("user32.dll")] private static extern int ScrollWindowEx(IntPtr hwnd, int dx, int dy, IntPtr scroll, IntPtr clip, IntPtr rgnUpdate, IntPtr rcUpdate, uint flags);
    }
}
