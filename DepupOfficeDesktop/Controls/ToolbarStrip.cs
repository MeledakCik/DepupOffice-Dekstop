using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;
using DepupOfficeDesktop.Core;

namespace DepupOfficeDesktop.Controls
{
    /// <summary>
    /// Bilah alat satu baris untuk Reader dan Editor PDF. <see cref="Lead"/> (mis. tombol kembali) di kiri,
    /// <see cref="Title"/> mengisi sisa ruang dan menyusut lebih dulu, item lain rata kanan. Bila tempat tetap kurang,
    /// item berprioritas terendah disembunyikan; yang punya teks menu tersedia lewat <see cref="Overflow"/>
    /// untuk menu "Lainnya". Visibilitas item diatur lewat <see cref="Item.Shown"/>, bukan <see cref="Control.Visible"/>.
    /// </summary>
    public sealed class ToolbarStrip : Panel
    {
        /// <summary>Prioritas item yang tidak pernah disembunyikan (mis. tombol Lainnya, tombol Edit).</summary>
        public const int Pinned = 1000;

        public sealed class Item
        {
            internal ToolbarStrip Owner = null!;
            private bool _shown = true;
            public Control Control { get; internal set; } = null!;
            public int Priority { get; internal set; }
            public bool SeparatorBefore { get; internal set; }
            /// <summary>Teks di menu Lainnya saat item tidak muat (null = cukup disembunyikan).</summary>
            public string? MenuText { get; set; }
            public string? MenuIcon { get; set; }
            public Action? MenuAction { get; set; }
            internal bool Fits = true;

            /// <summary>Item dipakai untuk dokumen ini (false = tidak pernah tampil, juga tidak di menu).</summary>
            public bool Shown
            {
                get => _shown;
                set { if (_shown == value) return; _shown = value; Owner.PerformLayout(); }
            }

            /// <summary>Item sedang tampil di bilah (dipakai, muat, dan aktif).</summary>
            public bool OnBar => _shown && Fits;
        }

        private static int S(int v) => Theme.S(v);
        private readonly List<Item> _items = new();
        private readonly List<int> _separators = new();
        private Control? _lead, _title;
        private bool _layingOut;

        public int TitleMinWidth { get; set; } = S(190);

        public ToolbarStrip()
        {
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw | ControlStyles.UserPaint, true);
            Dock = DockStyle.Top;
            Height = S(58);
            BackColor = Theme.SURFACE;
            AccessibleRole = AccessibleRole.ToolBar;
        }

        public Control? Lead { get => _lead; set { Swap(ref _lead, value); } }
        public Control? Title { get => _title; set { Swap(ref _title, value); } }

        private void Swap(ref Control? slot, Control? value)
        {
            if (slot != null) Controls.Remove(slot);
            slot = value;
            if (value != null) Controls.Add(value);
            PerformLayout();
        }

        public Item Add(Control control, int priority = 50, bool separatorBefore = false, string? menuText = null, string? menuIcon = null, Action? menuAction = null)
        {
            var it = new Item
            {
                Owner = this, Control = control, Priority = priority, SeparatorBefore = separatorBefore,
                MenuText = menuText, MenuIcon = menuIcon, MenuAction = menuAction
            };
            _items.Add(it);
            Controls.Add(control);
            control.SizeChanged += (s, e) => { if (!_layingOut) PerformLayout(); };
            PerformLayout();
            return it;
        }

        /// <summary>Item yang dipakai tetapi tidak muat di bilah, urut seperti di bilah (untuk menu Lainnya).</summary>
        public IEnumerable<Item> Overflow => _items.Where(i => i.Shown && !i.Fits && i.MenuText != null && i.MenuAction != null && i.Control.Enabled);

        private int Span(List<Item> list, int gap, int sepW)
        {
            int w = 0;
            for (int k = 0; k < list.Count; k++)
            {
                if (k > 0) w += gap + (list[k].SeparatorBefore ? sepW : 0);
                w += list[k].Control.Width;
            }
            return w;
        }

        protected override void OnLayout(LayoutEventArgs levent)
        {
            base.OnLayout(levent);
            if (_layingOut || ClientSize.Width <= 0) return;
            _layingOut = true;
            try
            {
                int h = ClientSize.Height - 1, pad = S(10), gap = S(4), sepW = S(15);
                int x = pad;
                if (_lead != null)
                {
                    _lead.Location = new Point(x, (h - _lead.Height) / 2);
                    x = _lead.Right + S(6);
                }
                var wanted = _items.Where(i => i.Shown).ToList();
                foreach (var i in _items) i.Fits = true;
                int right = ClientSize.Width - pad;
                while (true)
                {
                    var fit = wanted.Where(i => i.Fits).ToList();
                    int span = Span(fit, gap, sepW);
                    if (right - span - S(12) - x >= TitleMinWidth) break;
                    // sembunyikan prioritas terendah; bila sama, yang paling kanan dulu
                    var drop = fit.Where(i => i.Priority < Pinned).OrderBy(i => i.Priority).ThenByDescending(i => wanted.IndexOf(i)).FirstOrDefault();
                    if (drop == null) break;
                    drop.Fits = false;
                }
                var onBar = wanted.Where(i => i.Fits).ToList();
                int total = Span(onBar, gap, sepW);
                int cx = right - total;
                _separators.Clear();
                for (int k = 0; k < onBar.Count; k++)
                {
                    var c = onBar[k].Control;
                    if (k > 0)
                    {
                        cx += gap;
                        if (onBar[k].SeparatorBefore) { _separators.Add(cx + sepW / 2 - gap / 2); cx += sepW; }
                    }
                    c.Location = new Point(cx, (h - c.Height) / 2);
                    cx += c.Width;
                }
                foreach (var i in _items) i.Control.Visible = i.Shown && i.Fits;
                if (_title != null)
                {
                    _title.Location = new Point(x, (h - _title.Height) / 2);
                    _title.Width = Math.Max(S(40), right - total - S(12) - x);
                }
                Invalidate();
            }
            finally { _layingOut = false; }
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            using var p = new Pen(Theme.LINE);
            e.Graphics.DrawLine(p, 0, Height - 1, Width, Height - 1);
            int sh = S(24), top = (Height - 1 - sh) / 2;
            foreach (int sx in _separators) e.Graphics.DrawLine(p, sx, top, sx, top + sh);
        }

        /// <summary>
        /// Deretan kontrol yang selalu tampil bersama (mis. ‹ [3] / 12 ›). Lebarnya mengikuti isinya.
        /// </summary>
        public static Panel Group(params Control[] parts)
        {
            var p = new Panel { BackColor = Color.Transparent, Height = parts.Max(c => c.Height) };
            bool busy = false;
            void Relayout()
            {
                if (busy) return;
                busy = true;
                int x = 0;
                foreach (var c in parts)
                {
                    c.Location = new Point(x, (p.Height - c.Height) / 2);
                    x += c.Width;
                }
                p.Width = x;
                busy = false;
            }
            p.Controls.AddRange(parts);
            foreach (var c in parts) c.SizeChanged += (s, e) => Relayout();
            Relayout();
            return p;
        }
    }
}
