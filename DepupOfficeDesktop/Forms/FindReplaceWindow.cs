using System;
using System.Drawing;
using System.Windows.Forms;
using DepupOfficeDesktop.Core;

namespace DepupOfficeDesktop.Forms
{
    /// <summary>
    /// Jendela Cari &amp; ganti yang sama untuk Word dan Spreadsheet: tidak modal, tetap di atas editornya, Esc menutup.
    /// Setiap tombol memanggil editor lalu menampilkan pesan yang dikembalikannya ("" = ketemu, tanpa pesan).
    /// </summary>
    internal sealed class FindReplaceWindow : Form
    {
        private static int S(int v) => Theme.S(v);

        internal readonly TextBox Query, Replacement;
        internal readonly CheckBox MatchCase;
        internal readonly Label Info;
        internal readonly Button Next, ReplaceOne, ReplaceAll;

        /// <param name="findNext">(kata, perbandingan) → pesan.</param>
        /// <param name="replaceOne">(kata, pengganti, perbandingan) → pesan; ganti temuan yang sedang dipilih lalu cari berikutnya.</param>
        /// <param name="replaceAll">(kata, pengganti, perbandingan) → pesan berisi jumlah yang diganti.</param>
        public FindReplaceWindow(Form owner, Func<string, StringComparison, string> findNext,
            Func<string, string, StringComparison, string> replaceOne, Func<string, string, StringComparison, string> replaceAll, string seed = "")
        {
            Text = "Cari & ganti";
            FormBorderStyle = FormBorderStyle.FixedToolWindow;
            StartPosition = FormStartPosition.Manual;
            ShowInTaskbar = false;
            AutoScaleMode = AutoScaleMode.None;
            BackColor = Theme.SURFACE;
            ClientSize = new Size(S(420), S(194));
            Owner = owner;
            Theme.EscapeCloses(this);
            // kanan atas editor; bila editor sebagian keluar layar, jendela ini tetap utuh di layar yang sama
            var at = new Point(owner.Right - Width - S(40), owner.Top + S(140));
            var wa = Screen.FromControl(owner).WorkingArea;
            if (wa.IntersectsWith(owner.Bounds))
                at = new Point(Math.Clamp(at.X, wa.Left, Math.Max(wa.Left, wa.Right - Width)), Math.Clamp(at.Y, wa.Top, Math.Max(wa.Top, wa.Bottom - Height)));
            Location = at;

            Query = new TextBox { Text = seed, PlaceholderText = "Cari…", Location = new Point(S(14), S(14)), Width = S(392), Font = Theme.FontBody(10.5f) };
            Replacement = new TextBox { PlaceholderText = "Ganti dengan…", Location = new Point(S(14), S(52)), Width = S(392), Font = Theme.FontBody(10.5f) };
            MatchCase = new CheckBox { Text = "Huruf besar/kecil sama persis", Location = new Point(S(14), S(88)), AutoSize = true, Font = Theme.FontBody(9.5f) };
            Info = new Label { Location = new Point(S(14), S(116)), Size = new Size(S(392), S(20)), ForeColor = Theme.MUTED, Font = Theme.FontBody(9f), AutoEllipsis = true, UseMnemonic = false };
            Button B(string t, int x, bool primary)
            {
                var b = Theme.CreateButton(t, primary, Theme.ACCENT, S(34), S(124));
                b.Location = new Point(S(x), S(146));
                if (!primary) b.BackColor = Theme.SOFT;
                return b;
            }
            Next = B("Berikutnya", 14, true);
            ReplaceOne = B("Ganti", 148, false);
            ReplaceAll = B("Ganti semua", 282, false);

            StringComparison Cmp() => MatchCase.Checked ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase;
            void Run(Func<string> act)
            {
                if (Query.Text.Length == 0) { Info.Text = "Ketik kata yang dicari"; Query.Focus(); return; }
                Info.Text = act();
            }
            Next.Click += (s, e) => Run(() => findNext(Query.Text, Cmp()));
            ReplaceOne.Click += (s, e) => Run(() => replaceOne(Query.Text, Replacement.Text, Cmp()));
            ReplaceAll.Click += (s, e) => Run(() => replaceAll(Query.Text, Replacement.Text, Cmp()));
            Query.KeyDown += (s, e) => { if (e.KeyCode == Keys.Enter) { e.SuppressKeyPress = true; Next.PerformClick(); } };
            Query.TextChanged += (s, e) => Info.Text = "";
            Controls.AddRange(new Control[] { Query, Replacement, MatchCase, Info, Next, ReplaceOne, ReplaceAll });
            AcceptButton = Next;
        }

        /// <summary>Ctrl+F: kotak Cari; Ctrl+H: kotak Ganti. Isinya terpilih agar langsung bisa diketik ulang.</summary>
        public void FocusField(bool replace)
        {
            var t = replace ? Replacement : Query;
            t.Focus();
            t.SelectAll();
        }
    }
}
