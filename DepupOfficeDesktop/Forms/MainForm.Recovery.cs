using DepupOfficeDesktop.Controls;
using DepupOfficeDesktop.Core;

namespace DepupOfficeDesktop.Forms;

/// <summary>Menawarkan dokumen yang belum sempat disimpan saat aplikasi tertutup tidak normal (lihat <see cref="Recovery"/>).</summary>
public partial class MainForm
{
    private bool _offeringRecovery;

    private void OfferRecovery()
    {
        if (_offeringRecovery || IsDisposed) return;
        _offeringRecovery = true;
        try
        {
            var items = SafeOrphans();
            while (items.Count > 0)
            {
                var pick = AskRecovery(items);
                if (pick == null) return;
                RestoreRecovered(pick);
                items = SafeOrphans();
            }
        }
        finally { _offeringRecovery = false; }
    }

    private static List<Recovery.Entry> SafeOrphans()
    {
        try { return Recovery.Orphans(); }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { return new(); }
    }

    /// <summary>Dialog pilih dokumen. null = Nanti saja, atau semua salinan dihapus.</summary>
    private Recovery.Entry? AskRecovery(List<Recovery.Entry> items)
    {
        bool one = items.Count == 1;
        using var d = new Dlg("Pulihkan dokumen?",
            one ? "Depup Office tertutup sebelum dokumen ini disimpan. Perubahan terakhirnya masih ada di salinan otomatis."
                : $"Depup Office tertutup sebelum {items.Count} dokumen ini disimpan. Perubahan terakhirnya masih ada di salinan otomatis.", 580);
        Recovery.Entry? chosen = null;
        foreach (var e in items.Take(12))
            d.Add(RecoveryRow(d.InnerWidth, e, one ? null : () => { chosen = e; d.Close(); }), 2);
        if (items.Count > 12) d.Label($"dan {items.Count - 12} dokumen lain", false, Theme.MUTED, 0);
        d.Label("Salinan tersimpan terenkripsi di komputer ini dan hanya bisa dibuka dengan akun Windows Anda.", false, Theme.MUTED, 8);
        if (one) d.Action("Pulihkan", true, () => { chosen = items[0]; d.Close(); });
        d.Action("Nanti saja", false, d.Close, Theme.TEXT);
        d.Action(one ? "Hapus salinan" : "Hapus semua", false, () =>
        {
            string what = one ? $"Salinan “{items[0].DisplayName}”" : $"{items.Count} salinan";
            if (Msg.Show(d, $"{what} dihapus permanen. Perubahan yang belum disimpan di dalamnya hilang.", "Hapus salinan pemulihan",
                    MessageBoxButtons.OKCancel, MessageBoxIcon.Warning) != DialogResult.OK) return;
            foreach (var e in items) Recovery.Discard(e.Id);
            d.Close();
        }, Theme.RED);
        d.ShowDialog(this);
        return chosen;
    }

    private Control RecoveryRow(int width, Recovery.Entry e, Action? restore)
    {
        int S(int v) => Theme.S(v);
        var (icon, ink, back) = e.Kind switch
        {
            "xlsx" => ("sheet", Theme.TEAL, Theme.TEAL_BG),
            "pptx" => ("slides", Theme.AMBER, Theme.AMBER_BG),
            "pdf" => ("pdf", Theme.RED, Theme.RED_BG),
            _ => ("doc", Theme.SKY, Theme.SKY_BG),
        };
        var row = new Panel { Width = width, Height = S(64), BackColor = Theme.SURFACE2 };
        row.Paint += (s, ev) =>
        {
            var g = ev.Graphics;
            g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
            // sudut membulat: luar sudut berwarna latar dialog; anak kontrol tetap di atas SURFACE2
            g.Clear(Theme.SURFACE);
            using (var shape = Theme.RoundedRect(new Rectangle(0, 0, row.Width - 1, row.Height - 1), S(14)))
            using (var fill = new SolidBrush(Theme.SURFACE2)) g.FillPath(fill, shape);
            var box = new Rectangle(S(12), (row.Height - S(40)) / 2, S(40), S(40));
            using (var path = Theme.RoundedRect(box, S(10)))
            using (var b = new SolidBrush(back)) g.FillPath(b, path);
            DepupIcons.Draw(g, icon, new RectangleF(box.X + S(9), box.Y + S(9), S(22), S(22)), ink);
        };
        int textLeft = S(64), right = restore != null ? S(128) : S(12);
        var name = new Label
        {
            Text = e.DisplayName, UseMnemonic = false, AutoEllipsis = true, Font = Theme.FontLabel(10f, FontStyle.Bold), ForeColor = Theme.TEXT,
            BackColor = Color.Transparent, Location = new Point(textLeft, S(12)), Size = new Size(width - textLeft - right, S(22))
        };
        string when = e.SavedAtLocal.ToString("d MMM yyyy, HH.mm", new System.Globalization.CultureInfo("id-ID"));
        string where = e.OriginalPath != null ? FriendlyPath(Path.GetDirectoryName(e.OriginalPath) ?? "") : "Dokumen baru, belum pernah disimpan";
        var sub = new Label
        {
            Text = $"Disalin {when} · {where}", UseMnemonic = false, AutoEllipsis = true, Font = Theme.FontBody(9f), ForeColor = Theme.MUTED,
            BackColor = Color.Transparent, Location = new Point(textLeft, S(34)), Size = new Size(width - textLeft - right, S(20))
        };
        row.Controls.Add(name);
        row.Controls.Add(sub);
        if (e.OriginalPath != null) new ToolTip { ShowAlways = true }.SetToolTip(sub, e.OriginalPath);
        if (restore != null)
        {
            var b = Theme.CreateButton("Pulihkan", false, Theme.ACCENT, S(36), S(104));
            b.Location = new Point(width - b.Width - S(12), (row.Height - b.Height) / 2);
            b.Click += (s, ev) => restore();
            row.Controls.Add(b);
        }
        return row;
    }

    private void RestoreRecovered(Recovery.Entry e)
    {
        Form? editor = null;
        try
        {
            if (e.Kind == "pdf") editor = PdfEditorForm.Restore(e, this);
            else if (Recovery.Extract(e) is { } path)
                editor = e.Kind switch
                {
                    "xlsx" => new SheetEditorForm(path, recovered: e),
                    "pptx" => new SlideEditorForm(path, recovered: e),
                    _ => new DocEditorForm(path, recovered: e),
                };
        }
        catch (Exception ex) when (ex is not OutOfMemoryException)
        {
            editor?.Dispose();
            editor = null;
        }
        if (editor == null)
        {
            Recovery.CleanupExtract(e.Id);
            Msg.Show(this, $"Salinan “{e.DisplayName}” rusak dan tidak bisa dipulihkan, jadi dihapus.", "Pulihkan dokumen", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            Recovery.Discard(e.Id);
            return;
        }
        // selama editornya terbuka, salinan ini bukan lagi "dokumen yang belum dipulihkan"
        Recovery.Claim(e.Id);
        editor.Disposed += (_, _) =>
        {
            Recovery.Release(e.Id);
            Recovery.CleanupExtract(e.Id);
        };
        ShowEditor(editor);
    }

    private void ShowRecoverySettings()
    {
        var config = AppStorage.Config;
        using var dialog = new Dlg("Pemulihan otomatis", "Untuk editor Word, Spreadsheet, Presentasi, dan PDF.", 480);
        var on = dialog.Check("Aktifkan pemulihan otomatis", config.AutoRecover);
        dialog.Label("Salinan ditulis kira-kira tiap 30 detik ke folder aplikasi di komputer ini, terenkripsi dengan akun Windows Anda, " +
                     "dan dihapus setelah dokumen disimpan atau ditutup. Berkas asli tidak pernah diubah. Bila Depup Office tertutup " +
                     "tidak normal, dokumen ditawarkan untuk dipulihkan saat aplikasi dibuka lagi.", false, Theme.MUTED, 6);
        int waiting = SafeOrphans().Count;
        if (waiting > 0)
            dialog.SmallButton($"Pulihkan {waiting} dokumen…", () => { dialog.Close(); BeginInvoke(new Action(OfferRecovery)); });
        dialog.Action("Simpan", true, () =>
        {
            config.AutoRecover = on.Checked;
            AppStorage.SaveConfig();
            dialog.Close();
        });
        dialog.Action("Batal", false, dialog.Close, Theme.TEXT);
        dialog.ShowDialog(this);
        RenderCurrentTab(preserveScroll: true);
    }
}
