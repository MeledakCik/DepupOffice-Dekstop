using System.Reflection;
using System.Text;
using System.Windows.Forms;
using DepupOfficeDesktop.Core;
using DepupOfficeDesktop.Core.Office;
using DepupOfficeDesktop.Forms;
using Xunit;

namespace DepupOfficeDesktop.Tests;

/// <summary>
/// Pemulihan otomatis: salinan terenkripsi (tidak ada teks dokumen yang tersimpan polos), hanya ditawarkan setelah proses
/// pemiliknya berhenti, dihapus saat dokumen disimpan atau ditutup normal, dan dokumen hasil pemulihan disimpan kembali
/// ke berkas aslinya.
/// </summary>
[Collection(StorageCollection.Name)]
public sealed class RecoveryTests : IDisposable
{
    private readonly TestStorage _t = new();
    public void Dispose() { Recovery.Self = Real; _t.Dispose(); }

    private static readonly (int, long) Real = Recovery.Self;
    /// <summary>pid Windows selalu kelipatan 4, jadi pid ini tidak pernah dipakai proses mana pun.</summary>
    private static readonly (int, long) Dead = (4_000_001, 123456789);
    private const BindingFlags Any = BindingFlags.Instance | BindingFlags.NonPublic;

    private static T Get<T>(object o, string field) => (T)o.GetType().GetField(field, Any)!.GetValue(o)!;
    private static object? Call(object o, string method, params object?[] args) =>
        o.GetType().GetMethods(Any).First(m => m.Name == method && m.GetParameters().Length == args.Length).Invoke(o, args);

    private static void Sta(Action body)
    {
        Exception? err = null;
        var th = new Thread(() => { try { body(); } catch (Exception ex) { err = ex; } });
        th.SetApartmentState(ApartmentState.STA);
        th.Start(); th.Join();
        if (err is TargetInvocationException { InnerException: { } inner }) err = inner;
        // jejak tumpukan asli dari thread STA tetap terlihat di hasil uji
        if (err != null) System.Runtime.ExceptionServices.ExceptionDispatchInfo.Capture(err).Throw();
    }

    private static T Shown<T>(T f) where T : Form
    {
        f.ShowInTaskbar = false;
        f.StartPosition = FormStartPosition.Manual;
        f.Location = new System.Drawing.Point(-4000, -4000);
        f.Show();
        Application.DoEvents();
        return f;
    }

    /// <summary>Tulis salinan seolah-olah oleh proses yang kemudian mati, lalu tutup jendelanya tanpa membersihkan.</summary>
    private static void Crash(Form f)
    {
        var ar = Get<AutoRecover>(f, "_recover");
        Recovery.Self = Dead;
        try { Assert.True(ar.Flush()); }
        finally { Recovery.Self = Real; }
        f.GetType().GetField("_recover", Any)!.SetValue(f, null);
        f.GetType().GetField("_dirty", Any)!.SetValue(f, false);
        f.Close();
        f.Dispose();
        ar.Dispose();
    }

    [Fact]
    public void SnapshotIsEncryptedAndOfferedOnlyAfterItsProcessEnds()
    {
        var e = new Recovery.Entry { Id = Recovery.NewId(), Kind = "docx", OriginalPath = _t.F("surat.docx"), DisplayName = "surat.docx" };
        Recovery.Write(e, p => File.WriteAllText(p, "RAHASIA isi dokumen"));
        Assert.Empty(Recovery.Orphans());                       // milik proses ini, yang masih berjalan
        Assert.DoesNotContain("RAHASIA", Encoding.UTF8.GetString(File.ReadAllBytes(e.FilePath)));
        Assert.DoesNotContain("surat", Encoding.UTF8.GetString(File.ReadAllBytes(e.FilePath)));
        Assert.Empty(Directory.GetFiles(Recovery.Dir, "*.writing.*"));

        Recovery.Self = Dead;
        Recovery.Write(e, p => File.WriteAllText(p, "RAHASIA isi dokumen v2"));
        Recovery.Self = Real;
        var found = Assert.Single(Recovery.Orphans());
        Assert.Equal("surat.docx", found.DisplayName);
        Assert.Equal(e.OriginalPath, found.OriginalPath);

        string? x = Recovery.Extract(found);
        Assert.NotNull(x);
        Assert.Equal("surat.docx", Path.GetFileName(x));
        Assert.Equal("RAHASIA isi dokumen v2", File.ReadAllText(x!));
        Recovery.CleanupExtract(found.Id);
        Assert.False(File.Exists(x));

        Recovery.Discard(found.Id);
        Assert.Empty(Recovery.Orphans());
    }

    [Fact]
    public void BrokenSnapshotsAreRemovedAndPlainLeftoversCleaned()
    {
        Directory.CreateDirectory(Recovery.Dir);
        File.WriteAllText(Path.Combine(Recovery.Dir, "rusak.rec"), "bukan salinan");
        string leftover = Path.Combine(Recovery.Dir, "abc.writing.docx");
        File.WriteAllText(leftover, "polos");
        File.SetLastWriteTimeUtc(leftover, DateTime.UtcNow.AddHours(-1));
        Assert.Empty(Recovery.Orphans());
        Assert.False(File.Exists(Path.Combine(Recovery.Dir, "rusak.rec")));
        Recovery.CleanupLeftovers();
        Assert.False(File.Exists(leftover));
    }

    [Fact]
    public void SnapshotIsRemovedOnSaveAndNormalCloseButKeptWhenKilledFromTaskManager() => Sta(() =>
    {
        using var form = Shown(new Form());
        bool dirty = true;
        AutoRecover Make() => new(form, "docx", () => dirty, p => File.WriteAllText(p, "isi"), e => e.DisplayName = "a.docx");

        using var a = Make();
        a.Changed();
        Assert.True(a.Flush());
        Assert.True(Recovery.Exists(a.Id));
        a.Saved();
        Assert.False(Recovery.Exists(a.Id));

        using var b = Make();
        b.Changed();
        Assert.True(b.Flush());
        b.Closing(new FormClosingEventArgs(CloseReason.UserClosing, false));
        b.Closed();
        Assert.False(Recovery.Exists(b.Id));           // ditutup normal (pengguna sudah ditanya)

        using var c = Make();
        c.Changed();
        c.Closing(new FormClosingEventArgs(CloseReason.TaskManagerClosing, false));
        c.Closed();
        Assert.True(Recovery.Exists(c.Id));            // ditutup paksa: tetap bisa dipulihkan
        Recovery.Discard(c.Id);

        AppStorage.Config.AutoRecover = false;
        try
        {
            using var d = Make();
            d.Changed();
            d.Closing(new FormClosingEventArgs(CloseReason.TaskManagerClosing, false));
            d.Closed();
            Assert.False(Recovery.Exists(d.Id));        // pemulihan dimatikan di Pengaturan
        }
        finally { AppStorage.Config.AutoRecover = true; }
    });

    [Fact]
    public void WordDocumentIsRecoveredAndSavingAfterSnapshotsKeepsOneCopyOfTheText() => Sta(() =>
    {
        var ed = Shown(new DocEditorForm(null, DocEditorForm.TEMPLATE_SURAT));
        ed.MarkDirty();
        var ar = Get<AutoRecover>(ed, "_recover");
        Assert.True(ar.Flush());                        // salinan berkala tidak boleh mengubah hasil Simpan berikutnya
        string first = _t.F("lamaran.docx");
        Assert.True((bool)Call(ed, "SaveTo", first)!);
        Assert.False(Recovery.Exists(ar.Id));
        ed.MarkDirty();
        Crash(ed);

        var entry = Assert.Single(Recovery.Orphans());
        Assert.Equal("docx", entry.Kind);
        Assert.Equal(first, entry.OriginalPath);
        string? path = Recovery.Extract(entry);
        Assert.NotNull(path);
        var back = Shown(new DocEditorForm(path, recovered: entry));
        Assert.True(Get<bool>(back, "_dirty"));
        Assert.Equal(first, Get<string>(back, "_savePath"));
        Assert.Equal("lamaran.docx", Get<string>(back, "_displayName"));
        Assert.True((bool)Call(back, "Save")!);
        Assert.False(Recovery.Exists(entry.Id));
        back.Close(); back.Dispose();
        Recovery.CleanupExtract(entry.Id);

        var saved = DocxDocument.Open(first)!;
        var texts = saved.AllParas().Select(p => p.Text).ToList();
        Assert.Single(texts, t => t.Contains("Lamaran Pekerjaan"));       // sel nilai "Perihal", tidak tergandakan
        Assert.DoesNotContain(texts, t => t.Contains("001/LAMARAN"));
    });

    [Fact]
    public void WorkbookRecoveryKeepsTargetAndOverwriteWarning() => Sta(() =>
    {
        string src = _t.F("data.xlsx");
        XlsxWriter.WriteBook(src, new List<XlsxWriter.SheetOut> { new("Lembar1", new List<List<string>> { new() { "Nama", "Nilai" }, new() { "Budi", "90" } }) }, 0);
        var ed = Shown(new SheetEditorForm(src));
        var m = Get<List<List<SheetCell>>>(ed, "_matrix");
        m[1][1].ValStr = "95";
        Call(ed, "MarkDirty");
        Get<List<string>>(ed, "_lossy").Add("grafik");     // seolah berkas asli berisi grafik
        Crash(ed);

        var entry = Assert.Single(Recovery.Orphans());
        Assert.Equal(src, entry.OriginalPath);
        Assert.Equal(new[] { "grafik" }, entry.Lossy);
        string path = Recovery.Extract(entry)!;
        var back = Shown(new SheetEditorForm(path, recovered: entry));
        Assert.True(Get<bool>(back, "_dirty"));
        Assert.Equal(src, Get<string>(back, "_savePath"));
        Assert.Equal(src, Get<string>(back, "_sourceFilePath"));
        Assert.Equal(new[] { "grafik" }, Get<List<string>>(back, "_lossy"));
        Assert.Equal("95", Get<List<List<SheetCell>>>(back, "_matrix")[1][1].ValStr);
        back.GetType().GetField("_dirty", Any)!.SetValue(back, false);
        back.Close(); back.Dispose();
        Assert.False(Recovery.Exists(entry.Id));        // ditutup normal tanpa menyimpan: salinan dibuang
        Recovery.CleanupExtract(entry.Id);
    });

    [Fact]
    public void RestoredDocumentOpensInItsOwnWindowAndIsNotOfferedTwice() => Sta(() =>
    {
        string src = _t.Docx("notulen.docx", "Rapat pertama");
        using var main = Shown(new MainForm());
        for (int k = 0; k < 20; k++) { Application.DoEvents(); Thread.Sleep(10); }   // tawaran saat mulai: belum ada salinan

        var ed = Shown(new DocEditorForm(src));
        ed.MarkDirty();
        Crash(ed);
        var entry = Assert.Single(Recovery.Orphans());

        Call(main, "RestoreRecovered", entry);
        var restored = Assert.IsType<DocEditorForm>(Assert.Single(EditorWindows.All));
        Assert.False(restored.Modal);
        Assert.Empty(Recovery.Orphans());                     // sedang dibuka: tidak ditawarkan lagi
        string work = Path.Combine(Recovery.Dir, "open", entry.Id);
        Assert.True(Directory.Exists(work));

        restored.GetType().GetField("_dirty", Any)!.SetValue(restored, false);
        restored.Close();
        Application.DoEvents();
        Assert.False(EditorWindows.Any);
        Assert.False(Directory.Exists(work));                 // salinan polos sementara ikut dibersihkan
        main.Close();
    });

    [Fact]
    public void PdfEditsAreRecoveredAsEditableObjectsAndSavedToTheOriginal() => Sta(() =>
    {
        string src = _t.TextPdf("kontrak.pdf", 2);
        var ed = Shown(new PdfEditorForm(src));
        Assert.True(ed.Ready);
        var objs = Get<List<EditObj>[]>(ed, "_objs");
        using var stamp = new System.Drawing.Bitmap(60, 20);
        using (var g = System.Drawing.Graphics.FromImage(stamp)) g.Clear(System.Drawing.Color.SteelBlue);
        objs[0].Add(new TextObj { Text = "Disetujui Budi", Bold = true, Ink = System.Drawing.Color.Red, SizePx = 30, Bounds = new System.Drawing.RectangleF(40, 60, 300, 50) });
        objs[0].Add(new StrokeObj(new[] { new System.Drawing.PointF(0, 0), new System.Drawing.PointF(0.5f, 1), new System.Drawing.PointF(1, 0) }, System.Drawing.Color.Blue, 4f)
            { Bounds = new System.Drawing.RectangleF(100, 300, 200, 100) });
        objs[1].Add(new RectObj { Kind = 2, Line = System.Drawing.Color.Green, LineW = 5, Bounds = new System.Drawing.RectangleF(30, 30, 200, 80) });
        objs[1].Add(new ImageObj(stamp) { Bounds = new System.Drawing.RectangleF(50, 150, 120, 40) });
        Call(ed, "OnObjectsChanged");
        Crash(ed);

        var entry = Assert.Single(Recovery.Orphans());
        Assert.Equal("pdf", entry.Kind);
        Assert.Equal(src, entry.OriginalPath);
        Assert.Equal("kontrak.pdf", entry.DisplayName);
        Assert.True(Recovery.HasAttachment(entry.Id, PdfEditRecovery.SourceAttachment));
        foreach (var f in Directory.GetFiles(Recovery.Dir))
            Assert.DoesNotContain("Disetujui", Encoding.Latin1.GetString(File.ReadAllBytes(f)));   // salinan & sumber terenkripsi

        var back = PdfEditorForm.Restore(entry, null);
        Assert.NotNull(back);
        Shown(back!);
        Assert.True(Get<bool>(back!, "_dirty"));
        Assert.Equal(src, Get<string>(back!, "_savePath"));         // Ctrl+S tetap menimpa PDF asli, bukan salinan sementara
        var restored = Get<List<EditObj>[]>(back!, "_objs");
        var text = Assert.IsType<TextObj>(restored[0][0]);           // masih objek: bisa digeser dan diubah
        Assert.Equal("Disetujui Budi", text.Text);
        Assert.True(text.Bold);
        Assert.Equal(System.Drawing.Color.Red.ToArgb(), text.Ink.ToArgb());
        Assert.Equal(new System.Drawing.RectangleF(40, 60, 300, 50), text.Bounds);
        Assert.Equal(3, Assert.IsType<StrokeObj>(restored[0][1]).Normalized.Length);
        Assert.Equal(2, Assert.IsType<RectObj>(restored[1][0]).Kind);
        var img = Assert.IsType<ImageObj>(restored[1][1]);
        Assert.Equal(new System.Drawing.Size(60, 20), img.Img.Size);
        Assert.Equal(System.Drawing.Color.SteelBlue.ToArgb(), img.Img.GetPixel(5, 5).ToArgb());

        // Ui.Busy (loop modal terluar di uji, tanpa Application.Run) melepas konteks UI saat selesai; di aplikasi selalu bersarang
        SynchronizationContext.SetSynchronizationContext(new WindowsFormsSynchronizationContext());
        var save = (Task<bool>)Call(back!, "SaveAsync")!;
        var until = DateTime.UtcNow.AddSeconds(60);
        while (!save.IsCompleted && DateTime.UtcNow < until) { Application.DoEvents(); Thread.Sleep(10); }
        Assert.True(save.GetAwaiter().GetResult());
        Assert.False(Recovery.Exists(entry.Id));
        Assert.False(Recovery.HasAttachment(entry.Id, PdfEditRecovery.SourceAttachment));
        back!.Close(); back.Dispose();
        Recovery.CleanupExtract(entry.Id);

        string saved = TestStorage.PdfText(src);
        Assert.Contains("Disetujui Budi", saved);
        Assert.Contains("Halaman 2", saved);
    });

    [Fact]
    public void NewPresentationIsRecoveredAsUnsavedDocument() => Sta(() =>
    {
        var ed = Shown(new SlideEditorForm(template: SlideDeck.TEMPLATE_SCHOOL));
        int slides = Get<SlideDeck>(ed, "_deck").Slides.Count;
        Call(ed, "MarkDirty");
        Crash(ed);

        var entry = Assert.Single(Recovery.Orphans());
        Assert.Null(entry.OriginalPath);
        string path = Recovery.Extract(entry)!;
        var back = Shown(new SlideEditorForm(path, recovered: entry));
        Assert.Null(Get<string?>(back, "_path"));        // Simpan → pilih lokasi, bukan menimpa salinan sementara
        Assert.Equal(slides, Get<SlideDeck>(back, "_deck").Slides.Count);
        Assert.True(Get<bool>(back, "_dirty"));
        Assert.False(Get<SlideDeck>(back, "_deck").Foreign);
        back.GetType().GetField("_dirty", Any)!.SetValue(back, false);
        back.Close(); back.Dispose();
        Recovery.CleanupExtract(entry.Id);
    });
}
