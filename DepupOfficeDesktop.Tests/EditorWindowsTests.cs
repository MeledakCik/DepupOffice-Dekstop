using System.Drawing;
using System.Reflection;
using System.Runtime.ExceptionServices;
using System.Windows.Forms;
using DepupOfficeDesktop.Core;
using DepupOfficeDesktop.Forms;
using Xunit;

namespace DepupOfficeDesktop.Tests;

/// <summary>
/// Editor terbuka di jendela sendiri: jendela utama tetap bisa dipakai, berkas yang sedang disunting tidak dibuka dua kali,
/// menutup jendela utama menutup editor lebih dulu (Batal = semuanya tetap terbuka, Editor PDF selesai menyimpan dulu),
/// dan tema baru menunggu editor terakhir ditutup agar tampilan editor tidak bercampur terang-gelap.
/// </summary>
[Collection(StorageCollection.Name)]
public sealed class EditorWindowsTests : IDisposable
{
    private readonly TestStorage _t = new();
    public void Dispose() => _t.Dispose();
    private const BindingFlags Any = BindingFlags.Instance | BindingFlags.NonPublic;

    private static object? Call(object o, string method, params object?[] args) =>
        o.GetType().GetMethods(Any).First(m => m.Name == method && m.GetParameters().Length == args.Length).Invoke(o, args);

    /// <summary>
    /// Jalankan uji di dalam Application.Run seperti aplikasi sungguhan: dialog modal di dalamnya bersarang, jadi konteks UI
    /// tetap terpasang untuk kelanjutan async (Editor PDF menyimpan di latar sebelum menutup).
    /// </summary>
    private static void RunUi(Func<Task> body)
    {
        Exception? err = null;
        var th = new Thread(() =>
        {
            var ctx = new ApplicationContext();
            async void Go()
            {
                try { await body(); }
                catch (Exception ex) { err = ex; }
                finally
                {
                    foreach (var f in EditorWindows.All) f.Dispose();
                    ctx.ExitThread();
                }
            }
            void Start(object? s, EventArgs e)
            {
                Application.Idle -= Start;
                Go();
            }
            try
            {
                Application.Idle += Start;
                Application.Run(ctx);
            }
            catch (Exception ex) { err ??= ex; }
        });
        th.SetApartmentState(ApartmentState.STA);
        th.Start();
        th.Join();
        if (err is TargetInvocationException { InnerException: { } inner }) err = inner;
        if (err != null) ExceptionDispatchInfo.Capture(err).Throw();
    }

    private static async Task<bool> Until(Func<bool> done, int seconds = 30)
    {
        var until = DateTime.UtcNow.AddSeconds(seconds);
        while (!done() && DateTime.UtcNow < until) await Task.Delay(20);
        return done();
    }

    private static async Task<MainForm> OpenMain()
    {
        Theme.Init();
        Theme.SetMode(Theme.MODE_LIGHT);
        var main = new MainForm { StartPosition = FormStartPosition.Manual, Location = new Point(0, 0), Size = new Size(1280, 860), ShowInTaskbar = false };
        main.Show();
        await Task.Delay(200);
        return main;
    }

    [Fact]
    public void EditorsOpenBesideTheMainWindowAndAFileIsNotEditedTwice() => RunUi(async () =>
    {
        string docx = _t.Docx("surat.docx", "Dengan hormat");
        string csv = _t.F("data.csv");
        File.WriteAllText(csv, "Nama;Jumlah\nKopi;12\n");
        var main = await OpenMain();

        Call(main, "EditDocument", docx);                      // kembali langsung: editornya tidak modal
        var word = Assert.IsType<DocEditorForm>(Assert.Single(EditorWindows.All));
        Assert.True(word.Visible);
        Assert.False(word.Modal);
        Assert.Null(word.Owner);                               // tidak menempel di atas jendela utama, punya tombol taskbar sendiri
        Assert.True(main.CanFocus);

        Call(main, "EditDocument", docx);                      // berkas yang sama: editornya dimajukan
        Assert.Single(EditorWindows.All);
        Call(main, "OpenFromOtherInstance", docx);             // dibuka dari Explorer saat sedang disunting: sama
        Assert.Single(EditorWindows.All);
        Assert.Null(main.GetType().GetField("_activeViewer", Any)!.GetValue(main));

        Call(main, "EditDocument", csv);
        Assert.Equal(2, EditorWindows.All.Count);
        var sheet = Assert.IsType<SheetEditorForm>(EditorWindows.All[1]);
        Assert.NotEqual(word.Location, sheet.Location);        // bertingkat: judul editor pertama tetap terlihat
        Assert.True(Screen.FromControl(sheet).WorkingArea.Contains(sheet.Bounds));

        foreach (var f in EditorWindows.All) f.Close();
        Assert.True(await Until(() => !EditorWindows.Any));
        main.Close();
        Assert.True(main.IsDisposed);
    });

    [Fact]
    public void EditorsCascadeEvenWhenTheyAreAsLargeAsTheScreen()
    {
        var size = new Size(1180, 820);
        var min = new Size(820, 560);

        // layar kecil (runner CI 1024×768, laptop 1366×768): editor pertama memenuhi layar, editor kedua tetap bergeser
        // ke kanan bawah dan muat di layar, jadi judul editor pertama tetap terlihat
        var small = new Rectangle(0, 0, 1024, 768);
        Assert.Equal(small, EditorWindows.Placement(small, small, size, min, 0));
        var second = EditorWindows.Placement(small, small, size, min, 26);
        Assert.Equal(new Point(26, 26), second.Location);
        Assert.True(small.Contains(second), $"keluar layar: {second}");

        // ruang cukup: di tengah jendela asal dengan ukuran aslinya, bergeser ke kanan bawah
        var work = new Rectangle(0, 0, 1920, 1040);
        var host = new Rectangle(360, 140, 1200, 760);
        Assert.Equal(new Rectangle(370, 110, 1180, 820), EditorWindows.Placement(host, work, size, min, 0));
        Assert.Equal(new Rectangle(396, 136, 1180, 820), EditorWindows.Placement(host, work, size, min, 26));

        // jendela asal di pojok kanan bawah: editor pertama menempel di tepi layar, editor kedua tetap bergeser dan
        // dikecilkan sebanyak geserannya
        var corner = new Rectangle(1500, 700, 420, 340);
        Assert.Equal(new Rectangle(740, 220, 1180, 820), EditorWindows.Placement(corner, work, size, min, 0));
        Assert.Equal(new Rectangle(766, 246, 1154, 794), EditorWindows.Placement(corner, work, size, min, 26));

        // layar yang lebih kecil dari ukuran minimum editor: tetap di dalam layar
        var tiny = new Rectangle(0, 0, 800, 600);
        var last = EditorWindows.Placement(tiny, tiny, size, min, 130);
        Assert.True(tiny.Contains(last), $"keluar layar: {last}");
    }

    [Fact]
    public void ClosingTheMainWindowClosesEditorsFirstAndCancelKeepsEverythingOpen() => RunUi(async () =>
    {
        string docx = _t.Docx("laporan.docx", "Isi awal");
        var main = await OpenMain();
        using var robot = new UiRobot();
        Call(main, "EditDocument", docx);
        var editor = Assert.IsType<DocEditorForm>(Assert.Single(EditorWindows.All));
        robot.Ignore(editor);                                  // robot hanya menjawab dialog "Simpan perubahan?"
        editor.MarkDirty();
        bool Closing() => (bool)main.GetType().GetField("_closingEditors", Any)!.GetValue(main)!;

        robot.Script(new UiRobot.OnForm(f => UiRobot.Click(f, "^Batal$"), "batal"));
        main.Close();
        Assert.False(main.IsDisposed);
        Assert.True(await Until(() => robot.Pending == 0 && !Closing()));
        await Task.Delay(150);
        Assert.False(main.IsDisposed);                         // Batal: aplikasi tetap terbuka
        Assert.False(editor.IsDisposed);
        Assert.Contains(robot.Log, l => l.Contains("batal"));

        robot.Script(new UiRobot.OnForm(f => UiRobot.Click(f, "^Jangan simpan$"), "jangan simpan"));
        main.Close();
        Assert.True(await Until(() => main.IsDisposed));
        Assert.True(editor.IsDisposed);
        Assert.False(EditorWindows.Any);
    });

    [Fact]
    public void ClosingTheMainWindowWaitsForThePdfEditorToFinishSaving() => RunUi(async () =>
    {
        string pdf = _t.TextPdf("kontrak.pdf", 2);
        var main = await OpenMain();
        using var robot = new UiRobot();
        Call(main, "OpenPdfEditor", pdf, false);
        var editor = Assert.IsType<PdfEditorForm>(Assert.Single(EditorWindows.All));
        robot.Ignore(editor);
        Call(main, "OpenPdfEditor", pdf, false);               // berkas yang sama: tidak dibuka dua kali
        Assert.Single(EditorWindows.All);
        var objs = (List<EditObj>[])editor.GetType().GetField("_objs", Any)!.GetValue(editor)!;
        objs[0].Add(new TextObj { Text = "Disetujui direksi", SizePx = 30, Bounds = new RectangleF(40, 60, 420, 50) });
        Call(editor, "OnObjectsChanged");

        robot.Script(new UiRobot.OnForm(f => UiRobot.Click(f, "^Simpan$"), "simpan"));
        main.Close();
        Assert.True(await Until(() => main.IsDisposed, 90));   // menutup setelah PDF benar-benar tersimpan
        Assert.True(editor.IsDisposed);
        Assert.Contains("Disetujui direksi", TestStorage.PdfText(pdf));
        Assert.Contains("Halaman 2", TestStorage.PdfText(pdf));
    });

    [Fact]
    public void ThemeChangeWaitsUntilTheLastEditorIsClosed() => RunUi(async () =>
    {
        Theme.Init();
        Theme.SetMode(Theme.MODE_LIGHT);
        int changes = 0;
        void Count() => changes++;
        Theme.Changed += Count;
        try
        {
            var word = new DocEditorForm();
            var sheet = new SheetEditorForm();
            EditorWindows.Show(word, null);
            EditorWindows.Show(sheet, null);
            Assert.False(Theme.SetMode(Theme.MODE_DARK));      // ditunda: editor dibangun dengan palet terang
            Assert.False(Theme.Dark);
            Assert.Equal(Theme.MODE_DARK, Theme.Mode);         // pilihannya tetap tersimpan

            word.Close();
            Assert.True(await Until(() => word.IsDisposed));
            Assert.False(Theme.Dark);                          // masih ada editor lain
            sheet.Close();
            Assert.True(await Until(() => sheet.IsDisposed));
            Assert.True(Theme.Dark);                           // editor terakhir ditutup: tema baru dipakai
            Assert.Equal(1, changes);
        }
        finally
        {
            Theme.Changed -= Count;
            Theme.SetMode(Theme.MODE_LIGHT);
        }
    });

    [Fact]
    public void MainWindowZoomWaitsForEditorsToClose() => RunUi(async () =>
    {
        var main = await OpenMain();
        float before = Theme.Zoom;
        Call(main, "NewWord", DocEditorForm.TEMPLATE_BLANK);
        Assert.Single(EditorWindows.All);
        Call(main, "ChangeZoom", Theme.NextZoom(+1));
        Assert.Equal(before, Theme.Zoom);                      // skala editor tidak berubah di tengah jalan
        foreach (var f in EditorWindows.All) f.Close();
        Assert.True(await Until(() => !EditorWindows.Any));
        main.Close();
    });
}
