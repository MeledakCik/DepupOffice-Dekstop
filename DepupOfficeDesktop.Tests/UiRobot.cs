using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using System.Windows.Forms;
using DepupOfficeDesktop.Core;

namespace DepupOfficeDesktop.Tests;

/// <summary>
/// "Robot" pengguna untuk uji alur: berjalan di thread UI lewat Timer (tetap berdetak di dalam dialog modal) dan menangani
/// dialog berkas Windows, kotak pesan, dan dialog aplikasi sesuai skenario. Semua yang muncul dicatat di <see cref="Log"/>.
/// Pengaman: dialog cetak Windows selalu dibatalkan; tombol kamera / cetak / hapus tidak pernah diklik otomatis.
/// </summary>
public sealed class UiRobot : IDisposable
{
    public abstract record Step;
    /// <summary>Isi dialog buka/simpan berkas Windows dengan jalur ini (beberapa = pilih banyak).</summary>
    public sealed record Files(params string[] Paths) : Step;
    /// <summary>Kerjakan sesuatu pada dialog aplikasi (mis. isi kolom, klik tombol). Kembalikan false bila dialog belum siap.</summary>
    public sealed record OnForm(Func<Form, bool> Act, string Note = "") : Step;
    /// <summary>Jawab kotak pesan berikutnya: true = Ya/OK, false = Tidak/Batal.</summary>
    public sealed record Answer(bool Yes) : Step;

    private readonly System.Windows.Forms.Timer _timer = new() { Interval = 120 };
    private readonly Queue<Step> _steps = new();
    private readonly Dictionary<IntPtr, DateTime> _handled = new();
    private readonly HashSet<Form> _ignore = new();
    public readonly List<string> Log = new();
    public readonly List<string> Messages = new();
    public readonly List<string> Shell = new();
    public readonly List<string> Toasts = new();
    private static readonly Regex Dangerous = new(@"kamera|camera|cetak|print|hapus|delete|explorer|brankas", RegexOptions.IgnoreCase);

    public UiRobot()
    {
        _timer.Tick += (s, e) => Tick();
        _timer.Start();
        ShellOpen.Override = t => { lock (Shell) Shell.Add(t); };
        Theme.ToastObserver = m => { lock (Shell) Toasts.Add(m); };
    }

    public void Ignore(Form f) => _ignore.Add(f);
    public void Script(params Step[] steps) { _steps.Clear(); foreach (var s in steps) _steps.Enqueue(s); }
    public int Pending => _steps.Count;
    public void Reset() { Log.Clear(); Messages.Clear(); lock (Shell) { Shell.Clear(); Toasts.Clear(); } _steps.Clear(); _handled.Clear(); }

    /// <summary>Kotak pesan yang berbunyi seperti galat.</summary>
    public IEnumerable<string> ErrorMessages => Messages.Where(m => Regex.IsMatch(m, @"gagal|tidak dapat|tidak bisa|error|kesalahan|exception|rusak|ditolak|salah", RegexOptions.IgnoreCase));

    private void Tick()
    {
        _timer.Stop();
        try
        {
            var h = TopNativeDialog();
            if (h != IntPtr.Zero) { HandleNative(h); return; }
            var form = Application.OpenForms.Cast<Form>().LastOrDefault(f => f.Visible && f.Modal && !_ignore.Contains(f) && !f.IsDisposed)
                // editor terbuka di jendela sendiri (tidak modal): diperlakukan seperti dialog, ditutup bila tidak ada skenario
                ?? DepupOfficeDesktop.Forms.EditorWindows.All.LastOrDefault(f => f.Visible && f.Enabled && !_ignore.Contains(f));
            if (form != null) HandleForm(form);
        }
        catch (Exception ex) { Log.Add("robot: " + ex.Message); }
        finally { _timer.Start(); }
    }

    private bool Fresh(IntPtr h, double seconds = 1.2)
    {
        if (_handled.TryGetValue(h, out var t) && (DateTime.Now - t).TotalSeconds < seconds) return false;
        _handled[h] = DateTime.Now;
        return true;
    }

    // ---------------------------------------------------------------- dialog Windows (#32770)

    private IntPtr TopNativeDialog()
    {
        IntPtr found = IntPtr.Zero;
        EnumThreadWindows(GetCurrentThreadId(), (h, _) =>
        {
            // abaikan jendela titipan pihak ketiga berukuran 0×0 (mis. overlay driver AMD/NVIDIA)
            if (IsWindowVisible(h) && ClassOf(h) == "#32770" && IsWindowEnabled(h) && IsRealDialog(h)) { found = h; return false; }
            return true;
        }, IntPtr.Zero);
        return found;
    }

    /// <summary>Dialog Windows sungguhan punya tombol / panel berkas; jendela titipan driver (overlay AMD dll.) tidak.</summary>
    private static bool IsRealDialog(IntPtr h)
    {
        if (!GetWindowRect(h, out var r) || r.Right - r.Left < 40 || r.Bottom - r.Top < 40) return false;
        bool control = false, foreign = false;
        EnumChildWindows(h, (c, _) =>
        {
            string cls = ClassOf(c);
            if (cls.StartsWith("AMDDVR", StringComparison.OrdinalIgnoreCase)) { foreign = true; return false; }
            if (cls is "Button" or "DirectUIHWND" or "ComboBoxEx32") control = true;
            return true;
        }, IntPtr.Zero);
        return control && !foreign;
    }

    private void HandleNative(IntPtr h)
    {
        if (!Fresh(h)) return;
        string title = TextOf(h);
        IntPtr nameCombo = GetDlgItem(h, 0x47C);
        if (nameCombo != IntPtr.Zero)
        {
            // dialog buka / simpan berkas
            if (_steps.TryPeek(out var s) && s is Files f)
            {
                _steps.Dequeue();
                IntPtr edit = FindWindowEx(nameCombo, IntPtr.Zero, "Edit", null);
                if (edit == IntPtr.Zero) edit = FindWindowEx(FindWindowEx(nameCombo, IntPtr.Zero, "ComboBox", null), IntPtr.Zero, "Edit", null);
                string text = f.Paths.Length == 1 ? f.Paths[0] : string.Join(" ", f.Paths.Select(p => $"\"{p}\""));
                SendMessage(edit, WM_SETTEXT, IntPtr.Zero, text);
                Log.Add($"berkas «{title}» ← {string.Join(", ", f.Paths.Select(Path.GetFileName))}");
                PostMessage(h, WM_COMMAND, (IntPtr)1, IntPtr.Zero);
            }
            else
            {
                Log.Add($"dialog berkas tak terduga «{title}» → batal");
                PostMessage(h, WM_COMMAND, (IntPtr)2, IntPtr.Zero);
            }
            return;
        }
        string body = TextOf(GetDlgItem(h, 0xFFFF));
        bool isMessage = body.Length > 0 && GetDlgItem(h, 0xFFFF) != IntPtr.Zero && !Regex.IsMatch(title, "cetak|print", RegexOptions.IgnoreCase);
        if (!isMessage)
        {
            GetWindowRect(h, out var rc);
            var kids = new List<string>();
            EnumChildWindows(h, (c, _) => { if (kids.Count < 6) kids.Add(ClassOf(c) + ":" + TextOf(c)); return true; }, IntPtr.Zero);
            Log.Add($"dialog Windows «{title}» [{rc.Right - rc.Left}x{rc.Bottom - rc.Top}] {string.Join(" | ", kids)} owner={ClassOf(GetWindow(h, 4))} → batal");
            PostMessage(h, WM_COMMAND, (IntPtr)2, IntPtr.Zero);
            return;
        }
        bool yes = false;
        if (_steps.TryPeek(out var st) && st is Answer a) { _steps.Dequeue(); yes = a.Yes; }
        Messages.Add($"{title}: {body}");
        Log.Add($"pesan «{title}»: {body.Replace("\n", " ")} → {(yes ? "Ya" : "Tidak/OK")}");
        int id = yes ? (GetDlgItem(h, 6) != IntPtr.Zero ? 6 : 1) : (GetDlgItem(h, 7) != IntPtr.Zero ? 7 : GetDlgItem(h, 2) != IntPtr.Zero ? 2 : 1);
        PostMessage(h, WM_COMMAND, (IntPtr)id, IntPtr.Zero);
    }

    // ---------------------------------------------------------------- dialog aplikasi

    public static IEnumerable<Control> All(Control root)
    {
        foreach (Control c in root.Controls)
        {
            yield return c;
            foreach (var d in All(c)) yield return d;
        }
    }

    /// <summary>Klik tombol yang teksnya cocok (pola regex).</summary>
    public static bool Click(Form f, string pattern)
    {
        var b = All(f).OfType<ButtonBase>().FirstOrDefault(x => x.Visible && x.Enabled && Regex.IsMatch(x.Text, pattern, RegexOptions.IgnoreCase));
        if (b == null) return false;
        Press(b);
        return true;
    }

    /// <summary>
    /// Tekan tombol SETELAH detak robot selesai: tombol yang membuka dialog modal lain (pilih berkas, konfirmasi)
    /// tidak boleh berjalan di dalam detak, karena robot harus tetap bisa menangani dialog itu.
    /// </summary>
    public static void Press(ButtonBase b) => b.BeginInvoke(new Action(() =>
    {
        if (b.IsDisposed || !b.Visible || !b.Enabled) return;
        if (b is Button btn) btn.PerformClick();
        else b.GetType().GetMethod("OnClick", System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic)!.Invoke(b, new object[] { EventArgs.Empty });
    }));

    /// <summary>Isi kotak teks ke-<paramref name="index"/> (urutan dalam dialog).</summary>
    public static bool Type(Form f, int index, string text)
    {
        var boxes = All(f).OfType<TextBoxBase>().Where(t => t.Visible && t.Enabled && !t.ReadOnly).ToList();
        if (index >= boxes.Count) return false;
        boxes[index].Text = text;
        return true;
    }

    private static Button? Primary(Form f)
    {
        if (f.AcceptButton is Button ab && ab.Visible && ab.Enabled && !Dangerous.IsMatch(ab.Text)) return ab;
        return All(f).OfType<Button>().FirstOrDefault(b => b.Visible && b.Enabled && !Dangerous.IsMatch(b.Text)
            && b.BackColor.GetSaturation() > 0.45f && b.BackColor.GetBrightness() is > 0.2f and < 0.75f);
    }

    private void HandleForm(Form f)
    {
        // kotak proses (Ui.Busy): biarkan sampai selesai
        if (!All(f).OfType<ButtonBase>().Any() && All(f).OfType<ProgressBar>().Any()) return;
        if (!Fresh(f.Handle, 0.8)) return;
        if (f is DepupOfficeDesktop.Forms.MessageDlg md)
        {
            // kotak pesan bergaya Depup (pengganti MessageBox): dicatat & dijawab seperti kotak pesan Windows
            bool yes = false;
            if (_steps.TryPeek(out var st) && st is Answer a) { _steps.Dequeue(); yes = a.Yes; }
            Messages.Add($"{md.Caption}: {md.Body}");
            Log.Add($"pesan «{md.Caption}»: {md.Body.Replace("\n", " ")} → {(yes ? "Ya" : "Tidak/OK")}");
            md.Answer(yes);
            return;
        }
        if (_steps.TryPeek(out var s) && s is OnForm on)
        {
            if (on.Act(f)) { _steps.Dequeue(); Log.Add($"dialog «{f.Text}»: {on.Note}"); }
            return;
        }
        // tanpa skenario: dialog hasil / info ditutup; dialog tanpa tombol (slideshow, pratinjau) juga ditutup
        Log.Add($"dialog «{f.Text}» ({f.GetType().Name}) → tutup");
        f.DialogResult = DialogResult.Cancel;
        f.Close();
    }

    /// <summary>Jalankan aksi lalu tunggu sampai semua dialog dan jendela editor tertutup (maks. <paramref name="seconds"/> detik).</summary>
    public void Run(Action action, int seconds = 90)
    {
        var start = DateTime.Now;
        action();
        // aksi modal sudah kembali di sini; tunggu sisa dialog non-modal / proses latar
        while ((DateTime.Now - start).TotalSeconds < seconds && (TopNativeDialog() != IntPtr.Zero
            || Application.OpenForms.Cast<Form>().Any(x => x.Visible && x.Modal && !_ignore.Contains(x))
            || DepupOfficeDesktop.Forms.EditorWindows.All.Any(x => !_ignore.Contains(x))))
        {
            Application.DoEvents();
            Thread.Sleep(30);
        }
    }

    public void Dispose()
    {
        _timer.Stop();
        _timer.Dispose();
        ShellOpen.Override = null;
        Theme.ToastObserver = null;
    }

    // ---------------------------------------------------------------- Win32

    private const int WM_SETTEXT = 0x000C, WM_COMMAND = 0x0111, WM_GETTEXT = 0x000D, WM_GETTEXTLENGTH = 0x000E;
    private delegate bool EnumProc(IntPtr h, IntPtr l);
    [DllImport("user32.dll")] private static extern bool EnumThreadWindows(uint threadId, EnumProc proc, IntPtr l);
    [DllImport("kernel32.dll")] private static extern uint GetCurrentThreadId();
    [DllImport("user32.dll")] private static extern bool IsWindowVisible(IntPtr h);
    [DllImport("user32.dll")] private static extern bool IsWindowEnabled(IntPtr h);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] private static extern int GetClassName(IntPtr h, StringBuilder sb, int n);
    [DllImport("user32.dll")] private static extern IntPtr GetDlgItem(IntPtr h, int id);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] private static extern IntPtr FindWindowEx(IntPtr parent, IntPtr after, string cls, string? title);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] private static extern IntPtr SendMessage(IntPtr h, int msg, IntPtr w, string l);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] private static extern IntPtr SendMessage(IntPtr h, int msg, IntPtr w, StringBuilder l);
    [DllImport("user32.dll")] private static extern IntPtr SendMessage(IntPtr h, int msg, IntPtr w, IntPtr l);
    [DllImport("user32.dll")] private static extern bool PostMessage(IntPtr h, int msg, IntPtr w, IntPtr l);

    [StructLayout(LayoutKind.Sequential)] private struct RECT { public int Left, Top, Right, Bottom; }
    [DllImport("user32.dll")] private static extern bool GetWindowRect(IntPtr h, out RECT r);
    [DllImport("user32.dll")] private static extern bool EnumChildWindows(IntPtr h, EnumProc proc, IntPtr l);
    [DllImport("user32.dll")] private static extern IntPtr GetWindow(IntPtr h, int cmd);

    private static string ClassOf(IntPtr h) { var sb = new StringBuilder(64); GetClassName(h, sb, sb.Capacity); return sb.ToString(); }
    private static string TextOf(IntPtr h)
    {
        if (h == IntPtr.Zero) return "";
        int n = (int)SendMessage(h, WM_GETTEXTLENGTH, IntPtr.Zero, IntPtr.Zero);
        var sb = new StringBuilder(n + 1);
        SendMessage(h, WM_GETTEXT, (IntPtr)sb.Capacity, sb);
        return sb.ToString();
    }
}
