using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using DepupOfficeDesktop.Core;

namespace DepupOfficeDesktop.Forms
{
    /// <summary>Editor dokumen yang dibuka sebagai jendela sendiri (lihat <see cref="EditorWindows"/>).</summary>
    internal interface IEditorWindow
    {
        /// <summary>Berkas yang sedang disunting: tujuan Simpan, atau berkas yang dibuka. null = dokumen baru yang belum disimpan.</summary>
        string? DocumentPath { get; }

        /// <summary>Sedang menyimpan sebelum menutup (Editor PDF menyimpan di latar): jendela belum tertutup, tetapi juga belum batal.</summary>
        bool ClosingInProgress => false;

        /// <summary>Dokumen tersimpan ke berkas ini.</summary>
        event Action<string>? DocumentSaved;

        /// <summary>Tulis salinan pemulihan sekarang (aplikasi tertutup sebelum editor sempat ditutup).</summary>
        void FlushRecovery();
    }

    /// <summary>
    /// Editor Word, Spreadsheet, Presentasi, dan PDF terbuka sebagai jendela sendiri, seperti Office: jendela utama tetap bisa
    /// dipakai, beberapa dokumen bisa disunting bersamaan, dan tiap editor punya tombol sendiri di taskbar. Membuka lagi berkas
    /// yang sedang disunting memajukan editornya. Menutup jendela utama menutup semua editor lebih dulu.
    /// </summary>
    internal static class EditorWindows
    {
        private sealed record Slot(Form Editor, Form? Host, Thread Thread);
        private static readonly List<Slot> Slots = new();

        /// <summary>Editor yang jendelanya masih ada (thread UI uji yang sudah selesai tidak dihitung).</summary>
        private static bool Alive(Slot s) => !s.Editor.IsDisposed && s.Thread.IsAlive;

        /// <summary>Editor yang sedang terbuka, dari yang paling lama.</summary>
        public static IReadOnlyList<Form> All
        {
            get { lock (Slots) return Slots.Where(Alive).Select(s => s.Editor).ToList(); }
        }

        public static bool Any
        {
            get { lock (Slots) return Slots.Any(Alive); }
        }

        /// <summary>Jendela tempat editor ini dibuka (jendela utama); null = bukan editor dari sini.</summary>
        public static Form? HostOf(Form editor)
        {
            lock (Slots) return Slots.FirstOrDefault(s => ReferenceEquals(s.Editor, editor))?.Host is { IsDisposed: false } h ? h : null;
        }

        /// <summary>
        /// Tampilkan editor di jendela sendiri, di depan <paramref name="host"/>. <paramref name="changed"/> dipanggil setiap
        /// dokumen tersimpan dan setelah editor ditutup (jendela utama menyegarkan daftar berkasnya).
        /// </summary>
        public static void Show(Form editor, Form? host, Action? changed = null)
        {
            var slot = new Slot(editor, host, Thread.CurrentThread);
            lock (Slots)
            {
                Slots.RemoveAll(s => !Alive(s));
                Slots.Add(slot);
            }
            if (editor is IEditorWindow w && changed != null) w.DocumentSaved += _ => changed();
            editor.FormClosed += (_, _) =>
            {
                lock (Slots) Slots.Remove(slot);
                changed?.Invoke();
                Theme.ApplyPendingMode();   // tema yang dipilih selama editor terbuka
            };
            Place(editor, host);
            try
            {
                editor.Show();
            }
            catch
            {
                lock (Slots) Slots.Remove(slot);
                editor.Dispose();
                throw;
            }
            if (!editor.IsDisposed && editor.Visible) editor.Activate();
        }

        /// <summary>Di tengah jendela asal, bergeser sedikit untuk tiap editor yang sudah terbuka, dan tetap di dalam layar.</summary>
        private static void Place(Form editor, Form? host)
        {
            Rectangle anchor = host is { IsDisposed: false, Visible: true } h && h.WindowState != FormWindowState.Minimized
                ? h.Bounds
                : Screen.FromPoint(Cursor.Position).WorkingArea;
            var work = Screen.FromRectangle(anchor).WorkingArea;
            int others;
            lock (Slots) others = Slots.Count(s => Alive(s) && !ReferenceEquals(s.Editor, editor));
            editor.StartPosition = FormStartPosition.Manual;
            editor.Bounds = Placement(anchor, work, editor.Size, editor.MinimumSize, Theme.S(26) * (others % 6));
        }

        /// <summary>
        /// Letak editor: di tengah <paramref name="anchor"/> dan di dalam <paramref name="work"/>, lalu bergeser
        /// <paramref name="step"/> ke kanan bawah agar judul editor sebelumnya tetap terlihat. Bila tak ada ruang untuk bergeser
        /// (editor selebar atau setinggi layar, atau jendela asal di pojok kanan bawah), editornya dikecilkan sebanyak
        /// geserannya, tetapi tidak lebih kecil dari ukuran minimumnya.
        /// </summary>
        internal static Rectangle Placement(Rectangle anchor, Rectangle work, Size size, Size min, int step)
        {
            int width = Math.Min(size.Width, work.Width), height = Math.Min(size.Height, work.Height);
            int x = Math.Clamp(anchor.Left + (anchor.Width - width) / 2, work.Left, work.Right - width) + step;
            int y = Math.Clamp(anchor.Top + (anchor.Height - height) / 2, work.Top, work.Bottom - height) + step;
            width = Math.Max(Math.Min(width, work.Right - x), Math.Min(min.Width, work.Width));
            height = Math.Max(Math.Min(height, work.Bottom - y), Math.Min(min.Height, work.Height));
            return new Rectangle(Math.Min(x, work.Right - width), Math.Min(y, work.Bottom - height), width, height);
        }

        /// <summary>Editor yang sedang menyunting berkas <paramref name="path"/>; null = tidak ada.</summary>
        public static Form? Find(string? path)
        {
            if (Full(path) is not { } full) return null;
            return All.FirstOrDefault(f => f.Visible && f is IEditorWindow w && Full(w.DocumentPath) is { } p
                && string.Equals(p, full, StringComparison.OrdinalIgnoreCase));
        }

        /// <summary>Majukan editor yang sedang menyunting <paramref name="path"/>. false = belum ada (buka editor baru).</summary>
        public static bool Activate(string? path)
        {
            if (Find(path) is not { } editor) return false;
            Bring(editor);
            return true;
        }

        public static void Bring(Form f)
        {
            if (f.IsDisposed) return;
            if (f.WindowState == FormWindowState.Minimized) f.WindowState = FormWindowState.Normal;
            f.Activate();
        }

        /// <summary>
        /// Tutup semua editor satu per satu; masing-masing menawarkan simpan bila ada perubahan. false = salah satunya tidak
        /// jadi ditutup (pengguna memilih Batal, atau penyimpanan gagal); editor itu tetap terbuka di depan.
        /// </summary>
        public static async Task<bool> CloseAllAsync()
        {
            foreach (var editor in All)
            {
                if (editor.IsDisposed) continue;
                Bring(editor);
                editor.Close();
                // Editor PDF menyimpan di latar dulu, baru menutup dirinya
                while (!editor.IsDisposed && editor is IEditorWindow { ClosingInProgress: true })
                    await Task.Delay(50);
                if (!editor.IsDisposed) return false;
            }
            return !Any;
        }

        /// <summary>Jendela utama tertutup tanpa sempat menutup editor (Windows dimatikan, ditutup paksa): tulis salinan pemulihan.</summary>
        public static void FlushRecovery()
        {
            foreach (var f in All)
                if (f is IEditorWindow w)
                    try { w.FlushRecovery(); }
                    catch (Exception ex) when (ex is not OutOfMemoryException) { }
        }

        private static string? Full(string? path)
        {
            if (string.IsNullOrWhiteSpace(path)) return null;
            try { return Path.GetFullPath(path); }
            catch (Exception ex) when (ex is ArgumentException or NotSupportedException or PathTooLongException) { return null; }
        }
    }
}
