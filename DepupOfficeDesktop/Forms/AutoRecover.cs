using System;
using System.IO;
using System.Windows.Forms;
using DepupOfficeDesktop.Controls;
using DepupOfficeDesktop.Core;

namespace DepupOfficeDesktop.Forms
{
    /// <summary>
    /// Simpan otomatis untuk pemulihan, dipakai editor Word, Spreadsheet, Presentasi, dan PDF. Bukan menimpa berkas asli:
    /// selama ada perubahan yang belum disimpan, salinan terenkripsi ditulis ke folder pemulihan (<see cref="Recovery"/>)
    /// setelah pengguna berhenti mengetik sebentar, paling sering tiap 30 detik dan paling lambat 2 menit setelah
    /// perubahan. Salinan dihapus saat dokumen disimpan atau ditutup dengan benar.
    /// </summary>
    internal sealed class AutoRecover : IDisposable
    {
        internal static TimeSpan MinInterval = TimeSpan.FromSeconds(30);
        internal static TimeSpan IdleDelay = TimeSpan.FromSeconds(2);
        internal static TimeSpan MaxDelay = TimeSpan.FromMinutes(2);

        private readonly Form _owner;
        private readonly Recovery.Entry _entry;
        private readonly Action<string> _write;
        private readonly Func<bool> _isDirty;
        private readonly Action<Recovery.Entry> _describe;
        private readonly System.Windows.Forms.Timer _timer = new() { Interval = 2000 };
        private int _gen, _writtenGen;
        private DateTime _lastChange, _firstPending, _lastWrite = DateTime.MinValue;
        private bool _hasSnapshot, _keepOnClose;
        private int _failures;

        /// <param name="kind">docx, xlsx, pptx, atau pdf.</param>
        /// <param name="write">Tulis dokumen apa adanya ke jalur yang diberikan, tanpa mengubah keadaan editor.</param>
        /// <param name="describe">Isi data salinan: berkas asli, nama tampilan, dsb.</param>
        /// <param name="resume">Salinan yang sedang dipulihkan: dipakai ulang, jadi tetap ada bila aplikasi tertutup lagi.</param>
        public AutoRecover(Form owner, string kind, Func<bool> isDirty, Action<string> write, Action<Recovery.Entry> describe, Recovery.Entry? resume = null)
        {
            _owner = owner; _write = write; _isDirty = isDirty; _describe = describe;
            _entry = resume ?? new Recovery.Entry { Id = Recovery.NewId(), Kind = kind };
            _hasSnapshot = resume != null;
            _timer.Tick += (s, e) => Tick();
            if (AppStorage.Config.AutoRecover) _timer.Start();
        }

        internal string Id => _entry.Id;
        internal bool HasSnapshot => _hasSnapshot;

        /// <summary>Isi dokumen berubah.</summary>
        public void Changed()
        {
            var now = DateTime.UtcNow;
            if (_gen == _writtenGen) _firstPending = now;
            _gen++;
            _lastChange = now;
        }

        /// <summary>Dokumen tersimpan ke berkasnya: salinan tidak diperlukan lagi.</summary>
        public void Saved()
        {
            _writtenGen = _gen;
            Discard();
        }

        private void Tick()
        {
            if (_gen == _writtenGen || _failures >= 3 || !_isDirty()) return;
            // jangan menulis saat dialog modal terbuka di atas editor (mis. sedang menyimpan) atau jendela sedang ditutup
            if (!_owner.IsHandleCreated || _owner.IsDisposed || !_owner.CanFocus) return;
            var now = DateTime.UtcNow;
            if (now - _lastWrite < MinInterval) return;
            bool idle = now - _lastChange >= IdleDelay;
            if (!idle && now - _firstPending < MaxDelay) return;
            Flush();
        }

        /// <summary>Tulis salinan sekarang bila ada perubahan yang belum tertulis. true = salinan terbaru ada.</summary>
        public bool Flush()
        {
            if (_gen == _writtenGen && _hasSnapshot) return true;
            if (!_isDirty()) return false;
            int gen = _gen;
            try
            {
                _describe(_entry);
                Recovery.Write(_entry, _write);
                _writtenGen = gen;
                _hasSnapshot = true;
                _failures = 0;
                return true;
            }
            catch (Exception ex) when (ex is not OutOfMemoryException)
            {
                // disk penuh, folder tidak bisa ditulis, dsb.: jangan ganggu pengguna; berhenti setelah 3 kali gagal
                _failures++;
                return false;
            }
            finally { _lastWrite = DateTime.UtcNow; }
        }

        public void Discard()
        {
            if (!_hasSnapshot && !Recovery.Exists(_entry.Id)) return;
            Recovery.Discard(_entry.Id);
            _hasSnapshot = false;
        }

        /// <summary>
        /// Dipanggil di awal OnFormClosing. Windows dimatikan atau jendela ditutup paksa dari Task Manager: tulis salinan
        /// terakhir dulu, karena dialog "Simpan perubahan?" mungkin tidak sempat dijawab.
        /// </summary>
        public void Closing(FormClosingEventArgs e)
        {
            if ((e.CloseReason is CloseReason.WindowsShutDown or CloseReason.TaskManagerClosing) && _isDirty() && AppStorage.Config.AutoRecover)
            {
                Flush();
                _keepOnClose = e.CloseReason == CloseReason.TaskManagerClosing;
            }
        }

        /// <summary>Jendela benar-benar tertutup. Ditutup paksa tanpa sempat ditanya: salinan dibiarkan untuk dipulihkan.</summary>
        public void Closed()
        {
            _timer.Stop();
            if (!(_keepOnClose && _isDirty())) Discard();
        }

        public void Dispose() => _timer.Dispose();

        /// <summary>Bilah pesan untuk dokumen hasil pemulihan.</summary>
        /// <param name="noTarget">Kalimat bila belum ada tujuan Simpan (bawaan: dokumen yang belum pernah disimpan).</param>
        public static NoticeBar RecoveredNotice(Recovery.Entry e, string? savePath, string? noTarget = null)
        {
            string when = e.SavedAtLocal.ToString("d MMMM yyyy 'pukul' HH.mm", new System.Globalization.CultureInfo("id-ID"));
            string next = savePath != null
                ? $"Periksa isinya, lalu pilih Simpan untuk menimpa {Path.GetFileName(savePath)} atau Simpan sebagai untuk membuat berkas baru."
                : noTarget ?? "Dokumen ini belum pernah disimpan. Periksa isinya, lalu pilih Simpan untuk menentukan lokasinya.";
            return new NoticeBar($"Dipulihkan dari salinan otomatis {when}. {next}", NoticeLevel.Info);
        }

        /// <summary>Berkas asli boleh menjadi tujuan Simpan bila foldernya masih ada.</summary>
        public static string? UsableOriginal(Recovery.Entry e)
        {
            if (string.IsNullOrWhiteSpace(e.OriginalPath)) return null;
            try { return Directory.Exists(Path.GetDirectoryName(e.OriginalPath)) ? e.OriginalPath : null; }
            catch (Exception ex) when (ex is ArgumentException or PathTooLongException or NotSupportedException) { return null; }
        }
    }
}
