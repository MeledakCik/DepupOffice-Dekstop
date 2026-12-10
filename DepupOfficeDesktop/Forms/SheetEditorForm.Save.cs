using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Windows.Forms;
using DepupOfficeDesktop.Controls;
using DepupOfficeDesktop.Core;

namespace DepupOfficeDesktop.Forms
{
    // Editor Spreadsheet: simpan, simpan sebagai, dan tutup. Bagian lain kelas ini ada di SheetEditorForm*.cs.
    public partial class SheetEditorForm
    {
        // ================= SIMPAN =================

        private enum SaveRoute { Cancel, Copy, Proceed }

        /// <summary>Nama buku kerja di bilah judul: nama berkas, atau nama templat untuk buku kerja baru.</summary>
        private string DocName =>
            _savePath != null ? Path.GetFileName(_savePath)
            : _sourceFilePath != null ? Path.GetFileName(_sourceFilePath)
            : _newName;

        internal bool IsDirty => _dirty;
        internal string? SavePath => _savePath;
        internal IReadOnlyList<string> LossyItems => _lossy;

        private void MarkDirty()
        {
            _recover?.Changed();
            if (_dirty) return;
            _dirty = true;
            UpdateTitle();
        }

        private void UpdateTitle()
        {
            if (_titleLbl == null) return;
            _titleLbl.Text = (_dirty ? "● " : "") + DocName;
            Text = DocName + " — Editor Spreadsheet — " + Theme.AppName;
        }

        private static bool IsCsvPath(string path) => Path.GetExtension(path).ToLowerInvariant() is ".csv" or ".txt";

        /// <summary>Hanya .xlsx dan CSV yang ditimpa langsung: .xlsm/.xltx/.xls rusak bila ditulis sebagai .xlsx biasa.</summary>
        private static bool CanSaveInPlace(string path) => Path.GetExtension(path).ToLowerInvariant() is ".xlsx" or ".csv" or ".txt";

        private static bool SamePath(string a, string b)
        {
            try { return string.Equals(Path.GetFullPath(a), Path.GetFullPath(b), StringComparison.OrdinalIgnoreCase); }
            catch (Exception ex) when (ex is ArgumentException or NotSupportedException or PathTooLongException) { return false; }
        }

        /// <summary>Simpan (Ctrl+S): timpa berkas yang sedang disunting; buku kerja baru → Simpan Sebagai. true = tersimpan.</summary>
        internal bool Save()
        {
            if (!_grid.EndEdit()) return false;
            if (_savePath is not { } path) return SaveAs();
            return AskLossyOverwrite(path, offerCopy: true) switch
            {
                SaveRoute.Proceed => SaveTo(path),
                SaveRoute.Copy => SaveAs(asCopy: true),
                _ => false
            };
        }

        /// <summary>Simpan Sebagai (Ctrl+Shift+S): .xlsx berisi semua lembar, atau .csv berisi lembar aktif.</summary>
        internal bool SaveAs(bool asCopy = false, bool forceXlsx = false)
        {
            if (!_grid.EndEdit()) return false;
            string? current = _savePath ?? _sourceFilePath;
            string? dir = null;
            try { if (current != null) dir = Path.GetDirectoryName(Path.GetFullPath(current)); }
            catch (Exception ex) when (ex is ArgumentException or NotSupportedException or PathTooLongException) { }
            bool csv = !forceXlsx && !asCopy && current != null && IsCsvPath(current);
            string baseName = current != null ? Path.GetFileNameWithoutExtension(current) : AppStorage.SuggestedName(_newName);
            if (asCopy) baseName += " (salinan)";
            using var sfd = new SaveFileDialog
            {
                Title = asCopy ? "Simpan sebagai salinan" : "Simpan buku kerja",
                InitialDirectory = dir != null && Directory.Exists(dir) ? dir : AppStorage.OutDir,
                FileName = baseName + (csv ? ".csv" : ".xlsx"),
                Filter = "Buku Kerja Excel (*.xlsx)|*.xlsx|CSV (*.csv)|*.csv",
                FilterIndex = csv ? 2 : 1,
                DefaultExt = csv ? "csv" : "xlsx",
                AddExtension = true,
                OverwritePrompt = true
            };
            string target;
            while (true)
            {
                if (sfd.ShowDialog(this) != DialogResult.OK) return false;
                target = sfd.FileName;
                if (CanSaveInPlace(target)) break;
                Msg.Show(this, "Simpan sebagai buku kerja Excel (.xlsx) atau CSV (.csv).", "Simpan sebagai", MessageBoxButtons.OK, MessageBoxIcon.Information);
                sfd.FileName = Path.GetFileNameWithoutExtension(target) + ".xlsx";
            }
            // memilih berkas asal di dialog ini juga menimpanya
            if (AskLossyOverwrite(target, offerCopy: false) != SaveRoute.Proceed) return false;
            return SaveTo(target);
        }

        /// <summary>
        /// Berkas asal berisi hal yang belum bisa disunting di sini (grafik, format angka, …): tanya sekali sebelum
        /// menimpanya. Pilihan utama = simpan sebagai salinan, berkas asli tetap utuh.
        /// </summary>
        private SaveRoute AskLossyOverwrite(string path, bool offerCopy)
        {
            if (_lossy.Count == 0 || _overwriteApproved || _sourceFilePath == null || !SamePath(path, _sourceFilePath)) return SaveRoute.Proceed;
            var items = _lossy.Take(8).Select(x => "•  " + x).ToList();
            if (_lossy.Count > 8) items.Add($"•  dan {_lossy.Count - 8} hal lain");
            using var d = new Dlg("Timpa berkas asli?", "", 540);
            d.Label($"“{Path.GetFileName(path)}” berisi hal yang belum bisa disunting di editor ini. Bila berkas ini ditimpa, hal berikut hilang darinya:", false, Theme.TEXT, 0);
            d.Label(string.Join("\n", items), false, Theme.TEXT, 6);
            d.Label(offerCopy ? "Simpan sebagai salinan agar berkas asli tetap utuh." : "Pilih nama lain bila berkas asli ingin dipertahankan.", false, Theme.MUTED, 8);
            var route = SaveRoute.Cancel;
            if (offerCopy) d.Action("Simpan sebagai salinan…", true, () => { route = SaveRoute.Copy; d.Close(); });
            d.Action("Timpa berkas asli", false, () => { route = SaveRoute.Proceed; d.Close(); }, Theme.RED);
            d.Action("Batal", false, d.Close, Theme.TEXT);
            d.ShowDialog(this);
            if (route == SaveRoute.Proceed) _overwriteApproved = true;
            return route;
        }

        /// <summary>CSV hanya berisi teks satu lembar: beri tahu sekali bila ada yang tidak ikut. Copy = simpan sebagai .xlsx.</summary>
        private SaveRoute AskCsvLoss()
        {
            if (_csvApproved) return SaveRoute.Proceed;
            int others = _pages.Count - 1;
            bool formulas = _matrix.Any(r => r.Any(c => c.KeptFormula != null || c.ValStr.TrimStart().StartsWith('=')));
            if (others == 0 && !formulas) return SaveRoute.Proceed;
            var lines = new List<string>();
            if (others > 0) lines.Add($"•  Hanya lembar “{_pages[_activePage].Name}” yang tersimpan; {others} lembar lain tidak ikut.");
            if (formulas) lines.Add("•  Rumus disimpan sebagai hasilnya.");
            lines.Add("•  Format sel, lebar kolom, dan sel gabungan tidak ikut.");
            using var d = new Dlg("Simpan sebagai CSV?", "", 520);
            d.Label("CSV hanya menyimpan teks dari satu lembar:\n\n" + string.Join("\n", lines), false, Theme.TEXT, 0);
            var route = SaveRoute.Cancel;
            d.Action("Simpan sebagai .xlsx…", true, () => { route = SaveRoute.Copy; d.Close(); });
            d.Action("Tetap simpan CSV", false, () => { route = SaveRoute.Proceed; d.Close(); }, Theme.TEXT);
            d.Action("Batal", false, d.Close, Theme.TEXT);
            d.ShowDialog(this);
            if (route == SaveRoute.Proceed) _csvApproved = true;
            return route;
        }

        /// <summary>
        /// Tulis buku kerja ke <paramref name="path"/> lewat berkas sementara di folder yang sama, lalu ganti berkasnya:
        /// bila gagal (mis. berkas sedang dibuka di Excel) berkas lama tetap utuh. .xlsx = semua lembar, CSV = lembar aktif.
        /// </summary>
        internal bool SaveTo(string path)
        {
            if (!_grid.EndEdit()) return false;
            bool csv = IsCsvPath(path);
            if (csv)
            {
                switch (AskCsvLoss())
                {
                    case SaveRoute.Cancel: return false;
                    case SaveRoute.Copy: return SaveAs(forceXlsx: true);
                }
            }
            char sep = _csvSeparator != '\0' ? _csvSeparator
                : AppStorage.Config.SheetCsvSeparator == ";" ? ';' : AppStorage.Config.SheetCsvSeparator == "\t" ? '\t' : ',';
            List<List<string>>? csvRows = null;
            List<XlsxWriter.SheetOut>? book = null;
            try
            {
                Cursor = Cursors.WaitCursor;
                if (csv) csvRows = GetExportRows();
                else book = Enumerable.Range(0, _pages.Count).Select(ExportPage).ToList();
            }
            finally { Cursor = Cursors.Default; }
            int active = _activePage;
            if (!Ui.Busy(this, $"Menyimpan “{Path.GetFileName(path)}”…", _ =>
            {
                string full = Path.GetFullPath(path);
                string temp = Path.Combine(Path.GetDirectoryName(full)!, $"~{Path.GetFileName(full)}.{Guid.NewGuid():N}.tmp");
                try
                {
                    if (csvRows != null) WriteCsv(temp, csvRows, sep);
                    else XlsxWriter.WriteBook(temp, book!, active, _bookFontName, _bookFontSize);
                    ReplaceFile(temp, full);
                }
                finally
                {
                    try { if (File.Exists(temp)) File.Delete(temp); }
                    catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { }
                }
            })) return false;

            _savePath = path;
            if (csv) _csvSeparator = sep;
            _lossy.Clear();               // berkas itu kini hasil editor ini sendiri
            if (_notice != null) _notice.Visible = false;
            if (_recoveredNotice != null) _recoveredNotice.Visible = false;
            _recover?.Saved();
            _overwriteApproved = false;
            _dirty = false;
            UpdateTitle();
            AppStorage.AddRecent(path);
            AppStorage.SetLastJob("Spreadsheet disimpan", path);
            _documentSaved?.Invoke(path);
            Theme.Toast(this, "Tersimpan: " + Path.GetFileName(path));
            return true;
        }

        /// <summary>
        /// CSV seperti Excel: UTF-8 (BOM agar Excel mengenali huruf non-ASCII), tanda kutip hanya bila perlu, baris dan
        /// kolom kosong di ujung lembar tidak ditulis.
        /// </summary>
        internal static void WriteCsv(string path, IReadOnlyList<IReadOnlyList<string>> rows, char sep)
        {
            int lastRow = -1, width = 0;
            for (int r = 0; r < rows.Count; r++)
                for (int c = rows[r].Count - 1; c >= 0; c--)
                    if (!string.IsNullOrEmpty(rows[r][c])) { lastRow = r; width = Math.Max(width, c + 1); break; }
            var special = new[] { sep, '"', '\r', '\n' };
            string Field(string v) =>
                v.IndexOfAny(special) >= 0 || (v.Length > 0 && (char.IsWhiteSpace(v[0]) || char.IsWhiteSpace(v[^1])))
                    ? "\"" + v.Replace("\"", "\"\"") + "\""
                    : v;
            using var w = new StreamWriter(path, false, new UTF8Encoding(encoderShouldEmitUTF8Identifier: true));
            for (int r = 0; r <= lastRow; r++)
            {
                for (int c = 0; c < width; c++)
                {
                    if (c > 0) w.Write(sep);
                    w.Write(Field(c < rows[r].Count ? rows[r][c] ?? "" : ""));
                }
                w.Write("\r\n");
            }
        }

        /// <summary>Ganti berkas tujuan dengan berkas sementara; File.Replace mempertahankan tanggal dibuat &amp; atribut berkas lama.</summary>
        private static void ReplaceFile(string temp, string dest)
        {
            if (!File.Exists(dest)) { File.Move(temp, dest); return; }
            try { File.Replace(temp, dest, null, ignoreMetadataErrors: true); }
            catch (Exception ex) when ((ex is PlatformNotSupportedException || ex is IOException) && File.Exists(temp) && File.Exists(dest))
            {
                // sistem berkas tanpa ReplaceFile (mis. sebagian folder jaringan); berkas terkunci tetap gagal di sini
                File.Move(temp, dest, overwrite: true);
            }
        }

        protected override void OnFormClosing(FormClosingEventArgs e)
        {
            _grid.EndEdit();
            _recover?.Closing(e);
            if (_dirty && Ui.ShouldAskToSave(e))
            {
                var choice = Ui.AskSaveChanges(this, DocName);
                if (choice == SaveChoice.Cancel || (choice == SaveChoice.Save && !Save())) { e.Cancel = true; return; }
            }
            base.OnFormClosing(e);
        }
    }
}
