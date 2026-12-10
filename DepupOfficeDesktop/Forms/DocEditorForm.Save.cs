using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using DepupOfficeDesktop.Controls;
using DepupOfficeDesktop.Core;
using DepupOfficeDesktop.Core.Office;

namespace DepupOfficeDesktop.Forms
{
    // Editor Word: simpan dan pratinjau. Bagian lain kelas ini ada di DocEditorForm*.cs.
    public partial class DocEditorForm
    {
        // ================================================================ simpan / pratinjau
        private bool Save()
        {
            if (_savePath == null) return SaveAs();
            return SaveTo(_savePath);
        }

        private bool SaveAs()
        {
            using var sfd = new SaveFileDialog
            {
                Title = "Simpan dokumen Word (.docx)",
                InitialDirectory = _savePath != null ? Path.GetDirectoryName(_savePath) : AppStorage.OutDir,
                FileName = _savePath != null ? Path.GetFileName(_savePath) : _displayName,
                Filter = "Dokumen Word (*.docx)|*.docx"
            };
            if (sfd.ShowDialog(this) != DialogResult.OK) return false;
            return SaveTo(sfd.FileName);
        }

        private bool SaveTo(string path)
        {
            try
            {
                Cursor = Cursors.WaitCursor;
                var focus = _current?.Para; int caret = _current?.SelectionStart ?? 0;
                int focusIdx = focus != null ? _doc.AllParas().IndexOf(focus) : -1;
                _doc.Save(path);
                if (_protectPw != null) DocxProtect.Apply(path, _protectPw);
                else if (_removeProtection) DocxProtect.Remove(path);
                _protectPw = null; _removeProtection = false;
                // muat ulang dari berkas tersimpan agar penyimpanan berikutnya berbasis isi terbaru
                var re = DocxDocument.Open(path) ?? throw new IOException("Berkas tersimpan tidak dapat dibuka kembali.");
                _doc = re; _savePath = path; _displayName = Path.GetFileName(path);
                _dirty = false; _undo.Clear(); _redo.Clear(); _typingSnapshotTaken = false;
                PaintUndo();
                _recover?.Saved();
                if (_recoveredNotice != null) _recoveredNotice.Visible = false;
                AppStorage.AddRecent(path);
                AppStorage.SetLastJob("Dokumen Word disimpan", path);
                _documentSaved?.Invoke(path);
                UpdateTitle();
                var paras = _doc.AllParas();
                RebuildDocument(focusIdx >= 0 && focusIdx < paras.Count ? paras[focusIdx] : null, caret);
                Theme.Toast(this, "Tersimpan: " + Path.GetFileName(path));
                return true;
            }
            catch (Exception ex)
            {
                Msg.Show(this, "Gagal menyimpan dokumen: " + ex.Message, "Editor Word", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return false;
            }
            finally { Cursor = Cursors.Default; }
        }

        private void PreviewDoc() => ShowPreview(print: false);

        /// <summary>Ctrl+P: pratinjau dibuka dengan lembar cetak langsung tampil (seperti Cetak di Microsoft Word).</summary>
        private void PrintDoc() => ShowPreview(print: true);

        /// <summary>
        /// Pratinjau cetak &amp; ekspor PDF. Dokumen ditulis ke salinan sementara, lalu dibuka di Pembaca mode pratinjau:
        /// judul dan nama PDF mengikuti nama dokumen, tanpa Edit/Ubah nama (suntingan di salinan itu tidak sampai ke dokumen ini).
        /// </summary>
        private void ShowPreview(bool print)
        {
            try
            {
                var dir = Path.Combine(Path.GetTempPath(), "DepupOffice", "word_preview");
                Directory.CreateDirectory(dir);
                string name = Path.GetFileNameWithoutExtension(_displayName);
                var tmp = Path.Combine(dir, name + "_pratinjau.docx");
                _doc.Save(tmp);
                using var v = new ViewerForm(tmp, new ViewerOptions { DisplayName = name + ".docx", Preview = true, PrintOnOpen = print });
                v.ShowDialog(this);
            }
            catch (Exception ex) { Msg.Show(this, "Pratinjau gagal: " + ex.Message, "Editor Word", MessageBoxButtons.OK, MessageBoxIcon.Warning); }
        }
    }
}
