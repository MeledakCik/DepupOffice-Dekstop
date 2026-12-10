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
    // Editor Spreadsheet: evaluator rumus. Bagian lain kelas ini ada di SheetEditorForm*.cs.
    public partial class SheetEditorForm
    {
        // ================= EVALUATOR RUMUS (Core/SheetFormula.cs = SheetFormula.kt Android) =================

        // Mesin rumus = port SheetFormula.kt Android (Core/SheetFormula.cs): ~50 fungsi Excel, teks, logika, galat Excel.
        private FormulaEngine? _engine;
        private int _engineGeneration = -1, _engineRows = -1, _engineCols = -1;
        private string? _engineCurrency;

        /// <summary>Isi satu lembar untuk mesin rumus (lembar aktif, atau lembar lain saat buku kerja disimpan).</summary>
        private sealed class MatrixSource(List<List<SheetCell>> m, Func<int> cols, Func<string, double?> number) : FormulaEngine.ISource
        {
            public string? Raw(int r, int c)
            {
                if (r < 0 || r >= m.Count || c < 0 || c >= m[r].Count) return null;
                string raw = m[r][c].ValStr;
                return raw.TrimStart().StartsWith('=') ? raw.Trim() : raw;
            }
            public int RowCount() => m.Count;
            public int ColCount() => cols();
            public double? Number(string text) => number(text);
        }

        /// <summary>Mesin rumus dengan cache yang dibuang setiap isi, ukuran lembar, atau simbol mata uang berubah.</summary>
        private FormulaEngine Engine
        {
            get
            {
                _engine ??= new FormulaEngine(new MatrixSource(_matrix, () => _numCols, ParseNumber));
                if (_engineGeneration != SheetCell.Generation || _engineRows != _matrix.Count || _engineCols != _numCols || _engineCurrency != _currentCurrency)
                {
                    _engine.Clear();
                    _engineGeneration = SheetCell.Generation; _engineRows = _matrix.Count; _engineCols = _numCols; _engineCurrency = _currentCurrency;
                }
                return _engine;
            }
        }

        /// <summary>Nilai sel: double, string, bool, <see cref="FormulaEngine.FErr"/>, atau null.</summary>
        private object? CellResult(int r, int c) =>
            r < 0 || r >= _matrix.Count || c < 0 || c >= _matrix[r].Count ? null : Engine.Value(r, c);

        private double? CellNumber(int r, int c) => CellResult(r, c) as double?;

        /// <summary>Angka dari teks sel: aturan yang sama dengan penulis .xlsx (<see cref="SheetNumber.Parse"/>) + simbol mata uang pilihan.</summary>
        private double? ParseNumber(string raw) => SheetNumber.Parse(raw, _currentCurrency);

        private string DisplayValue(int r, int c) => DisplayOf(_matrix, Engine, r, c);

        /// <summary>
        /// Teks tampilan sel: isi apa adanya, atau hasil rumus berformat id-ID (seperti Android); sel berformat angka
        /// (mata uang, persen, tanggal, …) menurut kodenya. <paramref name="formatted"/> false: tanpa format angka, untuk
        /// .xlsx yang menyimpan nilai dan kode formatnya terpisah.
        /// </summary>
        private string DisplayOf(List<List<SheetCell>> m, FormulaEngine engine, int r, int c, bool formatted = true)
        {
            if (r < 0 || r >= m.Count || c < 0 || c >= m[r].Count) return "";
            var cell = m[r][c];
            string raw = cell.ValStr;
            // sel Teks (@) tampil persis seperti diketik
            string? code = formatted && cell.NumFmt != SheetFormat.Text ? cell.NumFmt : null;
            if (!raw.TrimStart().StartsWith("="))
            {
                if (code == null || raw.Length == 0) return raw;
                return ParseNumber(raw) is double n ? SheetFormat.Display(n, code) : SheetFormat.DisplayText(raw, code);
            }
            return engine.Value(r, c) switch
            {
                null => "",
                double d when double.IsNaN(d) || double.IsInfinity(d) => "#NUM!",
                double d when code != null => SheetFormat.Display(d, code),
                double d => d.ToString("#,0.######", _idCulture),   // Android: NumberFormat id-ID, maks. 6 desimal
                bool b => b ? "TRUE" : "FALSE",
                string s when code != null => SheetFormat.DisplayText(s, code),
                var v => v.ToString() ?? ""
            };
        }

        /// <summary>Menu "Opsi lain" di kapsul bilah atas (Android: Templat, Pengaturan, Bacakan, Cetak).</summary>
        private void ShowMoreMenu(Control anchor)
        {
            var menu = new ContextMenuStrip();
            var tpl = new ToolStripMenuItem("Templat", DepupIcons.Render("sheet", Theme.S(18), Theme.TEXT));
            AddTemplateItems(tpl.DropDownItems);
            menu.Items.Add(tpl);
            menu.Items.Add(_docMode ? "Kembali ke mode lembar" : "Mode dokumen (pratinjau halaman)", DepupIcons.Render(_docMode ? "sheet" : "doc", Theme.S(18), Theme.TEXT),
                (s, e) => SetDocMode(!_docMode));
            if (_colW.Values.Any(w => w <= 0f))
                menu.Items.Add("Tampilkan semua kolom", DepupIcons.Render("sheet", Theme.S(18), Theme.TEXT), (s, e) => ShowAllColumns());
            menu.Items.Add("Pengaturan spreadsheet", DepupIcons.Render("tune", Theme.S(18), Theme.TEXT), (s, e) => ShowExcelSettingsDialog());
            menu.Items.Add(new ToolStripSeparator());
            menu.Items.Add("Bacakan isi tabel", DepupIcons.Render("volume", Theme.S(18), Theme.TEXT),
                (s, e) => VoiceReaderManager.ShowVoiceReaderDialog(this, SheetTitle(), GetReadableGridText()));
            menu.Items.Add("Cetak spreadsheet\tCtrl+P", DepupIcons.Render("print", Theme.S(18), Theme.TEXT), (s, e) => PrintSheet());
            menu.Closed += (s, e) => BeginInvoke(new Action(menu.Dispose));
            menu.Show(anchor, new Point(anchor.Width - menu.PreferredSize.Width, anchor.Height + Theme.S(4)));
        }

        private void AddTemplateItems(ToolStripItemCollection items)
        {
            void ReplaceTemplate(Action initialize)
            {
                _grid.EndEdit();
                if (_dirty && Msg.Show(this, "Ganti lembar kerja dan buang perubahan yang belum disimpan?",
                    "Templat spreadsheet", MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes) return;
                PushUndo();
                initialize();
                _activeRow = _activeCol = 0;
                MarkDirty();
                RenderGrid();
            }
            items.Add("Laporan keuangan & penjualan", null, (s, e) => ReplaceTemplate(SeedDefaultMatrix));
            items.Add("Invoice / tagihan", null, (s, e) => ReplaceTemplate(LoadInvoiceTemplate));
            items.Add("Presensi & daftar hadir", null, (s, e) => ReplaceTemplate(LoadPresensiTemplate));
            items.Add("Kosongkan tabel", null, (s, e) => ReplaceTemplate(() =>
            {
                ResetLayout();
                _matrix.Clear();
                _numCols = 4;
                for (int r = 0; r < 8; r++) _matrix.Add(Enumerable.Range(0, _numCols).Select(_ => new SheetCell("")).ToList());
            }));
        }

        private void ShowExcelSettingsDialog()
        {
            using var dlg = new Form
            {
                Text = "Pengaturan Excel & CSV",
                Size = new Size(400, 250),
                StartPosition = FormStartPosition.CenterParent,
                FormBorderStyle = FormBorderStyle.FixedDialog,
                MaximizeBox = false,
                MinimizeBox = false,
                BackColor = Theme.SURFACE
            };

            var lblCurr = new Label { Text = "Simbol mata uang:", Font = Theme.FontLabel(10f), Location = new Point(20, 24), AutoSize = true };
            var cmbCurr = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Location = new Point(175, 22), Width = 185, Font = Theme.FontBody(10f) };
            cmbCurr.Items.AddRange(new object[] { "Rp", "$", "€" });
            cmbCurr.SelectedItem = _currentCurrency;

            var chkGrid = new CheckBox
            {
                Text = "Tampilkan garis kisi tabel",
                Checked = _currentGridlines,
                Font = Theme.FontLabel(10f),
                Location = new Point(20, 74),
                AutoSize = true
            };

            var btnSave = Theme.CreateButton("Terapkan", true, Theme.TEAL, 38, 340);
            btnSave.Location = new Point(20, 136);
            btnSave.Click += (s, e) =>
            {
                _currentCurrency = cmbCurr.SelectedItem?.ToString() ?? "Rp";
                _currentGridlines = chkGrid.Checked;
                AppStorage.Config.SheetCurrencySymbol = _currentCurrency;
                AppStorage.Config.SheetShowGridlines = _currentGridlines;
                AppStorage.SaveConfig();
                RenderGrid();
                _ribbon.InvalidateOtherPages(); _ribbon.Rebuild();   // AutoSum di tab Beranda ikut pengaturan
                dlg.Close();
            };

            dlg.Controls.AddRange(new Control[] { lblCurr, cmbCurr, chkGrid, btnSave });
            Theme.ScaleRawDialog(dlg);
            dlg.ShowDialog(this);
        }

        /// <summary>Baris CSV: nilai seperti yang tampak, format angka ikut (seperti CSV dari Excel).</summary>
        private List<List<string>> GetExportRows() => ExportRows(_matrix, _numCols, Engine, formatted: true);

        private List<List<string>> ExportRows(List<List<SheetCell>> m, int cols, FormulaEngine engine, bool formatted)
        {
            var rows = new List<List<string>>(m.Count);
            for (int r = 0; r < m.Count; r++)
            {
                var row = new List<string>(cols);
                for (int c = 0; c < cols; c++)
                    row.Add(DisplayOf(m, engine, r, c, formatted));
                rows.Add(row);
            }
            return rows;
        }

        private string GetReadableGridText()
        {
            var sb = new StringBuilder();
            for (int r = 0; r < _matrix.Count; r++)
            {
                var parts = new List<string>();
                for (int c = 0; c < Math.Min(_numCols, _matrix[r].Count); c++)
                {
                    string val = DisplayValue(r, c);
                    if (!string.IsNullOrWhiteSpace(val))
                        parts.Add($"Kolom {XlsxWriter.ColumnName(c)}: {val}");
                }
                if (parts.Count > 0)
                    sb.Append($"Baris {r + 1}: ").Append(string.Join(", ", parts)).Append('\n');
            }
            return sb.ToString().Trim();
        }

        private Dictionary<(int Row, int Column), (string Expression, object? Value)> GetExportFormulas() => ExportFormulas(_matrix, _numCols, Engine);

        /// <summary>
        /// Rumus per sel untuk .xlsx: rumus DepUp dengan hasil hitungnya, dan rumus asal Excel (<see cref="SheetCell.KeptFormula"/>)
        /// apa adanya dengan nilai tersimpannya. Excel menghitung ulang semuanya saat berkas dibuka.
        /// </summary>
        private Dictionary<(int Row, int Column), (string Expression, object? Value)> ExportFormulas(List<List<SheetCell>> m, int cols, FormulaEngine engine)
        {
            var formulas = new Dictionary<(int Row, int Column), (string Expression, object? Value)>();
            for (int row = 0; row < m.Count; row++)
            {
                for (int column = 0; column < Math.Min(cols, m[row].Count); column++)
                {
                    var cell = m[row][column];
                    if (cell.KeptFormula is { } kept)
                    {
                        string shown = cell.ValStr;
                        object? cached = shown.Length == 0 ? null : SheetNumber.Parse(shown) is double num ? num : (object)shown;
                        formulas.Add((row, column), (kept, cached));
                        continue;
                    }
                    string raw = cell.ValStr.Trim();
                    if (!raw.StartsWith("=") || raw.Length == 1) continue;
                    // nilai tersimpan = hasil terakhir; galat ditulis tanpa nilai agar Excel menghitung ulang
                    object? value = engine.Value(row, column);
                    if (value is FormulaEngine.FErr) value = null;
                    formulas.Add((row, column), (XlsxWriter.ExcelFormula(raw), value));
                }
            }
            return formulas;
        }

        /// <summary>Satu lembar untuk .xlsx: nilai tampilan, rumus + hasil, gaya, lebar kolom, gabungan, tersembunyi.</summary>
        private XlsxWriter.SheetOut ExportPage(int i)
        {
            var (m, cols, merges, colW) = PageView(i);
            var engine = i == _activePage ? Engine : new FormulaEngine(new MatrixSource(m, () => cols, ParseNumber));
            var styleSnap = m.Select(row => row.Select(ExportStyle).ToArray()).ToArray();
            // lebar kolom (karakter Excel; 0 = disembunyikan) + sel gabungan, dibaca Android XlsxBookReader apa adanya
            var widths = Enumerable.Range(0, cols).ToDictionary(c => c, c =>
            {
                float dp = colW.TryGetValue(c, out float w) ? w : SheetUnits.DEFAULT_COL_W;
                return dp <= 0f ? 0f : dp / SheetUnits.DP_PER_CHAR;
            });
            // nilai tanpa format angka: kodenya ikut lewat gaya sel, Excel yang menampilkannya
            return new XlsxWriter.SheetOut(_pages[i].Name, ExportRows(m, cols, engine, formatted: false))
            {
                ColumnCount = cols,
                Formulas = ExportFormulas(m, cols, engine),
                ColWidths = widths,
                Merges = new List<CellRange>(merges),
                // gaya per sel (huruf, perataan, isi, format angka, garis tepi) seperti styleOf Android
                StyleOf = (r, c) => r < styleSnap.Length && c < styleSnap[r].Length ? styleSnap[r][c] : null,
                RowHeights = VisibleRowHeights(PageRowH(i), PageFilter(i)),
                FreezeRows = PageFreeze(i).Rows,
                FreezeCols = PageFreeze(i).Cols,
                AutoFilter = PageFilter(i)?.Range,
                FilterShown = PageFilter(i)?.Shown.ToDictionary(kv => kv.Key, kv => (IReadOnlyCollection<string>)kv.Value.ToList()),
                Hidden = _pages[i].Hidden
            };
        }
    }
}
