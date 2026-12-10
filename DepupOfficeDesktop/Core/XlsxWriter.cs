using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace DepupOfficeDesktop.Core
{
    /// <summary>
    /// Porting dari XlsxWriter.kt: penulis .xlsx mini tanpa library pihak ketiga. Satu atau banyak lembar, teks + angka +
    /// rumus (dengan hasil tersimpan), gaya sel, lebar kolom, sel gabungan, lembar tersembunyi.
    /// </summary>
    public static class XlsxWriter
    {
        private const string XML = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>";

        /// <summary>Satu lembar untuk <see cref="WriteBook"/>.</summary>
        public sealed record SheetOut(string Name, IReadOnlyList<IReadOnlyList<string>> Rows)
        {
            /// <summary>Baris tebal bila <see cref="StyleOf"/> tidak diberikan (null = baris pertama).</summary>
            public ISet<int>? BoldRows { get; init; }
            public int ColumnCount { get; init; }
            /// <summary>Rumus per sel: teks tanpa "=" (apa adanya) dan hasil terakhir (double, string, bool, atau null).</summary>
            public IReadOnlyDictionary<(int Row, int Column), (string Expression, object? Value)>? Formulas { get; init; }
            /// <summary>Lebar kolom dalam karakter Excel; 0 = disembunyikan. null = dikira dari isi.</summary>
            public IReadOnlyDictionary<int, float>? ColWidths { get; init; }
            public IReadOnlyList<CellRange>? Merges { get; init; }
            public Func<int, int, SheetStyle?>? StyleOf { get; init; }
            public bool Hidden { get; init; }
        }

        public static void Write(
            string outPath,
            string sheetName,
            IReadOnlyList<IReadOnlyList<string>> rows,
            ISet<int>? boldRows = null,
            int columnCount = 0,
            IReadOnlyDictionary<(int Row, int Column), (string Expression, object? Value)>? formulas = null,
            IReadOnlyDictionary<int, float>? colWidths = null,
            IReadOnlyList<CellRange>? merges = null,
            Func<int, int, SheetStyle?>? styleOf = null)
            => WriteBook(outPath, new[]
            {
                new SheetOut(sheetName, rows)
                {
                    BoldRows = boldRows, ColumnCount = columnCount, Formulas = formulas, ColWidths = colWidths, Merges = merges, StyleOf = styleOf
                }
            });

        /// <summary>
        /// Tulis buku kerja dengan lembar sesuai urutan <paramref name="sheets"/>. Nama lembar dirapikan seperti aturan Excel
        /// (maks. 31 karakter, tanpa []:*?/\, unik). <paramref name="activeSheet"/> = tab yang terbuka saat berkas dibuka.
        /// Excel menghitung ulang semua rumus saat membuka berkas (hasil tersimpan bisa usang setelah isi disunting).
        /// </summary>
        public static void WriteBook(string outPath, IReadOnlyList<SheetOut> sheets, int activeSheet = 0)
        {
            if (sheets.Count == 0) throw new ArgumentException("Buku kerja harus berisi minimal satu lembar.", nameof(sheets));
            var names = SheetNames(sheets.Select(x => x.Name).ToList());
            // Excel menolak buku kerja tanpa lembar yang tampak, dan tab aktif harus tampak
            var hidden = sheets.Select(x => x.Hidden).ToArray();
            if (hidden.All(h => h)) hidden[0] = false;
            if (activeSheet < 0 || activeSheet >= sheets.Count || hidden[activeSheet]) activeSheet = Array.IndexOf(hidden, false);

            // lembar disusun dulu: gaya (font/isi/xf) dikumpulkan sesuai kebutuhan, lalu styles.xml
            var styles = new StyleBook();
            var sheetXml = new string[sheets.Count];
            for (int i = 0; i < sheets.Count; i++)
            {
                var sh = sheets[i];
                int maxCols = sh.Rows.Count > 0 ? sh.Rows.Max(r => r.Count) : 0;
                int cols = Math.Max(1, sh.ColumnCount > 0 ? sh.ColumnCount : maxCols);
                sheetXml[i] = Worksheet(sh.Rows, sh.BoldRows ?? new HashSet<int> { 0 }, cols, sh.Formulas, sh.ColWidths, sh.Merges, sh.StyleOf, styles, i == activeSheet);
            }

            using var fs = new FileStream(outPath, FileMode.Create, FileAccess.ReadWrite, FileShare.None);
            using var zip = new ZipArchive(fs, ZipArchiveMode.Create, leaveOpen: false);

            void Put(string name, string text)
            {
                var entry = zip.CreateEntry(name, CompressionLevel.Optimal);
                using var s = entry.Open();
                byte[] bytes = Encoding.UTF8.GetBytes(text);
                s.Write(bytes, 0, bytes.Length);
            }

            Put("[Content_Types].xml", ContentTypes(sheets.Count));
            Put("_rels/.rels", RootRels());
            Put("xl/workbook.xml", Workbook(names, hidden, activeSheet));
            Put("xl/_rels/workbook.xml.rels", WorkbookRels(sheets.Count));
            Put("xl/styles.xml", styles.Xml());
            for (int i = 0; i < sheets.Count; i++)
            {
                Put($"xl/worksheets/sheet{i + 1}.xml", sheetXml[i]);
                sheetXml[i] = "";
            }
        }

        /// <summary>
        /// Nama lembar yang diterima Excel: tanpa []:*?/\, tidak diawali/diakhiri tanda petik, maks. 31 karakter, bukan
        /// "History", dan unik tanpa membedakan huruf besar/kecil.
        /// </summary>
        public static List<string> SheetNames(IReadOnlyList<string> wanted)
        {
            var used = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var outList = new List<string>(wanted.Count);
            for (int i = 0; i < wanted.Count; i++)
            {
                string name = SafeSheetName(wanted[i], $"Sheet{i + 1}");
                string candidate = name;
                for (int n = 2; !used.Add(candidate); n++)
                {
                    string suffix = $" ({n})";
                    candidate = (name.Length + suffix.Length > 31 ? name[..(31 - suffix.Length)] : name) + suffix;
                }
                outList.Add(candidate);
            }
            return outList;
        }

        private static string SafeSheetName(string? name, string fallback)
        {
            string s = Regex.Replace((name ?? "").Trim(), @"[\\/*?\[\]:]", "_");
            s = new string(s.Where(ch => ch >= 32).ToArray()).Trim('\'', ' ');
            if (s.Length > 31) s = s[..31].TrimEnd('\'', ' ');
            if (s.Length == 0 || s.Equals("History", StringComparison.OrdinalIgnoreCase)) s = fallback;
            return s;
        }

        private static string ContentTypes(int sheetCount) => XML +
            "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">" +
            "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>" +
            "<Default Extension=\"xml\" ContentType=\"application/xml\"/>" +
            "<Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>" +
            string.Concat(Enumerable.Range(1, sheetCount).Select(i =>
                $"<Override PartName=\"/xl/worksheets/sheet{i}.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>")) +
            "<Override PartName=\"/xl/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml\"/>" +
            "</Types>";

        private static string RootRels() => XML +
            "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
            "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.xml\"/>" +
            "</Relationships>";

        private static string Workbook(IReadOnlyList<string> names, bool[] hidden, int activeSheet)
        {
            var sb = new StringBuilder(XML);
            sb.Append("<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" ")
              .Append("xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">");
            if (activeSheet > 0) sb.Append($"<bookViews><workbookView activeTab=\"{activeSheet}\"/></bookViews>");
            sb.Append("<sheets>");
            for (int i = 0; i < names.Count; i++)
                sb.Append($"<sheet name=\"{Esc(names[i])}\" sheetId=\"{i + 1}\"{(hidden[i] ? " state=\"hidden\"" : "")} r:id=\"rId{i + 1}\"/>");
            // hasil tersimpan dihitung editor DepUp (atau usang untuk rumus yang tidak dihitungnya): Excel menghitung ulang
            sb.Append("</sheets><calcPr calcId=\"0\" fullCalcOnLoad=\"1\"/></workbook>");
            return sb.ToString();
        }

        private static string WorkbookRels(int sheetCount) => XML +
            "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
            string.Concat(Enumerable.Range(1, sheetCount).Select(i =>
                $"<Relationship Id=\"rId{i}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet{i}.xml\"/>")) +
            $"<Relationship Id=\"rId{sheetCount + 1}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/>" +
            "</Relationships>";

        /// <summary>
        /// Daftar gaya buku kerja (Android XlsxWriter.Styles): font, isi, dan xf dibuat sesuai kebutuhan. xf 0 = biasa,
        /// xf 1 = tebal (seperti Android), gaya lain menyusul.
        /// </summary>
        private sealed class StyleBook
        {
            private readonly List<string> _fonts = new(), _fills = new(), _borders = new(), _xfs = new(), _numFmts = new();
            private readonly Dictionary<string, int> _fontIdx = new(), _fillIdx = new(), _borderIdx = new(), _xfIdx = new(), _numFmtIdx = new();
            private readonly Dictionary<SheetStyle, int> _styleIdx = new();

            // kode bawaan yang tidak bergantung lokal ditulis dengan nomornya; lainnya (tanggal, mata uang) sebagai kode kustom
            // agar tampil sama persis di Excel mana pun
            private static readonly Dictionary<string, int> BuiltInIds = new()
            {
                ["0"] = 1, ["0.00"] = 2, ["#,##0"] = 3, ["#,##0.00"] = 4, ["0%"] = 9, ["0.00%"] = 10, ["0.00E+00"] = 11,
                ["# ?/?"] = 12, ["# ??/??"] = 13, ["mm:ss"] = 45, ["[h]:mm:ss"] = 46, ["mmss.0"] = 47, ["##0.0E+0"] = 48, ["@"] = 49
            };

            public StyleBook()
            {
                Font("<sz val=\"11\"/><color theme=\"1\"/><name val=\"Calibri\"/><family val=\"2\"/>");
                Font("<b/><sz val=\"11\"/><color theme=\"1\"/><name val=\"Calibri\"/><family val=\"2\"/>");
                Fill("<patternFill patternType=\"none\"/>");
                Fill("<patternFill patternType=\"gray125\"/>");
                Border("<left/><right/><top/><bottom/><diagonal/>");
                Xf("<xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/>");
                Xf("<xf numFmtId=\"0\" fontId=\"1\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyFont=\"1\"/>");
            }

            private static int Get(List<string> list, Dictionary<string, int> idx, string x)
            {
                if (idx.TryGetValue(x, out int i)) return i;
                list.Add(x); return idx[x] = list.Count - 1;
            }
            private int Font(string x) => Get(_fonts, _fontIdx, x);
            private int Fill(string x) => Get(_fills, _fillIdx, x);
            private int Border(string x) => Get(_borders, _borderIdx, x);
            private int Xf(string x) => Get(_xfs, _xfIdx, x);

            /// <summary>numFmtId kode format (0 = Umum; kustom mulai 164).</summary>
            private int NumFmtId(string? code)
            {
                if (string.IsNullOrWhiteSpace(code) || code.Equals("General", StringComparison.OrdinalIgnoreCase)) return 0;
                if (BuiltInIds.TryGetValue(code, out int id)) return id;
                return 164 + Get(_numFmts, _numFmtIdx, code);
            }

            private static string BorderXml(int b)
            {
                string Side(string tag, int side) => SheetBorder.XmlName(SheetBorder.Get(b, side)) is { } st
                    ? $"<{tag} style=\"{st}\"><color indexed=\"64\"/></{tag}>" : $"<{tag}/>";
                return Side("left", SheetBorder.LEFT) + Side("right", SheetBorder.RIGHT) + Side("top", SheetBorder.TOP) + Side("bottom", SheetBorder.BOTTOM) + "<diagonal/>";
            }

            /// <summary>Indeks xf untuk gaya sel (0 = bawaan).</summary>
            public int Of(SheetStyle st)
            {
                if (st.IsDefault) return 0;
                if (_styleIdx.TryGetValue(st, out int known)) return known;
                var f = new StringBuilder();
                if (st.Bold) f.Append("<b/>");
                if (st.Italic) f.Append("<i/>");
                if (st.Strike) f.Append("<strike/>");
                if (st.Underline) f.Append("<u/>");
                f.Append("<sz val=\"11\"/><color theme=\"1\"/><name val=\"Calibri\"/><family val=\"2\"/>");
                int fontId = Font(f.ToString());
                int fillId = st.Fill != 0 ? Fill($"<patternFill patternType=\"solid\"><fgColor rgb=\"FF{st.Fill & 0xFFFFFF:X6}\"/><bgColor indexed=\"64\"/></patternFill>") : 0;
                string? h = st.Align switch { HAlign.LEFT => "left", HAlign.CENTER => "center", HAlign.RIGHT => "right", _ => null };
                string align = h != null ? $"<alignment horizontal=\"{h}\" vertical=\"center\"/>" : "";
                int numFmtId = NumFmtId(st.NumFmt);
                int borderId = st.Border != 0 ? Border(BorderXml(st.Border)) : 0;
                int xf = Xf($"<xf numFmtId=\"{numFmtId}\" fontId=\"{fontId}\" fillId=\"{fillId}\" borderId=\"{borderId}\" xfId=\"0\"" +
                    (numFmtId != 0 ? " applyNumberFormat=\"1\"" : "") + (fontId != 0 ? " applyFont=\"1\"" : "") + (fillId != 0 ? " applyFill=\"1\"" : "") +
                    (borderId != 0 ? " applyBorder=\"1\"" : "") + (align.Length > 0 ? $" applyAlignment=\"1\">{align}</xf>" : "/>"));
                return _styleIdx[st] = xf;
            }

            public string Xml() => XML +
                "<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">" +
                (_numFmts.Count > 0
                    ? $"<numFmts count=\"{_numFmts.Count}\">" + string.Concat(_numFmts.Select((x, i) => $"<numFmt numFmtId=\"{164 + i}\" formatCode=\"{Esc(x)}\"/>")) + "</numFmts>"
                    : "") +
                $"<fonts count=\"{_fonts.Count}\">" + string.Concat(_fonts.Select(x => $"<font>{x}</font>")) + "</fonts>" +
                $"<fills count=\"{_fills.Count}\">" + string.Concat(_fills.Select(x => $"<fill>{x}</fill>")) + "</fills>" +
                $"<borders count=\"{_borders.Count}\">" + string.Concat(_borders.Select(x => $"<border>{x}</border>")) + "</borders>" +
                "<cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs>" +
                $"<cellXfs count=\"{_xfs.Count}\">" + string.Concat(_xfs) + "</cellXfs>" +
                "<cellStyles count=\"1\"><cellStyle name=\"Normal\" xfId=\"0\" builtinId=\"0\"/></cellStyles>" +
                "</styleSheet>";
        }

        private static string Worksheet(IReadOnlyList<IReadOnlyList<string>> rows, ISet<int> boldRows, int cols,
            IReadOnlyDictionary<(int Row, int Column), (string Expression, object? Value)>? formulas,
            IReadOnlyDictionary<int, float>? colWidths, IReadOnlyList<CellRange>? merges,
            Func<int, int, SheetStyle?>? styleOf, StyleBook styles, bool selected = false)
        {
            var anchors = new HashSet<(int, int)>();
            if (merges != null) foreach (var m in merges) if (!m.IsSingle) anchors.Add((m.Top, m.Left));
            var sb = new StringBuilder();
            sb.Append(XML).Append("<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">");
            if (rows.Count > 0)
                sb.Append($"<dimension ref=\"A1:{ColumnName(cols - 1)}{rows.Count}\"/>");
            if (selected) sb.Append("<sheetViews><sheetView tabSelected=\"1\" workbookViewId=\"0\"/></sheetViews>");

            sb.Append("<cols>");
            if (colWidths != null)
            {
                // lebar dari editor (karakter Excel; 0 = disembunyikan) — sama dengan XlsxWriter.kt Android
                for (int c = 0; c < cols; c++)
                {
                    float w = colWidths.TryGetValue(c, out float cw) ? cw : SheetUnits.DEFAULT_COL_W / SheetUnits.DP_PER_CHAR;
                    if (w <= 0f) sb.Append($"<col min=\"{c + 1}\" max=\"{c + 1}\" width=\"0\" hidden=\"1\" customWidth=\"1\"/>");
                    else sb.Append($"<col min=\"{c + 1}\" max=\"{c + 1}\" width=\"{TrimNumber(Math.Round(w * 100) / 100.0)}\" customWidth=\"1\"/>");
                }
            }
            else for (int c = 0; c < cols; c++)
            {
                int maxLen = 14;
                if (rows.Count > 0)
                {
                    maxLen = rows.Max(r => c < r.Count && r[c] != null ? r[c].Length : 0);
                    maxLen = Math.Clamp(maxLen, 10, 40);
                }
                sb.Append($"<col min=\"{c + 1}\" max=\"{c + 1}\" width=\"{maxLen}\" customWidth=\"1\"/>");
            }
            sb.Append("</cols><sheetData>");

            for (int r = 0; r < rows.Count; r++)
            {
                var row = rows[r];
                sb.Append($"<row r=\"{r + 1}\">");
                bool bold = boldRows.Contains(r);
                for (int c = 0; c < cols; c++)
                {
                    string raw = c < row.Count ? row[c] ?? "" : "";
                    (string Expression, object? Value) formula = default;
                    bool hasFormula = formulas?.TryGetValue((r, c), out formula) == true;
                    bool anchor = anchors.Contains((r, c));
                    bool styled = styleOf != null ? styleOf(r, c) is { IsDefault: false } : anchor;
                    if (raw.Length == 0 && !hasFormula && !styled) continue;
                    string cellRef = $"{ColumnName(c)}{r + 1}";
                    // gaya sel editor (Android styleOf); tanpa itu: baris tebal, dan sel kiri-atas gabungan rata tengah
                    SheetStyle st = styleOf != null ? styleOf(r, c) ?? SheetStyle.Default : new SheetStyle(Bold: bold);
                    if (anchor && styleOf == null) st = st with { Align = HAlign.CENTER };
                    int xf = styles.Of(st);
                    string style = xf != 0 ? $" s=\"{xf}\"" : "";
                    if (raw.Length == 0 && !hasFormula) { sb.Append($"<c r=\"{cellRef}\"{style}/>"); continue; }
                    if (hasFormula)
                    {
                        // rumus tetap rumus di Excel/Sheets; nilai tersimpan = hasil terakhir (sama dengan XlsxWriter.kt Android)
                        string type = formula.Value switch { string => " t=\"str\"", bool => " t=\"b\"", _ => "" };
                        sb.Append($"<c r=\"{cellRef}\"{style}{type}><f>{Esc(formula.Expression!)}</f>");
                        switch (formula.Value)
                        {
                            case double d when !double.IsNaN(d) && !double.IsInfinity(d): sb.Append("<v>").Append(TrimNumber(d)).Append("</v>"); break;
                            case string text: sb.Append("<v>").Append(Esc(text)).Append("</v>"); break;
                            case bool b: sb.Append("<v>").Append(b ? "1" : "0").Append("</v>"); break;
                        }
                        sb.Append("</c>");
                        continue;
                    }
                    // sel bergaya Teks (@) tetap teks; bilangan bulat 16+ angka (NIK, nomor rekening) juga, karena Excel hanya
                    // menyimpan 15 angka penting dan angka terakhirnya berubah jadi 0
                    double? numeric = st.NumFmt == "@" ? null : ParseNumber(raw);
                    if (numeric is double big && Math.Abs(big) >= 1e15 && raw.IndexOfAny(new[] { 'E', 'e' }) < 0) numeric = null;
                    if (numeric.HasValue)
                        sb.Append($"<c r=\"{cellRef}\"{style}><v>{TrimNumber(numeric.Value)}</v></c>");
                    else
                        sb.Append($"<c r=\"{cellRef}\"{style} t=\"inlineStr\"><is><t xml:space=\"preserve\">{Esc(raw)}</t></is></c>");
                }
                sb.Append("</row>");
            }
            sb.Append("</sheetData>");
            var ms = merges?.Where(m => !m.IsSingle).ToList();
            if (ms is { Count: > 0 })
            {
                sb.Append($"<mergeCells count=\"{ms.Count}\">");
                foreach (var m in ms) sb.Append($"<mergeCell ref=\"{m.Ref()}\"/>");
                sb.Append("</mergeCells>");
            }
            sb.Append("</worksheet>");
            return sb.ToString();
        }

        /// <summary>Angka sel teks: aturan yang sama dengan mesin rumus editor (<see cref="SheetNumber.Parse"/>).</summary>
        private static double? ParseNumber(string raw) => SheetNumber.Parse(raw);

        /// <summary>Teks rumus untuk berkas .xlsx (excelFormula Android): tanpa "=", nama fungsi kapital, AVG → AVERAGE, pemisah ";" → ",".</summary>
        public static string ExcelFormula(string f)
        {
            string e = f.Trim();
            if (e.StartsWith('=')) e = e[1..].Trim();
            if (e.Contains('"')) return e;
            return System.Text.RegularExpressions.Regex.Replace(e.ToUpperInvariant().Replace(';', ','), @"\bAVG\(", "AVERAGE(");
        }

        private static string TrimNumber(double v) => v.ToString("R", CultureInfo.InvariantCulture);

        public static string ColumnName(int index)
        {
            int n = index + 1;
            var sb = new StringBuilder();
            while (n > 0)
            {
                int rem = (n - 1) % 26;
                sb.Insert(0, (char)('A' + rem));
                n = (n - 1) / 26;
            }
            return sb.ToString();
        }

        private static string Esc(string s)
        {
            var sb = new StringBuilder(s.Length + 16);
            foreach (char c in s)
            {
                if (c == '&') sb.Append("&amp;");
                else if (c == '<') sb.Append("&lt;");
                else if (c == '>') sb.Append("&gt;");
                else if (c == '"') sb.Append("&quot;");
                else if (c < 32 && c != '\t' && c != '\n' && c != '\r') sb.Append(' ');
                else sb.Append(c);
            }
            return sb.ToString();
        }
    }
}
