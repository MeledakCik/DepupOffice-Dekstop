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
    /// Porting dari XlsxWriter.kt:
    /// Penulis .xlsx mini tanpa library pihak ketiga: satu sheet, teks + angka, header tebal.
    /// </summary>
    public static class XlsxWriter
    {
        private const string XML = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>";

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
        {
            boldRows ??= new HashSet<int> { 0 };
            string safeName = string.IsNullOrWhiteSpace(sheetName) ? "Sheet1" : sheetName.Trim();
            if (safeName.Length > 31) safeName = safeName.Substring(0, 31);
            safeName = Regex.Replace(safeName, @"[\/*?\[\]:]", "_");

            int maxCols = rows.Count > 0 ? rows.Max(r => r.Count) : 0;
            int cols = Math.Max(1, columnCount > 0 ? columnCount : maxCols);

            using var fs = new FileStream(outPath, FileMode.Create, FileAccess.ReadWrite, FileShare.None);
            using var zip = new ZipArchive(fs, ZipArchiveMode.Create, leaveOpen: false);

            void Put(string name, string text)
            {
                var entry = zip.CreateEntry(name, CompressionLevel.Optimal);
                using var s = entry.Open();
                byte[] bytes = Encoding.UTF8.GetBytes(text);
                s.Write(bytes, 0, bytes.Length);
            }

            Put("[Content_Types].xml", ContentTypes());
            Put("_rels/.rels", RootRels());
            Put("xl/workbook.xml", Workbook(safeName));
            Put("xl/_rels/workbook.xml.rels", WorkbookRels());
            // lembar ditulis dulu: gaya (font/isi/xf) dikumpulkan sesuai kebutuhan, lalu styles.xml
            var styles = new StyleBook();
            string sheetXml = Worksheet(rows, boldRows, cols, formulas, colWidths, merges, styleOf, styles);
            Put("xl/styles.xml", styles.Xml());
            Put("xl/worksheets/sheet1.xml", sheetXml);
        }

        private static string ContentTypes() => XML +
            "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">" +
            "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>" +
            "<Default Extension=\"xml\" ContentType=\"application/xml\"/>" +
            "<Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>" +
            "<Override PartName=\"/xl/worksheets/sheet1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>" +
            "<Override PartName=\"/xl/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml\"/>" +
            "</Types>";

        private static string RootRels() => XML +
            "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
            "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.xml\"/>" +
            "</Relationships>";

        private static string Workbook(string sheetName) => XML +
            "<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" " +
            "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">" +
            $"<sheets><sheet name=\"{Esc(sheetName)}\" sheetId=\"1\" r:id=\"rId1\"/></sheets>" +
            "</workbook>";

        private static string WorkbookRels() => XML +
            "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
            "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet1.xml\"/>" +
            "<Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/>" +
            "</Relationships>";

        /// <summary>
        /// Daftar gaya buku kerja (Android XlsxWriter.Styles): font, isi, dan xf dibuat sesuai kebutuhan. xf 0 = biasa,
        /// xf 1 = tebal (seperti Android), gaya lain menyusul.
        /// </summary>
        private sealed class StyleBook
        {
            private readonly List<string> _fonts = new(), _fills = new(), _xfs = new();
            private readonly Dictionary<string, int> _fontIdx = new(), _fillIdx = new(), _xfIdx = new();
            private readonly Dictionary<SheetStyle, int> _styleIdx = new();

            public StyleBook()
            {
                Font("<sz val=\"11\"/><color theme=\"1\"/><name val=\"Calibri\"/><family val=\"2\"/>");
                Font("<b/><sz val=\"11\"/><color theme=\"1\"/><name val=\"Calibri\"/><family val=\"2\"/>");
                Fill("<patternFill patternType=\"none\"/>");
                Fill("<patternFill patternType=\"gray125\"/>");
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
            private int Xf(string x) => Get(_xfs, _xfIdx, x);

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
                int xf = Xf($"<xf numFmtId=\"0\" fontId=\"{fontId}\" fillId=\"{fillId}\" borderId=\"0\" xfId=\"0\"" +
                    (fontId != 0 ? " applyFont=\"1\"" : "") + (fillId != 0 ? " applyFill=\"1\"" : "") +
                    (align.Length > 0 ? $" applyAlignment=\"1\">{align}</xf>" : "/>"));
                return _styleIdx[st] = xf;
            }

            public string Xml() => XML +
                "<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">" +
                $"<fonts count=\"{_fonts.Count}\">" + string.Concat(_fonts.Select(x => $"<font>{x}</font>")) + "</fonts>" +
                $"<fills count=\"{_fills.Count}\">" + string.Concat(_fills.Select(x => $"<fill>{x}</fill>")) + "</fills>" +
                "<borders count=\"1\"><border><left/><right/><top/><bottom/><diagonal/></border></borders>" +
                "<cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs>" +
                $"<cellXfs count=\"{_xfs.Count}\">" + string.Concat(_xfs) + "</cellXfs>" +
                "<cellStyles count=\"1\"><cellStyle name=\"Normal\" xfId=\"0\" builtinId=\"0\"/></cellStyles>" +
                "</styleSheet>";
        }

        private static string Worksheet(IReadOnlyList<IReadOnlyList<string>> rows, ISet<int> boldRows, int cols,
            IReadOnlyDictionary<(int Row, int Column), (string Expression, object? Value)>? formulas,
            IReadOnlyDictionary<int, float>? colWidths, IReadOnlyList<CellRange>? merges,
            Func<int, int, SheetStyle?>? styleOf, StyleBook styles)
        {
            var anchors = new HashSet<(int, int)>();
            if (merges != null) foreach (var m in merges) if (!m.IsSingle) anchors.Add((m.Top, m.Left));
            var sb = new StringBuilder();
            sb.Append(XML).Append("<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">");
            if (rows.Count > 0)
                sb.Append($"<dimension ref=\"A1:{ColumnName(cols - 1)}{rows.Count}\"/>");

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
                    double? numeric = ParseNumber(raw);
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

        private static double? ParseNumber(string raw)
        {
            string s = raw.Trim();
            if (string.IsNullOrEmpty(s)) return null;
            s = Regex.Replace(s, @"(?i)\bRp\b|\bIDR\b", "").Replace("$", "").Replace("€", "").Trim();
            if (string.IsNullOrEmpty(s) || !s.Any(char.IsDigit)) return null;
            if (!Regex.IsMatch(s, @"^[+\-0-9.,\s]+$")) return null;
            string compact = Regex.Replace(s, @"\s+", "");
            if (compact.Length > 1 && compact.StartsWith("0") && !compact.StartsWith("0.") && !compact.StartsWith("0,"))
                return null;

            string normalized;
            if (compact.Contains('.') && compact.Contains(','))
                normalized = compact.Replace(".", "").Replace(',', '.');
            else if (compact.Count(ch => ch == ',') == 1 && compact.Substring(compact.IndexOf(',') + 1).Length is >= 1 and <= 2)
                normalized = compact.Replace(',', '.');
            else if (compact.Count(ch => ch == '.') == 1 && compact.Substring(compact.IndexOf('.') + 1).Length is >= 1 and <= 2)
                normalized = compact;
            else
                normalized = compact.Replace(".", "").Replace(",", "");

            return double.TryParse(normalized, NumberStyles.Float, CultureInfo.InvariantCulture, out double v) ? v : null;
        }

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
