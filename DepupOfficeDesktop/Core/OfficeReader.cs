using System;
using System.Collections.Generic;
using System.IO;
using System.Globalization;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Xml;

namespace DepupOfficeDesktop.Core
{
    /// <summary>
    /// Porting dari OfficeReader.kt:
    /// Pembaca ringan untuk dokumen Office (.docx / .xlsx) dan CSV tanpa library pihak ketiga.
    /// </summary>
    public static class OfficeReader
    {
        public record Paragraph(string Text, bool Bold = false, bool Italic = false, int Align = 0);
        public record Sheet(string Name, List<List<string>> Rows, HashSet<int> BoldRows)
        {
            /// <summary>Sel gabungan (&lt;mergeCell&gt;), sudah dibatasi ke baris yang ada.</summary>
            public List<CellRange> Merges { get; init; } = new();
            /// <summary>Lebar kolom khusus dalam dp (satuan Android; 0 = disembunyikan). Kolom bawaan tidak tercatat.</summary>
            public Dictionary<int, float> ColW { get; init; } = new();
            /// <summary>Gaya sel dari styles.xml (hanya yang bukan bawaan). Kosong = berkas tanpa gaya.</summary>
            public Dictionary<(int Row, int Col), SheetStyle> Styles { get; init; } = new();
        }

        // ================= DOCX =================
        public static List<Paragraph> ReadDocx(string filePath)
        {
            var entries = ReadZip(filePath, name => name == "word/document.xml");
            if (!entries.TryGetValue("word/document.xml", out byte[]? xml))
                return new List<Paragraph>();
            return ParseDocx(xml);
        }

        public static string ReadDocxText(string filePath)
            => string.Join("\n\n", ReadDocx(filePath).Select(p => p.Text));

        private static List<Paragraph> ParseDocx(byte[] data)
        {
            var outList = new List<Paragraph>();
            try
            {
                using var ms = new MemoryStream(data);
                using var r = XmlReader.Create(ms, new XmlReaderSettings { DtdProcessing = DtdProcessing.Ignore });

                bool inParagraph = false;
                bool inText = false;
                bool bold = false;
                bool italic = false;
                int align = 0;
                var text = new StringBuilder();

                while (r.Read())
                {
                    if (r.NodeType == XmlNodeType.Element)
                    {
                        string local = r.LocalName.ToLowerInvariant();
                        bool empty = r.IsEmptyElement;
                        switch (local)
                        {
                            case "p":
                                inParagraph = true;
                                bold = false;
                                italic = false;
                                align = 0;
                                text.Clear();
                                if (empty) inParagraph = false;
                                break;
                            case "b":
                                if (inParagraph) bold = !IsOff(r.GetAttribute("w:val") ?? r.GetAttribute("val"));
                                break;
                            case "i":
                                if (inParagraph) italic = !IsOff(r.GetAttribute("w:val") ?? r.GetAttribute("val"));
                                break;
                            case "jc":
                                if (inParagraph)
                                {
                                    string val = (r.GetAttribute("w:val") ?? r.GetAttribute("val") ?? "").ToLowerInvariant();
                                    align = val switch
                                    {
                                        "center" => 1,
                                        "right" or "end" => 2,
                                        "both" or "justify" => 3,
                                        _ => 0
                                    };
                                }
                                break;
                            case "t":
                                if (!empty) inText = true;
                                break;
                            case "br" or "cr":
                                if (inParagraph) text.Append('\n');
                                break;
                            case "tab":
                                if (inParagraph) text.Append('\t');
                                break;
                        }
                    }
                    else if (r.NodeType == XmlNodeType.Text || r.NodeType == XmlNodeType.SignificantWhitespace || r.NodeType == XmlNodeType.Whitespace)
                    {
                        if (inParagraph && inText)
                            text.Append(r.Value);
                    }
                    else if (r.NodeType == XmlNodeType.EndElement)
                    {
                        string local = r.LocalName.ToLowerInvariant();
                        if (local == "t") inText = false;
                        else if (local == "p")
                        {
                            if (inParagraph)
                            {
                                string val = text.ToString().Trim();
                                if (!string.IsNullOrEmpty(val))
                                    outList.Add(new Paragraph(val, bold, italic, align));
                                if (outList.Count >= 800) return outList;
                            }
                            inParagraph = false;
                            inText = false;
                        }
                    }
                }
            }
            catch { }
            return outList;
        }

        private static bool IsOff(string? val)
            => val == "0" || string.Equals(val, "false", StringComparison.OrdinalIgnoreCase) || string.Equals(val, "off", StringComparison.OrdinalIgnoreCase);

        // ================= XLSX =================
        public static Sheet? ReadXlsx(string filePath, bool preserveFormulas = false)
        {
            var entries = ReadZip(filePath, name =>
                name == "xl/workbook.xml" ||
                name == "xl/sharedStrings.xml" ||
                name == "xl/styles.xml" ||
                (name.StartsWith("xl/worksheets/sheet") && name.EndsWith(".xml")));

            string? sheetEntry = entries.Keys
                .Where(k => k.StartsWith("xl/worksheets/sheet") && k.EndsWith(".xml"))
                .OrderBy(k => k)
                .FirstOrDefault();

            if (sheetEntry == null) return null;

            var shared = entries.TryGetValue("xl/sharedStrings.xml", out byte[]? ss) ? ParseSharedStrings(ss) : new List<string>();
            string sheetName = entries.TryGetValue("xl/workbook.xml", out byte[]? wb) ? (ParseSheetName(wb) ?? "Sheet1") : "Sheet1";
            var merges = new List<CellRange>();
            var colW = new Dictionary<int, float>();
            var xfs = entries.TryGetValue("xl/styles.xml", out byte[]? st) ? ParseStyles(st) : new List<SheetStyle>();
            var styleMap = new Dictionary<(int Row, int Col), SheetStyle>();
            var rows = ParseWorksheet(entries[sheetEntry], shared, preserveFormulas, merges, colW, xfs, styleMap);
            // seperti XlsxBookReader.kt: kolom sampai ujung kanan gabungan, gabungan di bawah baris terakhir dibuang
            merges.RemoveAll(m => m.Top >= Math.Max(1, rows.Count));
            int width = rows.Count > 0 ? rows[0].Count : 0;
            foreach (var m in merges) width = Math.Max(width, m.Right + 1);
            if (rows.Count == 0 && merges.Count > 0) rows.Add(new List<string>());
            foreach (var row in rows) while (row.Count < width) row.Add("");
            foreach (var k in colW.Keys.Where(c => c >= width + 64).ToList()) colW.Remove(k);
            // berkas bergaya: gaya sel apa adanya (seperti Android). Tanpa gaya sama sekali: baris pertama dianggap judul (lama)
            var bold = styleMap.Count > 0 ? new HashSet<int>() : new HashSet<int> { 0 };
            return new Sheet(sheetName, rows, bold) { Merges = merges, ColW = colW, Styles = styleMap };
        }

        private static List<string> ParseSharedStrings(byte[] data)
        {
            var outList = new List<string>();
            try
            {
                using var ms = new MemoryStream(data);
                using var r = XmlReader.Create(ms, new XmlReaderSettings { DtdProcessing = DtdProcessing.Ignore });
                bool inSi = false, inText = false;
                var sb = new StringBuilder();
                while (r.Read())
                {
                    if (r.NodeType == XmlNodeType.Element)
                    {
                        string local = r.LocalName.ToLowerInvariant();
                        if (local == "si") { inSi = true; sb.Clear(); if (r.IsEmptyElement) { inSi = false; outList.Add(""); } }
                        else if (local == "t" && inSi && !r.IsEmptyElement) inText = true;
                    }
                    else if ((r.NodeType == XmlNodeType.Text || r.NodeType == XmlNodeType.Whitespace || r.NodeType == XmlNodeType.SignificantWhitespace) && inSi && inText)
                    {
                        sb.Append(r.Value);
                    }
                    else if (r.NodeType == XmlNodeType.EndElement)
                    {
                        string local = r.LocalName.ToLowerInvariant();
                        if (local == "t") inText = false;
                        else if (local == "si") { inSi = false; outList.Add(sb.ToString()); }
                    }
                }
            }
            catch { }
            return outList;
        }

        private static string? ParseSheetName(byte[] data)
        {
            try
            {
                using var ms = new MemoryStream(data);
                using var r = XmlReader.Create(ms, new XmlReaderSettings { DtdProcessing = DtdProcessing.Ignore });
                while (r.Read())
                {
                    if (r.NodeType == XmlNodeType.Element && r.LocalName.Equals("sheet", StringComparison.OrdinalIgnoreCase))
                    {
                        string? name = r.GetAttribute("name");
                        if (!string.IsNullOrWhiteSpace(name)) return name;
                    }
                }
            }
            catch { }
            return null;
        }

        /// <summary>
        /// cellXfs styles.xml → gaya sel (Android XlsxBookReader.readStyles): font tebal/miring/garis bawah/coret, isi pola
        /// padat berwarna rgb, perataan mendatar. Warna tema/indeks tidak dipetakan (isi dianggap tanpa warna).
        /// </summary>
        private static List<SheetStyle> ParseStyles(byte[] data)
        {
            var fonts = new List<SheetStyle>();
            var fills = new List<int>();
            var xfs = new List<SheetStyle>();
            try
            {
                using var ms = new MemoryStream(data);
                using var r = XmlReader.Create(ms, new XmlReaderSettings { DtdProcessing = DtdProcessing.Ignore });
                string section = "";
                SheetStyle? font = null;
                bool inFill = false, solid = false; int fillColor = 0;
                int xfFont = -1, xfFill = 0, xfAlign = HAlign.AUTO; bool inXf = false;
                static bool On(string? v) => v != "0" && v != "false";
                void FinishXf()
                {
                    var f = xfFont >= 0 && xfFont < fonts.Count ? fonts[xfFont] : SheetStyle.Default;
                    xfs.Add(f with { Align = xfAlign, Fill = xfFill >= 0 && xfFill < fills.Count ? fills[xfFill] : 0 });
                    inXf = false;
                }
                while (r.Read())
                {
                    if (r.NodeType == XmlNodeType.Element)
                    {
                        string n = r.LocalName;
                        bool empty = r.IsEmptyElement;
                        switch (n)
                        {
                            case "fonts": case "fills": case "cellXfs": case "cellStyleXfs": case "borders": case "dxfs": section = n; break;
                            case "font" when section == "fonts": font = SheetStyle.Default; if (empty) { fonts.Add(font.Value); font = null; } break;
                            case "b" when font != null: font = font.Value with { Bold = On(r.GetAttribute("val")) }; break;
                            case "i" when font != null: font = font.Value with { Italic = On(r.GetAttribute("val")) }; break;
                            case "u" when font != null: font = font.Value with { Underline = r.GetAttribute("val") != "none" }; break;
                            case "strike" when font != null: font = font.Value with { Strike = On(r.GetAttribute("val")) }; break;
                            case "fill" when section == "fills": inFill = true; solid = false; fillColor = 0; if (empty) { fills.Add(0); inFill = false; } break;
                            case "patternFill" when inFill: solid = r.GetAttribute("patternType") is { } pt && pt != "none" && pt != "gray125"; break;
                            case "fgColor" when inFill:
                                if (r.GetAttribute("rgb") is { Length: >= 6 } rgb && int.TryParse(rgb[^6..], NumberStyles.HexNumber, CultureInfo.InvariantCulture, out int c))
                                    fillColor = unchecked((int)0xFF000000) | c;
                                break;
                            case "xf" when section == "cellXfs":
                                inXf = true;
                                xfFont = int.TryParse(r.GetAttribute("fontId"), out int fi) ? fi : 0;
                                xfFill = int.TryParse(r.GetAttribute("fillId"), out int li) ? li : 0;
                                xfAlign = HAlign.AUTO;
                                if (empty) FinishXf();
                                break;
                            case "alignment" when inXf:
                                xfAlign = r.GetAttribute("horizontal") switch { "left" => HAlign.LEFT, "center" or "centerContinuous" => HAlign.CENTER, "right" => HAlign.RIGHT, _ => HAlign.AUTO };
                                break;
                        }
                    }
                    else if (r.NodeType == XmlNodeType.EndElement)
                    {
                        switch (r.LocalName)
                        {
                            case "font" when font != null: fonts.Add(font.Value); font = null; break;
                            case "fill" when inFill: fills.Add(solid ? fillColor : 0); inFill = false; break;
                            case "xf" when inXf && section == "cellXfs": FinishXf(); break;
                            case "cellXfs": return xfs;
                        }
                    }
                }
            }
            catch { }
            return xfs;
        }

        private static List<List<string>> ParseWorksheet(byte[] data, List<string> shared, bool preserveFormulas,
            List<CellRange>? merges = null, Dictionary<int, float>? colW = null,
            List<SheetStyle>? xfs = null, Dictionary<(int Row, int Col), SheetStyle>? styleMap = null)
        {
            var cells = new Dictionary<int, Dictionary<int, string>>();
            int maxRow = -1, maxCol = -1;
            try
            {
                using var ms = new MemoryStream(data);
                using var r = XmlReader.Create(ms, new XmlReaderSettings { DtdProcessing = DtdProcessing.Ignore });
                int row = -1, col = -1;
                string cellType = "";
                bool inValue = false, inInline = false, inFormula = false;
                var val = new StringBuilder();
                var formula = new StringBuilder();

                while (r.Read())
                {
                    if (r.NodeType == XmlNodeType.Element)
                    {
                        string local = r.LocalName.ToLowerInvariant();
                        bool empty = r.IsEmptyElement;
                        switch (local)
                        {
                            case "col" when colW != null:
                            {
                                int mn = (int.TryParse(r.GetAttribute("min"), out int a) ? a : 1) - 1;
                                int mx = Math.Min((int.TryParse(r.GetAttribute("max"), out int b) ? b : mn + 1) - 1, mn + 4096);
                                bool hidden = r.GetAttribute("hidden") is "1" or "true";
                                bool custom = r.GetAttribute("customWidth") is "1" or "true";
                                bool hasW = float.TryParse(r.GetAttribute("width"), NumberStyles.Float, CultureInfo.InvariantCulture, out float w);
                                for (int c = Math.Max(0, mn); c <= mx && c < 16_384; c++)
                                {
                                    if (hidden) colW[c] = 0f;
                                    else if (hasW && (custom || Math.Abs(w - SheetUnits.EXCEL_DEFAULT_CHARS) > 0.6f)) colW[c] = w * SheetUnits.DP_PER_CHAR;
                                }
                                break;
                            }
                            case "mergecell" when merges != null:
                                if (CellRange.Parse(r.GetAttribute("ref")) is { IsSingle: false } mg) merges.Add(mg);
                                break;
                            case "row":
                                row = int.TryParse(r.GetAttribute("r"), out int rr) ? rr - 1 : row + 1;
                                col = -1;
                                break;
                            case "c":
                                cellType = r.GetAttribute("t") ?? "";
                                string? cellRef = r.GetAttribute("r");
                                col = cellRef != null ? ColumnIndex(cellRef) : col + 1;
                                val.Clear();
                                formula.Clear();
                                // gaya sel (juga sel kosong bergaya, mis. isi warna): dicatat di tag awal karena <c/> tanpa tag akhir
                                if (styleMap != null && xfs != null && row >= 0 && col >= 0 && int.TryParse(r.GetAttribute("s"), out int si)
                                    && si > 0 && si < xfs.Count && !xfs[si].IsDefault)
                                {
                                    styleMap[(row, col)] = xfs[si];
                                    if (row > maxRow) maxRow = row;
                                    if (col > maxCol) maxCol = col;
                                }
                                break;
                            case "f":
                                // rumus array tidak bisa disunting sel-per-sel: diimpor sebagai nilai (XlsxBookReader.kt)
                                inFormula = preserveFormulas && !empty && r.GetAttribute("t") != "array";
                                break;
                            case "v":
                                if (!empty) inValue = true;
                                break;
                            case "is":
                                if (!empty) inInline = true;
                                break;
                            case "t":
                                if (inInline && !empty) inValue = true;
                                break;
                        }
                    }
                    else if (r.NodeType is XmlNodeType.Text or XmlNodeType.Whitespace or XmlNodeType.SignificantWhitespace)
                    {
                        if (inValue) val.Append(r.Value);
                        else if (inFormula) formula.Append(r.Value);
                    }
                    else if (r.NodeType == XmlNodeType.EndElement)
                    {
                        string local = r.LocalName.ToLowerInvariant();
                        switch (local)
                        {
                            case "f":
                                inFormula = false;
                                break;
                            case "v":
                                inValue = false;
                                break;
                            case "t":
                                if (inInline) inValue = false;
                                break;
                            case "is":
                                inInline = false;
                                break;
                            case "c":
                                if (row >= 0 && col >= 0)
                                {
                                    string text = val.ToString();
                                    if (cellType == "s" && int.TryParse(text.Trim(), out int sIdx) && sIdx >= 0 && sIdx < shared.Count)
                                        text = shared[sIdx];
                                    // hanya rumus yang dihitung mesin DepUp (sama dengan Android); lainnya tetap nilai tersimpannya
                                    if (formula.Length > 0 && FormulaEngine.Supported(formula.ToString())) text = "=" + formula;
                                    if (!string.IsNullOrEmpty(text))
                                    {
                                        if (!cells.TryGetValue(row, out var rowMap))
                                        {
                                            rowMap = new Dictionary<int, string>();
                                            cells[row] = rowMap;
                                        }
                                        rowMap[col] = text;
                                        if (row > maxRow) maxRow = row;
                                        if (col > maxCol) maxCol = col;
                                    }
                                }
                                break;
                        }
                    }
                }
            }
            catch { }

            if (maxRow < 0 || maxCol < 0) return new List<List<string>>();
            if (maxRow >= 1_048_576 || maxCol >= 16_384 || (maxRow + 1L) * (maxCol + 1L) > 2_000_000)
                throw new InvalidDataException("Rentang spreadsheet terlalu besar untuk dibuka di editor.");
            var outRows = new List<List<string>>(maxRow + 1);
            for (int r = 0; r <= maxRow; r++)
            {
                cells.TryGetValue(r, out var src);
                var rowList = new List<string>(maxCol + 1);
                for (int c = 0; c <= maxCol; c++)
                    rowList.Add(src != null && src.TryGetValue(c, out string? v) ? v : "");
                outRows.Add(rowList);
            }
            return outRows;
        }

        private static int ColumnIndex(string cellRef)
        {
            int n = 0;
            foreach (char ch in cellRef)
            {
                if (ch is >= 'A' and <= 'Z') n = n * 26 + (ch - 'A' + 1);
                else if (ch is >= 'a' and <= 'z') n = n * 26 + (ch - 'a' + 1);
                else break;
            }
            return Math.Max(0, n - 1);
        }

        // ================= CSV =================
        public static Sheet ReadCsv(string filePath)
        {
            string text = File.ReadAllText(filePath);
            var rows = ParseCsv(text, DetectSeparator(text));
            return new Sheet("Sheet1", rows, new HashSet<int> { 0 });
        }

        private static char DetectSeparator(string text)
        {
            int commas = 0, semicolons = 0, tabs = 0, records = 0;
            bool quoted = false;
            foreach (char value in text)
            {
                if (value == '"') quoted = !quoted;
                if (quoted) continue;
                if (value == ',') commas++;
                else if (value == ';') semicolons++;
                else if (value == '\t') tabs++;
                else if (value == '\n' && ++records >= 5) break;
            }
            if (tabs > commas && tabs > semicolons) return '\t';
            return semicolons > commas ? ';' : ',';
        }

        private static List<List<string>> ParseCsv(string text, char sep)
        {
            var rows = new List<List<string>>();
            var row = new List<string>();
            var cell = new StringBuilder();
            bool quoted = false;
            bool hasField = false;
            int i = 0;
            while (i < text.Length)
            {
                char c = text[i];
                if (quoted && c == '"' && i + 1 < text.Length && text[i + 1] == '"')
                {
                    cell.Append('"');
                    i++;
                }
                else if (c == '"')
                {
                    hasField = true;
                    quoted = !quoted;
                }
                else if (!quoted && c == sep)
                {
                    row.Add(cell.ToString());
                    cell.Clear();
                }
                else if (!quoted && (c == '\n' || c == '\r'))
                {
                    if (c == '\r' && i + 1 < text.Length && text[i + 1] == '\n') i++;
                    row.Add(cell.ToString());
                    cell.Clear();
                    rows.Add(new List<string>(row));
                    row.Clear();
                    hasField = false;
                }
                else
                {
                    cell.Append(c);
                }
                i++;
            }
            if (cell.Length > 0 || row.Count > 0 || hasField)
            {
                row.Add(cell.ToString());
                rows.Add(new List<string>(row));
            }
            return rows;
        }

        private static Dictionary<string, byte[]> ReadZip(string filePath, Func<string, bool> wanted)
        {
            var outMap = new Dictionary<string, byte[]>();
            try
            {
                using var fs = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
                using var zip = new ZipArchive(fs, ZipArchiveMode.Read);
                long total = 0;
                foreach (var entry in zip.Entries)
                {
                    string name = entry.FullName.Replace('\\', '/');
                    if (wanted(name) && entry.Length < 12L * 1024 * 1024)
                    {
                        using var s = entry.Open();
                        using var ms = new MemoryStream();
                        s.CopyTo(ms);
                        byte[] data = ms.ToArray();
                        total += data.Length;
                        if (total <= 24L * 1024 * 1024)
                            outMap[name] = data;
                    }
                }
            }
            catch { }
            return outMap;
        }
    }
}
