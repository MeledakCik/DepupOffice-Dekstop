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
            /// <summary>
            /// Rumus yang tidak dihitung mesin DepUp (rujukan lembar lain, fungsi yang belum ada): selnya berisi nilai
            /// tersimpan, teks rumus aslinya (tanpa "=") ada di sini agar ditulis lagi apa adanya saat berkas disimpan.
            /// </summary>
            public Dictionary<(int Row, int Col), string> KeptFormulas { get; init; } = new();
            /// <summary>Tinggi baris khusus (pt, customHeight); 0 = baris disembunyikan. Baris lain setinggi isinya.</summary>
            public Dictionary<int, float> RowH { get; init; } = new();
            /// <summary>Baris / kolom beku (freeze panes) di kiri-atas lembar.</summary>
            public int FreezeRows { get; init; }
            public int FreezeCols { get; init; }
            /// <summary>Rentang saringan otomatis (AutoFilter): baris pertama = judul kolom. null = tanpa saringan.</summary>
            public CellRange? FilterRange { get; init; }
            /// <summary>Nilai yang ditampilkan saringan per kolom (indeks kolom lembar; "" = sel kosong). Kolom tanpa entri = semua.</summary>
            public Dictionary<int, HashSet<string>> FilterShown { get; init; } = new();
            /// <summary>Baris data yang sedang disembunyikan saringan (bukan disembunyikan manual).</summary>
            public HashSet<int> FilterHidden { get; init; } = new();
            /// <summary>Lembar disembunyikan di Excel (state="hidden").</summary>
            public bool Hidden { get; init; }
            /// <summary>Pemisah kolom CSV asal (',' ';' atau tab); '\0' bila bukan CSV.</summary>
            public char CsvSeparator { get; init; }
        }

        /// <summary>Buku kerja .xlsx: semua lembar kerja dalam urutan tab Excel.</summary>
        public sealed record Book(List<Sheet> Sheets)
        {
            /// <summary>Isi berkas yang tidak dipertahankan editor (hilang bila berkas asli ditimpa), untuk peringatan simpan.</summary>
            public SortedSet<string> Unsupported { get; init; } = new(StringComparer.Ordinal);
            /// <summary>Lembar yang tidak bisa dimuat (rusak / terlalu besar). Menimpa berkas akan menghilangkannya.</summary>
            public List<string> Skipped { get; init; } = new();
            /// <summary>Huruf bawaan buku kerja (font 0 di styles.xml): sel tanpa jenis/ukuran huruf sendiri memakainya.</summary>
            public string FontName { get; init; } = "Calibri";
            public float FontSize { get; init; } = 11f;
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
            catch (Exception ex) { AppLog.Write("Teks dokumen Word tidak terbaca utuh", ex); }
            return outList;
        }

        private static bool IsOff(string? val)
            => val == "0" || string.Equals(val, "false", StringComparison.OrdinalIgnoreCase) || string.Equals(val, "off", StringComparison.OrdinalIgnoreCase);

        // ================= XLSX =================

        /// <summary>Lembar pertama buku kerja (tab paling kiri di Excel). Semua lembar: <see cref="ReadXlsxBook"/>.</summary>
        public static Sheet? ReadXlsx(string filePath, bool preserveFormulas = false)
            => ReadBook(filePath, preserveFormulas, firstOnly: true, editing: false)?.Sheets.FirstOrDefault();

        /// <summary>
        /// Semua lembar kerja untuk editor, dalam urutan tab Excel (workbook.xml) dengan nama aslinya: rumus dipertahankan,
        /// dan angka ditulis sebagai teks yang terbaca bernilai sama (<see cref="SheetNumber.FromInvariant"/>). null = bukan
        /// .xlsx yang terbaca. Lembar yang tidak bisa dimuat ada di <see cref="Book.Skipped"/>, isi berkas yang tidak
        /// dipertahankan editor di <see cref="Book.Unsupported"/>.
        /// </summary>
        public static Book? ReadXlsxBook(string filePath) => ReadBook(filePath, preserveFormulas: true, firstOnly: false, editing: true);

        private const long MaxPartBytes = 32L << 20;     // satu bagian XML di dalam .xlsx
        private const long MaxBookBytes = 96L << 20;     // semua bagian yang dibaca
        private const long MaxBookCells = 4_000_000;     // sel (padat) semua lembar di editor

        // isi gaya per xf yang tidak bisa ditulis ulang editor (lihat ParseStyles)
        private const int LossNumFmt = 1, LossBorder = 2, LossFont = 4, LossAlign = 8, LossFill = 16;
        private const string LabelNumFmt = "format angka khusus yang tidak dikenali";

        private sealed record SheetEntry(string Name, string? RelId, bool Hidden);
        private sealed record Rel(string Target, string Type);

        // rentang lembar melebihi batas editor: tetap InvalidDataException bagi pemanggil lama, ditandai agar bisa dibedakan dari zip rusak
        private const string TooLargeKey = "DepupSheetTooLarge";
        private static InvalidDataException TooLarge()
        {
            var ex = new InvalidDataException("Rentang spreadsheet terlalu besar untuk dibuka di editor.");
            ex.Data[TooLargeKey] = true;
            return ex;
        }
        private static bool IsTooLarge(Exception ex) => ex is InvalidDataException && ex.Data.Contains(TooLargeKey);

        private static Book? ReadBook(string filePath, bool preserveFormulas, bool firstOnly, bool editing)
        {
            try
            {
                using var fs = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
                using var zip = new ZipArchive(fs, ZipArchiveMode.Read);
                return ReadBook(zip, preserveFormulas, firstOnly, editing);
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or NotSupportedException or ArgumentException
                                       || (ex is InvalidDataException && !IsTooLarge(ex)))
            {
                return null;   // bukan zip / rusak / tidak bisa dibuka
            }
        }

        private static Book? ReadBook(ZipArchive zip, bool preserveFormulas, bool firstOnly, bool editing)
        {
            var parts = new Dictionary<string, ZipArchiveEntry>(StringComparer.OrdinalIgnoreCase);
            foreach (var e in zip.Entries) parts.TryAdd(e.FullName.Replace('\\', '/').TrimStart('/'), e);
            long budget = MaxBookBytes;
            byte[]? Part(string name)
            {
                if (!parts.TryGetValue(name, out var e) || e.Length > MaxPartBytes || e.Length > budget) return null;
                try
                {
                    using var s = e.Open();
                    using var ms = new MemoryStream();
                    var buf = new byte[81920];
                    int n;
                    while ((n = s.Read(buf, 0, buf.Length)) > 0)
                    {
                        if (ms.Length + n > Math.Min(MaxPartBytes, budget)) return null;   // ukuran di direktori zip tidak jujur
                        ms.Write(buf, 0, n);
                    }
                    budget -= ms.Length;
                    return ms.ToArray();
                }
                catch (Exception ex) when (ex is IOException or InvalidDataException) { return null; }
            }

            var unsupported = new SortedSet<string>(StringComparer.Ordinal);
            DetectParts(parts.Keys, unsupported);

            // lokasi workbook dari _rels/.rels (biasanya xl/workbook.xml)
            string workbookPath = "xl/workbook.xml";
            if (Part("_rels/.rels") is { } rootRels)
                foreach (var rel in ParseRels(rootRels, "").Values)
                    if (rel.Type.EndsWith("/officeDocument", StringComparison.Ordinal) && parts.ContainsKey(rel.Target)) { workbookPath = rel.Target; break; }
            int slash = workbookPath.LastIndexOf('/');
            string workbookDir = slash > 0 ? workbookPath[..slash] : "";
            string relsPath = (workbookDir.Length > 0 ? workbookDir + "/" : "") + "_rels/" + workbookPath[(slash + 1)..] + ".rels";
            var rels = Part(relsPath) is { } wbRels ? ParseRels(wbRels, workbookDir) : new Dictionary<string, Rel>();
            string PartOfType(string type, string fallback) =>
                rels.Values.FirstOrDefault(r => r.Type.EndsWith("/" + type, StringComparison.Ordinal))?.Target ?? fallback;

            var entries = Part(workbookPath) is { } wb ? ParseWorkbook(wb, unsupported) : new List<SheetEntry>();
            var targets = new List<(SheetEntry Entry, string? Path)>();
            foreach (var se in entries)
            {
                if (se.RelId != null && rels.TryGetValue(se.RelId, out var rel))
                {
                    if (rel.Type.EndsWith("/worksheet", StringComparison.Ordinal)) targets.Add((se, rel.Target));
                    else if (rel.Type.EndsWith("/chartsheet", StringComparison.Ordinal)) unsupported.Add("lembar grafik");
                    else unsupported.Add("lembar makro / dialog");
                }
                else targets.Add((se, null));
            }
            if (!targets.Any(t => t.Path != null))
            {
                // workbook.xml / relasinya tidak terbaca: sheet1.xml, sheet2.xml, … menurut nomornya
                static int No(string k) => int.TryParse(new string(k.Where(char.IsDigit).ToArray()), out int v) ? v : int.MaxValue;
                var files = parts.Keys.Where(k => k.StartsWith("xl/worksheets/sheet", StringComparison.OrdinalIgnoreCase) && k.EndsWith(".xml", StringComparison.OrdinalIgnoreCase))
                                      .OrderBy(No).ThenBy(k => k, StringComparer.OrdinalIgnoreCase).ToList();
                bool namesFit = entries.Count == files.Count;
                targets.Clear();
                for (int i = 0; i < files.Count; i++)
                    targets.Add((namesFit ? entries[i] : new SheetEntry($"Sheet{i + 1}", null, false), files[i]));
            }
            if (targets.Count == 0) return null;

            bool richText = false;
            var shared = Part(PartOfType("sharedStrings", "xl/sharedStrings.xml")) is { } ss ? ParseSharedStrings(ss, out richText) : new List<string>();
            if (richText) unsupported.Add("format sebagian teks dalam sel");
            var theme = ParseThemeColors(Part(PartOfType("theme", "xl/theme/theme1.xml")));
            var styles = Part(PartOfType("styles", "xl/styles.xml")) is { } st ? ParseStyles(st, theme) : new StyleInfo(new(), new(), null, 0f);
            var (xfs, xfLoss) = (styles.Xfs, styles.Loss);

            var sheets = new List<Sheet>();
            var skipped = new List<string>();
            var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            long cells = 0;
            int styleLoss = 0;
            foreach (var (entry, path) in targets)
            {
                string name = entry.Name;
                for (int i = 2; !names.Add(name); i++) name = $"{entry.Name} ({i})";
                byte[]? data = path != null ? Part(path) : null;
                if (data == null)
                {
                    skipped.Add(name);
                    continue;
                }
                var merges = new List<CellRange>();
                var colW = new Dictionary<int, float>();
                var rowH = new Dictionary<int, float>();
                var extras = new SheetExtras();
                var styleMap = new Dictionary<(int Row, int Col), SheetStyle>();
                var kept = new Dictionary<(int Row, int Col), string>();
                List<List<string>> rows;
                try { rows = ParseWorksheet(data, shared, preserveFormulas, editing, merges, colW, rowH, extras, xfs, styleMap, xfLoss, kept, unsupported, ref styleLoss); }
                catch (InvalidDataException ex) when (!firstOnly && IsTooLarge(ex))
                {
                    skipped.Add(name);
                    continue;
                }
                // seperti XlsxBookReader.kt: kolom sampai ujung kanan gabungan, gabungan di bawah baris terakhir dibuang
                merges.RemoveAll(m => m.Top >= Math.Max(1, rows.Count));
                int width = rows.Count > 0 ? rows[0].Count : 0;
                foreach (var m in merges) width = Math.Max(width, m.Right + 1);
                if (rows.Count == 0 && merges.Count > 0) rows.Add(new List<string>());
                foreach (var row in rows) while (row.Count < width) row.Add("");
                foreach (var k in colW.Keys.Where(c => c >= width + 64).ToList()) colW.Remove(k);
                foreach (var k in rowH.Keys.Where(r => r >= rows.Count).ToList()) rowH.Remove(k);   // baris kosong di bawah data
                // baris tersembunyi di dalam saringan = hasil saringan (editor menghitungnya lagi dari nilai yang dipilih)
                var filterHidden = new HashSet<int>();
                if (extras.FilterRange is { } fr)
                    foreach (var k in rowH.Where(kv => kv.Value <= 0f && kv.Key > fr.Top && kv.Key <= fr.Bottom).Select(kv => kv.Key).ToList())
                    {
                        rowH.Remove(k);
                        filterHidden.Add(k);
                    }
                cells += (long)Math.Max(1, rows.Count) * Math.Max(1, width);
                if (editing && cells > MaxBookCells)
                {
                    skipped.Add(name);
                    continue;
                }
                // berkas bergaya: gaya sel apa adanya (seperti Android). Tanpa gaya sama sekali: baris pertama dianggap judul (lama)
                var bold = styleMap.Count > 0 ? new HashSet<int>() : new HashSet<int> { 0 };
                sheets.Add(new Sheet(name, rows, bold)
                {
                    Merges = merges, ColW = colW, RowH = rowH, Styles = styleMap, KeptFormulas = kept, Hidden = entry.Hidden,
                    FreezeRows = extras.FreezeRows, FreezeCols = extras.FreezeCols,
                    FilterRange = extras.FilterRange, FilterShown = extras.FilterShown, FilterHidden = filterHidden
                });
                if (firstOnly) break;
            }
            if (sheets.Count == 0 && (firstOnly || skipped.Count == 0)) return null;
            if ((styleLoss & LossNumFmt) != 0) unsupported.Add(LabelNumFmt);
            if ((styleLoss & LossBorder) != 0) unsupported.Add("warna atau garis miring pada garis tepi sel");
            if ((styleLoss & LossFont) != 0) unsupported.Add("huruf superskrip / subskrip di sel");
            if ((styleLoss & LossAlign) != 0) unsupported.Add("inden, rotasi teks, atau perataan khusus di sel");
            if ((styleLoss & LossFill) != 0) unsupported.Add("isi sel berpola atau gradasi");
            return new Book(sheets)
            {
                Unsupported = unsupported, Skipped = skipped,
                FontName = string.IsNullOrWhiteSpace(styles.FontName) ? "Calibri" : styles.FontName!,
                FontSize = styles.FontSize > 0 ? styles.FontSize : 11f
            };
        }

        /// <summary>Bagian paket yang tidak dibaca editor sama sekali (grafik, gambar, PivotTable, makro, …).</summary>
        private static void DetectParts(IEnumerable<string> names, SortedSet<string> unsupported)
        {
            bool charts = false, media = false, drawings = false;
            foreach (string n in names)
            {
                string p = n.ToLowerInvariant();
                if (p.Contains("/_rels/")) continue;
                if (p.StartsWith("xl/charts/")) { charts = true; unsupported.Add("grafik"); }
                else if (p.StartsWith("xl/chartsheets/")) unsupported.Add("lembar grafik");
                else if (p.StartsWith("xl/media/")) { media = true; unsupported.Add("gambar"); }
                else if (p.StartsWith("xl/drawings/") && !p.Contains("vmldrawing")) drawings = true;
                else if (p.StartsWith("xl/pivottables/") || p.StartsWith("xl/pivotcache/")) unsupported.Add("PivotTable");
                else if (p.StartsWith("xl/tables/")) unsupported.Add("tabel berformat (Format as Table)");
                else if (p.StartsWith("xl/comments") || p.StartsWith("xl/threadedcomments/")) unsupported.Add("komentar / catatan sel");
                else if (p == "xl/vbaproject.bin") unsupported.Add("makro VBA");
                else if (p.StartsWith("xl/externallinks/")) unsupported.Add("tautan ke buku kerja lain");
                else if (p.StartsWith("xl/slicers/") || p.StartsWith("xl/slicercaches/")) unsupported.Add("slicer");
                else if (p == "xl/connections.xml" || p.StartsWith("xl/querytables/")) unsupported.Add("koneksi data");
            }
            if (drawings && !charts && !media) unsupported.Add("bentuk atau kotak teks");
        }

        /// <summary>Relationship Id → (bagian tujuan, tipe). Tujuan eksternal (tautan web) dilewati.</summary>
        private static Dictionary<string, Rel> ParseRels(byte[] data, string baseDir)
        {
            var map = new Dictionary<string, Rel>(StringComparer.Ordinal);
            try
            {
                using var ms = new MemoryStream(data);
                using var r = XmlReader.Create(ms, new XmlReaderSettings { DtdProcessing = DtdProcessing.Ignore });
                while (r.Read())
                {
                    if (r.NodeType != XmlNodeType.Element || r.LocalName != "Relationship") continue;
                    string? id = r.GetAttribute("Id"), target = r.GetAttribute("Target");
                    if (id == null || target == null || string.Equals(r.GetAttribute("TargetMode"), "External", StringComparison.OrdinalIgnoreCase)) continue;
                    map[id] = new Rel(ResolvePart(baseDir, target), r.GetAttribute("Type") ?? "");
                }
            }
            catch (XmlException) { }
            return map;
        }

        private static string ResolvePart(string baseDir, string target)
        {
            string t;
            try { t = Uri.UnescapeDataString(target.Replace('\\', '/')); }
            catch (UriFormatException) { t = target.Replace('\\', '/'); }
            var stack = new List<string>();
            if (!t.StartsWith('/')) stack.AddRange(baseDir.Split('/', StringSplitOptions.RemoveEmptyEntries));
            foreach (string seg in t.Split('/', StringSplitOptions.RemoveEmptyEntries))
            {
                if (seg == "..") { if (stack.Count > 0) stack.RemoveAt(stack.Count - 1); }
                else if (seg != ".") stack.Add(seg);
            }
            return string.Join("/", stack);
        }

        /// <summary>&lt;sheet&gt; dalam urutan tab (nama, r:id, tersembunyi) + isi tingkat buku kerja yang tidak dipertahankan.</summary>
        private static List<SheetEntry> ParseWorkbook(byte[] data, SortedSet<string> unsupported)
        {
            var list = new List<SheetEntry>();
            try
            {
                using var ms = new MemoryStream(data);
                using var r = XmlReader.Create(ms, new XmlReaderSettings { DtdProcessing = DtdProcessing.Ignore });
                while (r.Read())
                {
                    if (r.NodeType != XmlNodeType.Element) continue;
                    switch (r.LocalName)
                    {
                        case "sheet":
                        {
                            string? name = r.GetAttribute("name"), state = r.GetAttribute("state"), relId = null;
                            if (r.MoveToFirstAttribute())
                            {
                                do
                                {
                                    if (r.LocalName == "id" && r.NamespaceURI.Contains("relationships", StringComparison.OrdinalIgnoreCase)) relId = r.Value;
                                }
                                while (r.MoveToNextAttribute());
                                r.MoveToElement();
                            }
                            list.Add(new SheetEntry(string.IsNullOrWhiteSpace(name) ? $"Sheet{list.Count + 1}" : name, relId, state is "hidden" or "veryHidden"));
                            break;
                        }
                        case "definedName":
                            string dn = r.GetAttribute("name") ?? "";
                            if (dn.StartsWith("_xlnm.Print_", StringComparison.OrdinalIgnoreCase)) unsupported.Add("area / judul cetak");
                            else if (dn.StartsWith("_xlnm._FilterDatabase", StringComparison.OrdinalIgnoreCase)) { }   // ditulis lagi dari saringan lembar
                            else if (!dn.StartsWith("_xlnm.", StringComparison.OrdinalIgnoreCase)) unsupported.Add("nama rentang (Name Manager)");
                            break;
                        case "workbookProtection":
                            unsupported.Add("proteksi buku kerja");
                            break;
                    }
                }
            }
            catch (XmlException) { }
            return list;
        }

        private static List<string> ParseSharedStrings(byte[] data, out bool richText)
        {
            var outList = new List<string>();
            richText = false;
            try
            {
                using var ms = new MemoryStream(data);
                using var r = XmlReader.Create(ms, new XmlReaderSettings { DtdProcessing = DtdProcessing.Ignore });
                bool inSi = false, inText = false, inPhonetic = false;
                var sb = new StringBuilder();
                while (r.Read())
                {
                    if (r.NodeType == XmlNodeType.Element)
                    {
                        string local = r.LocalName.ToLowerInvariant();
                        if (local == "si") { inSi = true; sb.Clear(); if (r.IsEmptyElement) { inSi = false; outList.Add(""); } }
                        else if (local == "rph" && !r.IsEmptyElement) inPhonetic = true;   // furigana: bukan isi sel
                        else if (local == "t" && inSi && !inPhonetic && !r.IsEmptyElement) inText = true;
                        else if (local == "rpr" && inSi) richText = true;
                    }
                    else if ((r.NodeType == XmlNodeType.Text || r.NodeType == XmlNodeType.Whitespace || r.NodeType == XmlNodeType.SignificantWhitespace) && inSi && inText)
                    {
                        sb.Append(r.Value);
                    }
                    else if (r.NodeType == XmlNodeType.EndElement)
                    {
                        string local = r.LocalName.ToLowerInvariant();
                        if (local == "t") inText = false;
                        else if (local == "rph") inPhonetic = false;
                        else if (local == "si") { inSi = false; outList.Add(sb.ToString()); }
                    }
                }
            }
            catch (XmlException) { }
            return outList;
        }

        /// <summary>
        /// cellXfs styles.xml → gaya sel (Android XlsxBookReader.readStyles): font tebal/miring/garis bawah/coret, isi pola
        /// padat berwarna rgb, perataan mendatar, format angka, garis tepi. Untuk setiap xf juga dicatat apa yang TIDAK bisa
        /// ditulis ulang editor (format angka bawaan yang tidak dikenal, warna/garis miring garis tepi, huruf yang berbeda dari
        /// huruf bawaan buku kerja, perataan vertikal, isi warna tema).
        /// </summary>
        private sealed record StyleInfo(List<SheetStyle> Xfs, List<int> Loss, string? FontName, float FontSize);

        /// <summary>Isi worksheet selain sel: baris/kolom beku dan saringan otomatis.</summary>
        private sealed class SheetExtras
        {
            public int FreezeRows, FreezeCols;
            public CellRange? FilterRange;
            public readonly Dictionary<int, HashSet<string>> FilterShown = new();
        }

        /// <summary>Warna tema Office bawaan (urutan indeks tema SpreadsheetML: lt1, dk1, lt2, dk2, aksen 1–6, tautan).</summary>
        private static readonly int[] DefaultTheme = { 0xFFFFFF, 0x000000, 0xE7E6E6, 0x44546A, 0x4472C4, 0xED7D31, 0xA5A5A5, 0xFFC000, 0x5B9BD5, 0x70AD47, 0x0563C1, 0x954F72 };

        /// <summary>Warna tema dari theme1.xml (indeks 0/1 dan 2/3 tertukar seperti di Excel); tanpa tema = tema Office.</summary>
        private static int[] ParseThemeColors(byte[]? data)
        {
            var t = (int[])DefaultTheme.Clone();
            if (data == null) return t;
            string[] order = { "lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink" };
            try
            {
                using var ms = new MemoryStream(data);
                using var r = XmlReader.Create(ms, new XmlReaderSettings { DtdProcessing = DtdProcessing.Ignore });
                bool inScheme = false; int slot = -1;
                while (r.Read())
                {
                    if (r.NodeType == XmlNodeType.Element)
                    {
                        string n = r.LocalName;
                        int i = Array.IndexOf(order, n);
                        if (n == "clrScheme") inScheme = true;
                        else if (inScheme && i >= 0) slot = i;
                        else if (inScheme && slot >= 0 && n is "srgbClr" or "sysClr")
                        {
                            string? v = n == "srgbClr" ? r.GetAttribute("val") : r.GetAttribute("lastClr");
                            if (v is { Length: 6 } && int.TryParse(v, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out int c)) t[slot] = c;
                            slot = -1;
                        }
                    }
                    else if (r.NodeType == XmlNodeType.EndElement && r.LocalName == "clrScheme") break;
                }
            }
            catch (XmlException) { }
            return t;
        }

        /// <summary>Warna &lt;color&gt;/&lt;fgColor&gt; di posisi pembaca → ARGB (rgb, tema + tint, indeks); null = otomatis / tidak dikenal.</summary>
        private static int? ColorAt(XmlReader r, int[] theme)
        {
            if (r.GetAttribute("auto") is "1" or "true") return null;
            int? rgb = null;
            if (r.GetAttribute("rgb") is { Length: >= 6 } hex && int.TryParse(hex[^6..], NumberStyles.HexNumber, CultureInfo.InvariantCulture, out int v)) rgb = v;
            else if (int.TryParse(r.GetAttribute("theme"), out int th) && th >= 0 && th < theme.Length) rgb = theme[th];
            else if (int.TryParse(r.GetAttribute("indexed"), out int ix) && ix >= 0 && ix < Office.XlsxHtml.DEFAULT_INDEXED.Length) rgb = Office.XlsxHtml.DEFAULT_INDEXED[ix];   // 64 = warna sistem (otomatis)
            if (rgb is int c && double.TryParse(r.GetAttribute("tint"), NumberStyles.Float, CultureInfo.InvariantCulture, out double tint) && tint != 0)
                rgb = Office.OxUtil.Tint(c, (float)Math.Clamp(tint, -1, 1));
            return rgb is int x ? unchecked((int)0xFF000000) | (x & 0xFFFFFF) : null;
        }

        private static StyleInfo ParseStyles(byte[] data, int[] theme)
        {
            var fonts = new List<SheetStyle>();
            var fontLoss = new List<bool>();
            string baseName = ""; float baseSize = 0f; int baseColor = 0;   // huruf bawaan buku kerja (font 0)
            var fills = new List<int>();
            var fillLoss = new List<bool>();
            var borderLoss = new List<bool>();
            var borders = new List<int>();
            var numFmts = new Dictionary<int, string>();
            var xfs = new List<SheetStyle>();
            var loss = new List<int>();
            try
            {
                using var ms = new MemoryStream(data);
                using var r = XmlReader.Create(ms, new XmlReaderSettings { DtdProcessing = DtdProcessing.Ignore });
                string section = "";
                SheetStyle? font = null;
                string fName = "", fSize = "", fVert = ""; int fColor = 0;
                bool inFill = false, solid = false, fillOdd = false; int fillColor = 0;
                bool inBorder = false, borderOdd = false;
                int borderVal = 0, borderSide = -1;
                int xfFont = -1, xfFill = 0, xfAlign = HAlign.AUTO, xfVAlign = VAlign.AUTO, xfLoss = 0, xfBorder = 0; string? xfNumFmt = null; bool inXf = false, xfWrap = false;
                static bool On(string? v) => v != "0" && v != "false";
                void FinishFont()
                {
                    // jenis/ukuran/warna yang sama dengan huruf bawaan dicatat sebagai bawaan (ikut huruf bawaan saat disimpan)
                    var f = font ?? SheetStyle.Default;
                    float size = float.TryParse(fSize, NumberStyles.Float, CultureInfo.InvariantCulture, out float sz) && sz > 0 ? sz : 0f;
                    if (fonts.Count == 0) { baseName = fName; baseSize = size; baseColor = fColor; fonts.Add(f); }
                    else fonts.Add(f with
                    {
                        FontName = fName.Length > 0 && !fName.Equals(baseName, StringComparison.OrdinalIgnoreCase) ? fName : null,
                        FontSize = size > 0 && Math.Abs(size - (baseSize > 0 ? baseSize : 11f)) > 0.01f ? size : 0f,
                        FontColor = fColor != 0 && fColor != baseColor ? fColor : 0
                    });
                    fontLoss.Add(fVert is "superscript" or "subscript");
                    font = null;
                }
                void FinishXf()
                {
                    var f = xfFont >= 0 && xfFont < fonts.Count ? fonts[xfFont] : SheetStyle.Default;
                    xfs.Add(f with
                    {
                        Align = xfAlign, Fill = xfFill >= 0 && xfFill < fills.Count ? fills[xfFill] : 0,
                        NumFmt = xfNumFmt, Border = xfBorder >= 0 && xfBorder < borders.Count ? borders[xfBorder] : 0,
                        Wrap = xfWrap, VertAlign = xfVAlign
                    });
                    if (xfFont >= 0 && xfFont < fontLoss.Count && fontLoss[xfFont]) xfLoss |= LossFont;
                    if (xfFill >= 0 && xfFill < fillLoss.Count && fillLoss[xfFill]) xfLoss |= LossFill;
                    loss.Add(xfLoss);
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
                            case "fonts": case "fills": case "cellXfs": case "cellStyleXfs": case "borders": case "dxfs": case "numFmts": case "cellStyles": section = n; break;
                            case "font" when section == "fonts":
                                font = SheetStyle.Default; fName = fSize = fVert = ""; fColor = 0;
                                if (empty) FinishFont();
                                break;
                            case "b" when font != null: font = font.Value with { Bold = On(r.GetAttribute("val")) }; break;
                            case "i" when font != null: font = font.Value with { Italic = On(r.GetAttribute("val")) }; break;
                            case "u" when font != null: font = font.Value with { Underline = r.GetAttribute("val") != "none" }; break;
                            case "strike" when font != null: font = font.Value with { Strike = On(r.GetAttribute("val")) }; break;
                            case "sz" when font != null: fSize = r.GetAttribute("val") ?? ""; break;
                            case "name" when font != null: fName = r.GetAttribute("val") ?? ""; break;
                            case "color" when font != null: fColor = ColorAt(r, theme) ?? 0; break;
                            case "vertAlign" when font != null: fVert = r.GetAttribute("val") ?? ""; break;
                            case "fill" when section == "fills":
                                inFill = true; solid = false; fillColor = 0; fillOdd = false;
                                if (empty) { fills.Add(0); fillLoss.Add(false); inFill = false; }
                                break;
                            case "patternFill" when inFill:
                                string? pt = r.GetAttribute("patternType");
                                solid = pt is { } p && p != "none" && p != "gray125";
                                fillOdd |= solid && pt != "solid";
                                break;
                            case "gradientFill" when inFill: fillOdd = true; break;
                            case "fgColor" when inFill:
                                if (ColorAt(r, theme) is int fg) fillColor = fg;   // rgb, warna tema (+ tint), indeks: ditulis ulang sebagai rgb
                                else fillOdd |= solid;
                                break;
                            case "numFmt" when section == "numFmts":
                                if (int.TryParse(r.GetAttribute("numFmtId"), out int nfId)) numFmts[nfId] = r.GetAttribute("formatCode") ?? "General";
                                break;
                            case "border" when section == "borders":
                                inBorder = true; borderOdd = false; borderVal = 0; borderSide = -1;
                                if (empty) { borders.Add(0); borderLoss.Add(false); inBorder = false; }
                                break;
                            case "left" or "right" or "top" or "bottom" or "diagonal" or "start" or "end" or "vertical" or "horizontal" when inBorder:
                            {
                                string? bs = r.GetAttribute("style");
                                int style = SheetBorder.FromXml(bs);
                                borderSide = n switch { "left" or "start" => SheetBorder.LEFT, "top" => SheetBorder.TOP, "right" or "end" => SheetBorder.RIGHT, "bottom" => SheetBorder.BOTTOM, _ => -1 };
                                if (borderSide < 0) borderOdd |= style != SheetBorder.NONE;   // garis miring / dalam rentang: tidak dipetakan
                                else
                                {
                                    borderVal = SheetBorder.Set(borderVal, borderSide, style);
                                    borderOdd |= !SheetBorder.IsExact(bs);
                                    if (style == SheetBorder.NONE) borderSide = -1;
                                }
                                if (empty) borderSide = -1;
                                break;
                            }
                            case "color" when inBorder && borderSide >= 0:
                                // garis hitam / otomatis saja yang disimpan ulang sama
                                bool black = r.GetAttribute("auto") is "1" or "true" || r.GetAttribute("indexed") is "64" or "8"
                                    || r.GetAttribute("theme") == "1" && r.GetAttribute("tint") is null or "0"
                                    || r.GetAttribute("rgb") is { Length: >= 6 } brgb && brgb[^6..] == "000000";
                                borderOdd |= !black;
                                break;
                            case "xf" when section == "cellXfs":
                                inXf = true;
                                xfFont = int.TryParse(r.GetAttribute("fontId"), out int fi) ? fi : 0;
                                xfFill = int.TryParse(r.GetAttribute("fillId"), out int li) ? li : 0;
                                xfAlign = HAlign.AUTO;
                                xfVAlign = VAlign.AUTO;
                                xfWrap = false;
                                xfLoss = 0;
                                xfNumFmt = null;
                                if (int.TryParse(r.GetAttribute("numFmtId"), out int nf) && nf != 0)
                                {
                                    string? fc = numFmts.TryGetValue(nf, out var custom) ? custom : Office.NumFmt.BuiltIn(nf);
                                    if (fc == null) xfLoss |= LossNumFmt;   // bawaan Asia Timur tanpa definisi
                                    else if (!fc.Equals("General", StringComparison.OrdinalIgnoreCase)) xfNumFmt = fc;
                                }
                                xfBorder = int.TryParse(r.GetAttribute("borderId"), out int bi) ? bi : 0;
                                if (bi >= 0 && bi < borderLoss.Count && borderLoss[bi]) xfLoss |= LossBorder;
                                if (empty) FinishXf();
                                break;
                            case "alignment" when inXf:
                                xfAlign = r.GetAttribute("horizontal") switch { "left" => HAlign.LEFT, "center" or "centerContinuous" => HAlign.CENTER, "right" => HAlign.RIGHT, _ => HAlign.AUTO };
                                string? va = r.GetAttribute("vertical");
                                xfVAlign = va switch { "top" => VAlign.TOP, "center" or "justify" or "distributed" => VAlign.CENTER, "bottom" => VAlign.BOTTOM, _ => VAlign.AUTO };
                                xfWrap = On(r.GetAttribute("wrapText") ?? "0");
                                if (va is "justify" or "distributed" || On(r.GetAttribute("shrinkToFit") ?? "0")
                                    || r.GetAttribute("indent") is { } ind && ind != "0"
                                    || r.GetAttribute("textRotation") is { } rot && rot != "0"
                                    || r.GetAttribute("horizontal") is "justify" or "fill" or "distributed")
                                    xfLoss |= LossAlign;
                                break;
                        }
                    }
                    else if (r.NodeType == XmlNodeType.EndElement)
                    {
                        switch (r.LocalName)
                        {
                            case "font" when font != null: FinishFont(); break;
                            case "fill" when inFill: fills.Add(solid ? fillColor : 0); fillLoss.Add(fillOdd); inFill = false; break;
                            case "left" or "right" or "top" or "bottom" or "start" or "end" when inBorder: borderSide = -1; break;
                            case "border" when inBorder: borders.Add(borderVal); borderLoss.Add(borderOdd); inBorder = false; break;
                            case "xf" when inXf && section == "cellXfs": FinishXf(); break;
                            case "cellXfs": return new StyleInfo(xfs, loss, baseName, baseSize);
                        }
                    }
                }
            }
            catch (XmlException) { }
            return new StyleInfo(xfs, loss, baseName, baseSize);
        }

        private static List<List<string>> ParseWorksheet(byte[] data, List<string> shared, bool preserveFormulas, bool editing,
            List<CellRange> merges, Dictionary<int, float> colW, Dictionary<int, float> rowH, SheetExtras extras, List<SheetStyle> xfs, Dictionary<(int Row, int Col), SheetStyle> styleMap,
            List<int> xfLoss, Dictionary<(int Row, int Col), string> kept, SortedSet<string> unsupported, ref int styleLoss)
        {
            var cells = new Dictionary<int, Dictionary<int, string>>();
            int maxRow = -1, maxCol = -1;
            // rumus bersama (t="shared"): sel induk membawa teksnya, sel lain hanya si → teks induk digeser
            var sharedMasters = new Dictionary<int, (string Text, int Row, int Col)>();
            try
            {
                using var ms = new MemoryStream(data);
                using var r = XmlReader.Create(ms, new XmlReaderSettings { DtdProcessing = DtdProcessing.Ignore });
                int row = -1, col = -1;
                string cellType = "";
                bool inValue = false, inInline = false, inFormula = false, inPhonetic = false, inHeaderFooter = false, inAutoFilter = false;
                int filterCol = -1;
                HashSet<string>? filterVals = null;
                int masterSi = -1;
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
                            case "col":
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
                            case "mergecell":
                                if (CellRange.Parse(r.GetAttribute("ref")) is { IsSingle: false } mg) merges.Add(mg);
                                break;
                            case "row":
                                row = int.TryParse(r.GetAttribute("r"), out int rr) ? rr - 1 : row + 1;
                                col = -1;
                                // tinggi khusus (customHeight) & baris tersembunyi; tinggi hasil pas otomatis Excel dihitung ulang editor
                                if (row >= 0 && row < 1_048_576)
                                {
                                    if (r.GetAttribute("hidden") is "1" or "true") rowH[row] = 0f;
                                    else if (r.GetAttribute("customHeight") is "1" or "true"
                                             && float.TryParse(r.GetAttribute("ht"), NumberStyles.Float, CultureInfo.InvariantCulture, out float ht) && ht >= 0)
                                        rowH[row] = Math.Min(ht, 409f);
                                }
                                break;
                            case "c":
                                cellType = r.GetAttribute("t") ?? "";
                                string? cellRef = r.GetAttribute("r");
                                col = cellRef != null ? ColumnIndex(cellRef) : col + 1;
                                val.Clear();
                                formula.Clear();
                                masterSi = -1;
                                // gaya sel (juga sel kosong bergaya, mis. isi warna): dicatat di tag awal karena <c/> tanpa tag akhir
                                if (row >= 0 && col >= 0 && int.TryParse(r.GetAttribute("s"), out int si) && si > 0)
                                {
                                    if (si < xfLoss.Count) styleLoss |= xfLoss[si];
                                    if (si < xfs.Count && !xfs[si].IsDefault)
                                    {
                                        styleMap[(row, col)] = xfs[si];
                                        if (row > maxRow) maxRow = row;
                                        if (col > maxCol) maxCol = col;
                                    }
                                }
                                break;
                            case "f":
                            {
                                string? ft = r.GetAttribute("t");
                                inFormula = false;
                                if (ft == "array") unsupported.Add("rumus array (tersimpan sebagai nilai)");   // tidak bisa disunting sel-per-sel
                                else if (ft == "dataTable") unsupported.Add("tabel data what-if");
                                else if (!preserveFormulas) { }
                                else if (ft == "shared" && int.TryParse(r.GetAttribute("si"), out int shIdx))
                                {
                                    if (!empty) { masterSi = shIdx; inFormula = true; }
                                    else if (sharedMasters.TryGetValue(shIdx, out var m) && m.Text.Length > 0)
                                        formula.Append(FormulaRefs.Shift("=" + m.Text, row - m.Row, col - m.Col)[1..]);
                                }
                                else inFormula = !empty;
                                break;
                            }
                            case "v":
                                if (!empty) inValue = true;
                                break;
                            case "is":
                                if (!empty) inInline = true;
                                break;
                            case "rph":
                                if (!empty) inPhonetic = true;
                                break;
                            case "t":
                                if (inInline && !inPhonetic && !empty) inValue = true;
                                break;
                            case "conditionalformatting": unsupported.Add("format bersyarat"); break;
                            case "datavalidation": unsupported.Add("validasi data / daftar pilihan"); break;
                            case "hyperlink": unsupported.Add("tautan (hyperlink)"); break;
                            case "sheetprotection": unsupported.Add("proteksi lembar"); break;
                            case "autofilter":
                                // saringan nilai (centang daftar) dibawa editor; saringan angka/tanggal/warna belum
                                if (CellRange.Parse(r.GetAttribute("ref")) is { } afr) extras.FilterRange = afr;
                                inAutoFilter = !empty && extras.FilterRange != null;
                                break;
                            case "filtercolumn" when inAutoFilter:
                                filterCol = int.TryParse(r.GetAttribute("colId"), out int fcId) && fcId >= 0 ? extras.FilterRange!.Value.Left + fcId : -1;
                                filterVals = null;
                                break;
                            case "filters" when filterCol >= 0:
                                filterVals = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                                if (r.GetAttribute("blank") is "1" or "true") filterVals.Add("");
                                extras.FilterShown[filterCol] = filterVals;
                                break;
                            case "filter" when filterVals != null:
                                filterVals.Add(r.GetAttribute("val") ?? "");
                                break;
                            case "dategroupitem" or "customfilters" or "top10" or "dynamicfilter" or "colorfilter" or "iconfilter" when inAutoFilter:
                                unsupported.Add("saringan angka, tanggal, atau warna");
                                if (filterCol >= 0) extras.FilterShown.Remove(filterCol);
                                filterVals = null;
                                break;
                            case "sparklinegroup": unsupported.Add("sparkline"); break;
                            case "tabcolor": unsupported.Add("warna tab lembar"); break;
                            case "pane":
                                // baris/kolom beku; panel terbagi biasa (split) tidak disimpan di berkas oleh editor
                                if (r.GetAttribute("state") is "frozen" or "frozenSplit")
                                {
                                    double.TryParse(r.GetAttribute("xSplit"), NumberStyles.Float, CultureInfo.InvariantCulture, out double xs);
                                    double.TryParse(r.GetAttribute("ySplit"), NumberStyles.Float, CultureInfo.InvariantCulture, out double ys);
                                    extras.FreezeCols = (int)Math.Clamp(xs, 0, 200);
                                    extras.FreezeRows = (int)Math.Clamp(ys, 0, 1000);
                                }
                                break;
                            case "pagesetup":
                                if (r.GetAttribute("orientation") == "landscape" || r.GetAttribute("scale") is { } sc && sc != "100"
                                    || r.GetAttribute("fitToWidth") != null || r.GetAttribute("fitToHeight") != null)
                                    unsupported.Add("pengaturan halaman cetak");
                                break;
                            case "oddheader" or "oddfooter" or "evenheader" or "evenfooter" or "firstheader" or "firstfooter":
                                inHeaderFooter = !empty;
                                break;
                        }
                    }
                    else if (r.NodeType is XmlNodeType.Text or XmlNodeType.Whitespace or XmlNodeType.SignificantWhitespace)
                    {
                        if (inValue) val.Append(r.Value);
                        else if (inFormula) formula.Append(r.Value);
                        else if (inHeaderFooter && !string.IsNullOrWhiteSpace(r.Value)) unsupported.Add("header / footer cetak");
                    }
                    else if (r.NodeType == XmlNodeType.EndElement)
                    {
                        string local = r.LocalName.ToLowerInvariant();
                        switch (local)
                        {
                            case "f":
                                if (inFormula && masterSi >= 0) sharedMasters[masterSi] = (formula.ToString(), row, col);
                                inFormula = false;
                                break;
                            case "v":
                                inValue = false;
                                break;
                            case "t":
                                if (inInline) inValue = false;
                                break;
                            case "rph":
                                inPhonetic = false;
                                break;
                            case "is":
                                inInline = false;
                                break;
                            case "oddheader" or "oddfooter" or "evenheader" or "evenfooter" or "firstheader" or "firstfooter":
                                inHeaderFooter = false;
                                break;
                            case "autofilter": inAutoFilter = false; filterCol = -1; filterVals = null; break;
                            case "filtercolumn": filterCol = -1; filterVals = null; break;
                            case "c":
                                if (row >= 0 && col >= 0)
                                {
                                    string text = val.ToString();
                                    if (cellType == "s" && int.TryParse(text.Trim(), out int sIdx) && sIdx >= 0 && sIdx < shared.Count)
                                        text = shared[sIdx];
                                    else if (cellType == "d" && text.Length > 0)
                                    {
                                        // tanggal ISO 8601 (t="d"): nomor seri Excel, format tanggal selnya yang menampilkannya
                                        if (DateTime.TryParse(text, CultureInfo.InvariantCulture, DateTimeStyles.RoundtripKind, out var iso))
                                        {
                                            double serial = (iso - new DateTime(1899, 12, 30, 0, 0, 0, iso.Kind)).TotalDays;
                                            string inv = serial.ToString("R", CultureInfo.InvariantCulture);
                                            text = editing ? SheetNumber.FromInvariant(inv) : inv;
                                        }
                                        else styleLoss |= LossNumFmt;
                                    }
                                    else if (editing && cellType is "" or "n" && text.Length > 0)
                                        // koma desimal seperti hasil rumus di editor; 1.234 (satu koma dua…) tidak terbaca 1234
                                        text = SheetNumber.FromInvariant(formula.Length > 0 ? SheetNumber.Shorten(text) : text);
                                    bool keep = false;
                                    if (formula.Length > 0)
                                    {
                                        string f = formula.ToString();
                                        // rumus yang dihitung mesin DepUp (sama dengan Android) disunting sebagai rumus; rumus lain
                                        // menampilkan nilai tersimpannya dan teks aslinya ditulis lagi saat berkas disimpan
                                        if (FormulaEngine.Supported(f)) text = "=" + f;
                                        else { kept[(row, col)] = f; keep = true; }
                                    }
                                    if (!string.IsNullOrEmpty(text) || keep)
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
            catch (XmlException) { }

            if (maxRow < 0 || maxCol < 0) return new List<List<string>>();
            if (maxRow >= 1_048_576 || maxCol >= 16_384 || (maxRow + 1L) * (maxCol + 1L) > 2_000_000)
                throw TooLarge();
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
            char sep = DetectSeparator(text);
            var rows = ParseCsv(text, sep);
            return new Sheet("Sheet1", rows, new HashSet<int> { 0 }) { CsvSeparator = sep };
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
            catch (Exception ex) { AppLog.Write("Isi paket Office tidak terbaca utuh", ex); }
            return outMap;
        }
    }
}
