using System;
using System.Text;
using System.Text.RegularExpressions;

namespace DepupOfficeDesktop.Core
{
    /// <summary>Referensi sel di teks rumus: geser referensi relatif (salin-tempel, rumus bersama .xlsx).</summary>
    public static class FormulaRefs
    {
        // A1 / $A$1, kolom utuh A:C, baris utuh 2:5 — bukan bagian nama fungsi (LOG10), nama, atau angka desimal
        private static readonly Regex Ref = new(
            @"(?<![A-Za-z0-9_.""$])(?:" +
            @"(?<c>\$?)(?<col>[A-Z]{1,3})(?<r>\$?)(?<row>[0-9]{1,7})(?![A-Za-z0-9_(])" +
            @"|(?<ca>\$?)(?<colA>[A-Z]{1,3}):(?<cb>\$?)(?<colB>[A-Z]{1,3})(?![A-Za-z0-9_(])" +
            @"|(?<ra>\$?)(?<rowA>[0-9]{1,7}):(?<rb>\$?)(?<rowB>[0-9]{1,7})(?![A-Za-z0-9_(.])" +
            @")", RegexOptions.Compiled | RegexOptions.CultureInvariant);

        /// <summary>
        /// Geser referensi relatif dalam rumus (A1 → B2 untuk dr=1, dc=1; A:A → B:B; 1:1 → 2:2); referensi $ tetap,
        /// teks dalam tanda kutip dan nama lembar ('Data 2024'!) tidak disentuh, referensi yang keluar dari lembar menjadi
        /// #REF!. Bukan rumus (tanpa "=") dikembalikan apa adanya.
        /// </summary>
        public static string Shift(string raw, int dr, int dc)
        {
            if ((dr == 0 && dc == 0) || !raw.TrimStart().StartsWith("=")) return raw;
            var sb = new StringBuilder(raw.Length + 8);
            int start = 0;
            char quote = '\0';
            for (int i = 0; i <= raw.Length; i++)
            {
                bool end = i == raw.Length;
                char ch = end ? '\0' : raw[i];
                if (quote == '\0')
                {
                    if (!end && ch != '"' && ch != '\'') continue;
                    sb.Append(ShiftRefs(raw[start..i], dr, dc));
                    start = i;
                    quote = end ? '\0' : ch;
                }
                else if (end || ch == quote)
                {
                    int stop = end ? i : i + 1;
                    sb.Append(raw, start, stop - start);   // "teks" atau 'nama lembar' apa adanya ("" / '' = tanda kutip di dalamnya)
                    start = stop;
                    quote = '\0';
                }
            }
            return sb.ToString();
        }

        private static string ShiftRefs(string part, int dr, int dc) => part.Length == 0 ? part : Ref.Replace(part, m =>
        {
            // di luar A1:XFD1048576 bukan referensi sel (mis. nama "ZZZ1"): dibiarkan
            if (m.Groups["col"].Success)
            {
                int col0 = Col(m.Groups["col"].Value), row0 = int.Parse(m.Groups["row"].Value) - 1;
                if (col0 >= MaxCols || row0 < 0 || row0 >= MaxRows) return m.Value;
                int col = col0 + (m.Groups["c"].Length == 0 ? dc : 0);
                int row = row0 + (m.Groups["r"].Length == 0 ? dr : 0);
                if (col < 0 || row < 0 || col >= MaxCols || row >= MaxRows) return "#REF!";
                return m.Groups["c"].Value + XlsxWriter.ColumnName(col) + m.Groups["r"].Value + (row + 1);
            }
            if (m.Groups["colA"].Success)
            {
                int a0 = Col(m.Groups["colA"].Value), b0 = Col(m.Groups["colB"].Value);
                if (a0 >= MaxCols || b0 >= MaxCols) return m.Value;
                int a = a0 + (m.Groups["ca"].Length == 0 ? dc : 0);
                int b = b0 + (m.Groups["cb"].Length == 0 ? dc : 0);
                if (a < 0 || b < 0 || a >= MaxCols || b >= MaxCols) return "#REF!";
                return m.Groups["ca"].Value + XlsxWriter.ColumnName(a) + ":" + m.Groups["cb"].Value + XlsxWriter.ColumnName(b);
            }
            int ra0 = int.Parse(m.Groups["rowA"].Value) - 1, rb0 = int.Parse(m.Groups["rowB"].Value) - 1;
            if (ra0 < 0 || rb0 < 0 || ra0 >= MaxRows || rb0 >= MaxRows) return m.Value;
            int ra = ra0 + (m.Groups["ra"].Length == 0 ? dr : 0);
            int rb = rb0 + (m.Groups["rb"].Length == 0 ? dr : 0);
            if (ra < 0 || rb < 0 || ra >= MaxRows || rb >= MaxRows) return "#REF!";
            return m.Groups["ra"].Value + (ra + 1) + ":" + m.Groups["rb"].Value + (rb + 1);
        });

        private const int MaxCols = 16_384, MaxRows = 1_048_576;

        // "teks" (dilewati) | rujukan lembar: 'Nama Lembar'! atau NamaLembar! (bukan [Buku]Lembar! milik berkas lain)
        private static readonly Regex SheetRef = new(
            @"(""(?:[^""]|"""")*"")|(?<![\]\w.'])('(?:[^']|'')+'|[\p{L}_][\p{L}\p{N}_.]*)!",
            RegexOptions.Compiled | RegexOptions.CultureInvariant);

        /// <summary>
        /// Rujukan ke lembar <paramref name="oldName"/> (Lama!A1, 'Nama Lama'!A1) menjadi <paramref name="newName"/>, seperti
        /// Excel saat lembar diganti nama. Teks dalam tanda kutip tidak disentuh.
        /// </summary>
        public static string RenameSheet(string formula, string oldName, string newName) =>
            ReplaceSheet(formula, oldName, QuoteSheet(newName) + "!");

        /// <summary>Rujukan ke lembar yang dihapus menjadi #REF! (Lama!A1 → #REF!A1), seperti Excel.</summary>
        public static string DropSheet(string formula, string name) => ReplaceSheet(formula, name, "#REF!");

        private static string ReplaceSheet(string formula, string name, string replacement)
        {
            if (formula.IndexOf('!') < 0) return formula;
            return SheetRef.Replace(formula, m =>
            {
                if (m.Groups[1].Success) return m.Value;
                string token = m.Groups[2].Value;
                string sheet = token.StartsWith('\'') ? token[1..^1].Replace("''", "'") : token;
                return sheet.Equals(name, StringComparison.OrdinalIgnoreCase) ? replacement : m.Value;
            });
        }

        /// <summary>Nama lembar untuk rumus: tanpa tanda petik bila hanya huruf/angka/_ dan tidak mirip referensi sel.</summary>
        public static string QuoteSheet(string name) =>
            Regex.IsMatch(name, @"^[\p{L}_][\p{L}\p{N}_.]*$") && !Regex.IsMatch(name, @"^[A-Za-z]{1,3}[0-9]+$")
            && !Regex.IsMatch(name, @"^(?i:R[0-9]*C[0-9]*|R|C|TRUE|FALSE)$")
                ? name
                : "'" + name.Replace("'", "''") + "'";

        private static int Col(string letters)
        {
            int col = 0;
            foreach (char ch in letters) col = col * 26 + (ch - 'A' + 1);
            return col - 1;
        }
    }
}
