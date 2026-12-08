using System;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;

namespace DepupOfficeDesktop.Core
{
    /// <summary>
    /// Angka dari teks sel spreadsheet, satu aturan untuk mesin rumus editor dan penulis .xlsx (sebelumnya keduanya
    /// berbeda, dan angka dengan 3+ desimal dari Excel seperti 0.125 tersimpan sebagai 125).
    /// </summary>
    public static class SheetNumber
    {
        private static readonly Regex Plain = new(@"^[+\-]?[0-9.,]+$", RegexOptions.Compiled | RegexOptions.CultureInvariant);
        private static readonly Regex Scientific = new(@"^[+\-]?([0-9]+(\.[0-9]*)?|\.[0-9]+)[eE][+\-]?[0-9]{1,3}$", RegexOptions.Compiled | RegexOptions.CultureInvariant);

        /// <summary>
        /// "Rp 15.000" → 15000, "1.234,5" → 1234,5, "1,234.5" → 1234,5, "0.125" / "0,125" → 0,125, "1.5" / "1,5" → 1,5,
        /// "1.2345" → 1,2345, "1.234" → 1234 (satu titik + tepat 3 angka = pemisah ribuan), "1E-3" → 0,001.
        /// Angka berawalan nol ("007") tetap teks. null = bukan angka.
        /// </summary>
        public static double? Parse(string? raw, string? currency = null)
        {
            if (string.IsNullOrWhiteSpace(raw)) return null;
            string s = raw.Trim();
            if (!string.IsNullOrWhiteSpace(currency)) s = s.Replace(currency.Trim(), "", StringComparison.OrdinalIgnoreCase);
            s = s.Replace("Rp", "", StringComparison.OrdinalIgnoreCase)
                 .Replace("IDR", "", StringComparison.OrdinalIgnoreCase)
                 .Replace("$", "")
                 .Replace("€", "");
            if (s.Any(char.IsWhiteSpace)) s = new string(s.Where(ch => !char.IsWhiteSpace(ch)).ToArray());
            if (s.Length == 0 || !s.Any(char.IsDigit)) return null;

            // nilai .xlsx besar/kecil ditulis Excel sebagai 1.2345678901234567E+20 atau 1E-3
            if (Scientific.IsMatch(s)) return Finite(s);
            if (!Plain.IsMatch(s)) return null;
            if (s.Length > 1 && s.StartsWith('0') && !s.StartsWith("0.") && !s.StartsWith("0,")) return null;

            bool hasDot = s.Contains('.'), hasComma = s.Contains(',');
            if (hasDot && hasComma)
            {
                // pemisah terakhir = desimal: 1.234,5 (Indonesia) atau 1,234.5 (Inggris)
                s = s.LastIndexOf(',') > s.LastIndexOf('.') ? s.Replace(".", "").Replace(',', '.') : s.Replace(",", "");
            }
            else if (hasDot || hasComma)
            {
                char sep = hasDot ? '.' : ',';
                int groups = s.Count(ch => ch == sep);
                int dec = s.Length - s.LastIndexOf(sep) - 1;
                string unsigned = s.TrimStart('+', '-');
                string intPart = unsigned[..unsigned.IndexOf(sep)];
                // satu pemisah yang tidak mungkin pemisah ribuan (0,125 · ,5 · 1234.567) selalu desimal
                bool cannotBeThousands = intPart.Length == 0 || intPart == "0" || intPart.Length > 3;
                bool isDecimal = groups == 1 && (cannotBeThousands || (hasDot ? dec != 3 : dec is (>= 1 and <= 2) or >= 4));
                s = isDecimal ? s.Replace(',', '.') : s.Replace(sep.ToString(), "");
            }
            return Finite(s);
        }

        /// <summary>
        /// Nilai angka dari berkas .xlsx (selalu titik desimal: "0.125") sebagai teks sel editor dengan koma desimal seperti
        /// hasil rumus di lembar ("0,125"), yang dibaca <see cref="Parse"/> kembali dengan nilai yang persis sama. "1.234"
        /// (satu koma dua tiga empat) menjadi "1,2340" karena "1,234" dibaca seribu dua ratus tiga puluh empat. Angka
        /// berpangkat (1E-05) tetap apa adanya.
        /// </summary>
        public static string FromInvariant(string text)
        {
            if (!double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out double v) || !double.IsFinite(v)) return text;
            string s = text.Trim().TrimStart('+');
            if (s.Contains('e') || s.Contains('E'))
                return Parse(s) == v ? s : v.ToString("R", CultureInfo.InvariantCulture);
            string local = s.Replace('.', ',');
            if (Parse(local) == v) return local;
            if (local.Contains(',') && Parse(local + "0") == v) return local + "0";
            return Parse(s) == v ? s : text;
        }

        /// <summary>
        /// Hasil rumus tersimpan seperti tampilan Excel, maks. 15 angka penting (0.30000000000000004 → 0.3). Excel
        /// menghitungnya ulang saat berkas dibuka, jadi pembulatan ini tidak mengubah isi berkas.
        /// </summary>
        public static string Shorten(string text) =>
            double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out double v) && double.IsFinite(v)
                ? v.ToString("G15", CultureInfo.InvariantCulture)
                : text;

        private static double? Finite(string s) =>
            double.TryParse(s, NumberStyles.Float, CultureInfo.InvariantCulture, out double v) && double.IsFinite(v) ? v : null;
    }
}
