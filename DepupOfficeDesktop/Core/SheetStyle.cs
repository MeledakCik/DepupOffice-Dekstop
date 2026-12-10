namespace DepupOfficeDesktop.Core
{
    /// <summary>Perataan mendatar sel (Android HAlign): AUTO = angka kanan, teks kiri.</summary>
    public static class HAlign
    {
        public const int AUTO = 0, LEFT = 1, CENTER = 2, RIGHT = 3;
    }

    /// <summary>
    /// Perataan tegak sel. AUTO = bawaan Excel (bawah). Di baris setinggi bawaan semua perataan tampak sama seperti di Excel
    /// (teks di tengah baris editor); di baris yang lebih tinggi AUTO/BOTTOM ke bawah, TOP ke atas, CENTER di tengah.
    /// </summary>
    public static class VAlign
    {
        public const int AUTO = 0, TOP = 1, CENTER = 2, BOTTOM = 3;
    }

    /// <summary>
    /// Gaya sel editor Sheet (bagian CellStyle Android yang dipakai desktop): tebal, miring, garis bawah, coret, perataan,
    /// warna isi, ditambah format angka, garis tepi, warna/ukuran/jenis huruf, teks terbungkus, dan perataan tegak. Ditulis/
    /// dibaca di styles.xml .xlsx dengan aturan yang sama dengan XlsxWriter.kt / XlsxBookReader.kt.
    /// </summary>
    /// <param name="Fill">Warna isi ARGB; 0 = tanpa isi.</param>
    /// <param name="NumFmt">Kode format angka Excel ("#,##0", "0%", "dd/mm/yyyy", "\"Rp\"#,##0", …); null = Umum.</param>
    /// <param name="Border">Garis tepi per sisi (<see cref="SheetBorder"/>); 0 = tanpa garis.</param>
    /// <param name="FontColor">Warna huruf ARGB; 0 = otomatis (hitam).</param>
    /// <param name="FontSize">Ukuran huruf (pt); 0 = ukuran bawaan buku kerja.</param>
    /// <param name="FontName">Jenis huruf; null = huruf bawaan buku kerja.</param>
    /// <param name="Wrap">Teks terbungkus di dalam sel.</param>
    /// <param name="VertAlign">Perataan tegak (<see cref="VAlign"/>).</param>
    public readonly record struct SheetStyle(bool Bold = false, bool Italic = false, bool Underline = false, bool Strike = false,
        int Align = HAlign.AUTO, int Fill = 0, string? NumFmt = null, int Border = 0,
        int FontColor = 0, float FontSize = 0f, string? FontName = null, bool Wrap = false, int VertAlign = VAlign.AUTO)
    {
        public static readonly SheetStyle Default = new();
        public bool IsDefault => this == Default;
    }

    /// <summary>
    /// Garis tepi sel: gaya per sisi (kiri, atas, kanan, bawah) dikemas 3 bit per sisi dalam satu int. Nama gayanya sama
    /// dengan styles.xml: thin, medium, thick, double, dotted, dashed, hair.
    /// </summary>
    public static class SheetBorder
    {
        public const int NONE = 0, THIN = 1, MEDIUM = 2, THICK = 3, DOUBLE = 4, DOTTED = 5, DASHED = 6, HAIR = 7;
        public const int LEFT = 0, TOP = 1, RIGHT = 2, BOTTOM = 3;

        public static int Get(int border, int side) => (border >> (side * 3)) & 7;
        public static int Set(int border, int side, int style) => (border & ~(7 << (side * 3))) | ((style & 7) << (side * 3));
        public static int All(int style) => Set(Set(Set(Set(0, LEFT, style), TOP, style), RIGHT, style), BOTTOM, style);

        /// <summary>Dua sel bersebelahan sama-sama bergaris di sisi bersamanya: yang tampak gaya yang lebih tebal.</summary>
        public static int Heavier(int a, int b) => Weight(a) >= Weight(b) ? a : b;
        private static int Weight(int style) => style switch { THICK => 6, DOUBLE => 5, MEDIUM => 4, THIN => 3, DASHED => 2, DOTTED or HAIR => 1, _ => 0 };

        public static string? XmlName(int style) => style switch
        {
            THIN => "thin", MEDIUM => "medium", THICK => "thick", DOUBLE => "double", DOTTED => "dotted", DASHED => "dashed", HAIR => "hair", _ => null
        };

        /// <summary>Gaya styles.xml → gaya editor; variasi putus-putus lain jadi putus-putus, nama tak dikenal jadi tipis.</summary>
        public static int FromXml(string? name) => name switch
        {
            null or "" or "none" => NONE,
            "thin" => THIN, "medium" => MEDIUM, "thick" => THICK, "double" => DOUBLE, "dotted" => DOTTED, "dashed" => DASHED, "hair" => HAIR,
            _ => name.Contains("ash", StringComparison.OrdinalIgnoreCase) ? DASHED : THIN
        };

        /// <summary>Gaya styles.xml yang disimpan ulang persis (selainnya berubah bentuk bila berkas ditimpa).</summary>
        public static bool IsExact(string? name) => name is null or "" or "none" or "thin" or "medium" or "thick" or "double" or "dotted" or "dashed" or "hair";
    }
}
