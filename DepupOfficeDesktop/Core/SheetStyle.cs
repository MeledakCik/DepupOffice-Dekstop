namespace DepupOfficeDesktop.Core
{
    /// <summary>Perataan mendatar sel (Android HAlign): AUTO = angka kanan, teks kiri.</summary>
    public static class HAlign
    {
        public const int AUTO = 0, LEFT = 1, CENTER = 2, RIGHT = 3;
    }

    /// <summary>
    /// Gaya sel editor Sheet (bagian CellStyle Android yang dipakai desktop): tebal, miring, garis bawah, coret, perataan,
    /// warna isi. Ditulis/dibaca di styles.xml .xlsx dengan aturan yang sama dengan XlsxWriter.kt / XlsxBookReader.kt.
    /// </summary>
    /// <param name="Fill">Warna isi ARGB; 0 = tanpa isi.</param>
    public readonly record struct SheetStyle(bool Bold = false, bool Italic = false, bool Underline = false, bool Strike = false,
        int Align = HAlign.AUTO, int Fill = 0)
    {
        public static readonly SheetStyle Default = new();
        public bool IsDefault => this == Default;
    }
}
