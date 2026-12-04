using System;
using System.Text.RegularExpressions;

namespace DepupOfficeDesktop.Core
{
    /// <summary>
    /// Rentang sel inklusif (Android <c>CellRange</c> di SheetModel.kt): dipakai untuk sel gabungan di editor Sheet,
    /// berkas .xlsx (&lt;mergeCell ref="A1:C2"/&gt;) dan halaman cetak.
    /// </summary>
    public readonly record struct CellRange(int Top, int Left, int Bottom, int Right)
    {
        public int Rows => Bottom - Top + 1;
        public int Cols => Right - Left + 1;
        public bool IsSingle => Rows == 1 && Cols == 1;
        public bool Contains(int r, int c) => r >= Top && r <= Bottom && c >= Left && c <= Right;
        public bool Intersects(CellRange o) => Top <= o.Bottom && o.Top <= Bottom && Left <= o.Right && o.Left <= Right;
        public bool IsAnchor(int r, int c) => r == Top && c == Left;

        /// <summary>Dari dua sudut sembarang urutan.</summary>
        public static CellRange Of(int r1, int c1, int r2, int c2) => new(Math.Min(r1, r2), Math.Min(c1, c2), Math.Max(r1, r2), Math.Max(c1, c2));

        public static string A1(int r, int c) => XlsxWriter.ColumnName(c) + (r + 1);

        /// <summary>"A1" atau "A1:C2".</summary>
        public string Ref() => IsSingle ? A1(Top, Left) : A1(Top, Left) + ":" + A1(Bottom, Right);

        private static readonly Regex RefRx = new(@"^\$?([A-Za-z]{1,3})\$?(\d{1,7})(?::\$?([A-Za-z]{1,3})\$?(\d{1,7}))?$", RegexOptions.Compiled);

        /// <summary>Baca "A1:C2" (huruf besar/kecil, boleh $); null bila tidak sah.</summary>
        public static CellRange? Parse(string? s)
        {
            if (string.IsNullOrWhiteSpace(s)) return null;
            var m = RefRx.Match(s.Trim());
            if (!m.Success) return null;
            static int Col(string letters)
            {
                int n = 0;
                foreach (char ch in letters.ToUpperInvariant()) n = n * 26 + (ch - 'A' + 1);
                return n - 1;
            }
            int r1 = int.Parse(m.Groups[2].Value) - 1, c1 = Col(m.Groups[1].Value);
            int r2 = m.Groups[3].Success ? int.Parse(m.Groups[4].Value) - 1 : r1;
            int c2 = m.Groups[3].Success ? Col(m.Groups[3].Value) : c1;
            if (r1 < 0 || r2 < 0) return null;
            return Of(r1, c1, r2, c2);
        }
    }

    /// <summary>Satuan ukuran kolom bersama Android (SheetData): lebar disimpan dalam dp.</summary>
    public static class SheetUnits
    {
        /// <summary>Lebar kolom bawaan (dp) — 96 dp ≈ 8,43 karakter Excel.</summary>
        public const float DEFAULT_COL_W = 96f;
        /// <summary>dp per karakter lebar Excel (Android SheetData.DP_PER_CHAR).</summary>
        public const float DP_PER_CHAR = 11.4f;
        /// <summary>Lebar kolom bawaan Excel (karakter).</summary>
        public const float EXCEL_DEFAULT_CHARS = 8.43f;
        /// <summary>Piksel layar desktop per dp pada skala 100% (huruf grid desktop sedikit lebih besar dari Android).</summary>
        public const float PX_PER_DP = 1.25f;
        /// <summary>Lebar kolom di halaman cetak: dp × 0,75 → pt (Android printGrid).</summary>
        public const float PT_PER_DP = 0.75f;
    }
}
