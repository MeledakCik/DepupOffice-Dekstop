namespace DepupOfficeDesktop.Controls
{
    /// <summary>
    /// Ikon tambahan khusus desktop (gaya "Depup Solid" yang sama: isi penuh, kotak 24×24) untuk hal yang tidak ada di
    /// aplikasi Android: presentasi, pengaturan, alat Editor PDF, dan tombol Reader. Beberapa memakai bentuk Material Icons
    /// (Apache 2.0). Ditulis tangan, jadi tidak ikut tertimpa saat DepupIcons.g.cs dibuat ulang.
    /// </summary>
    internal static partial class DepupIcons
    {
        private static readonly float[] Id = { 1f, 0f, 0f, 1f, 0f, 0f };
        private static Vec One(string d, bool evenOdd = false) => new(24f, 24f, new[] { new P(d, evenOdd, null, Id) });

        private static readonly System.Collections.Generic.Dictionary<string, Vec> Extra = new()
        {
            // layar presentasi dengan grafik batang & penyangga
            ["slides"] = One("M4 3h16a2 2 0 0 1 2 2v9a2 2 0 0 1-2 2H4a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2zM4 5v9h16V5zM7 12h2V8H7zM11 12h2V7h-2zM15 12h2v-2h-2zM11 16h2v3h3v2H8v-2h3z", true),
            ["gear"] = One("M19.14 12.94c.04-.3.06-.61.06-.94 0-.32-.02-.64-.07-.94l2.03-1.58a.49.49 0 0 0 .12-.61l-1.92-3.32a.488.488 0 0 0-.59-.22l-2.39.96c-.5-.38-1.03-.7-1.62-.94l-.36-2.54a.484.484 0 0 0-.48-.41h-3.84c-.24 0-.43.17-.47.41l-.36 2.54c-.59.24-1.13.57-1.62.94l-2.39-.96c-.22-.08-.47 0-.59.22L2.74 8.87c-.12.21-.08.47.12.61l2.03 1.58c-.05.3-.09.63-.09.94s.02.64.07.94l-2.03 1.58a.49.49 0 0 0-.12.61l1.92 3.32c.12.22.37.29.59.22l2.39-.96c.5.38 1.03.7 1.62.94l.36 2.54c.05.24.24.41.48.41h3.84c.24 0 .44-.17.47-.41l.36-2.54c.59-.24 1.13-.56 1.62-.94l2.39.96c.22.08.47 0 .59-.22l1.92-3.32c.12-.22.07-.47-.12-.61l-2.01-1.58zM12 15.6c-1.98 0-3.6-1.62-3.6-3.6s1.62-3.6 3.6-3.6 3.6 1.62 3.6 3.6-1.62 3.6-3.6 3.6z", true),
            // halaman bertanda "#" (nomor halaman)
            ["page_number"] = new Vec(24f, 24f, new[]
            {
                new P("M6 2h9l5 5v13a2 2 0 0 1-2 2H6a2 2 0 0 1-2-2V4a2 2 0 0 1 2-2zM6 4v16h12V8h-4V4z", true, null, Id),
                new P("M9.6 11.5h1.5v6.5H9.6zM12.9 11.5h1.5v6.5h-1.5zM8.5 13h7v1.5h-7zM8.5 15.5h7V17h-7z", false, null, Id),
            }),
            ["blank_clean"] = One("M15 16h4v2h-4zm0-8h7v2h-7zm0 4h6v2h-6zM3 18c0 1.1.9 2 2 2h6c1.1 0 2-.9 2-2V8H3v10zM14 5h-3l-1-1H6L5 5H2v2h12z"),
            ["reorder"] = One("M16 17.01V10h-2v7.01h-3L15 21l4-3.99h-3zM9 3L5 6.99h3V14h2V6.99h3L9 3z"),
            ["save"] = One("M17 3H5c-1.11 0-2 .9-2 2v14c0 1.1.89 2 2 2h14c1.1 0 2-.9 2-2V7l-4-4zm-5 16c-1.66 0-3-1.34-3-3s1.34-3 3-3 3 1.34 3 3-1.34 3-3 3zm3-10H5V5h10v4z", true),
            ["cursor"] = One("M6 3v15.5l3.6-3.3 2.8 5.8 2.6-1.2-2.7-5.6H17.5z"),
            ["text"] = One("M5 4v3h5.5v12h3V7H19V4z"),
            ["text_edit"] = One("M18.41 5.8L17.2 4.59c-.78-.78-2.05-.78-2.83 0l-2.68 2.68L3 15.96V20h4.04l8.74-8.74 2.63-2.63c.79-.78.79-2.05 0-2.83zM6.21 18H5v-1.21l8.66-8.66 1.21 1.21L6.21 18zM11 20l4-4h6v4H11z", true),
            ["highlight"] = One("M22 24H2v-4h20v4zM13.06 5.19l3.75 3.75L7.75 18H4v-3.75l9.06-9.06zM17.88 7.87l-3.75-3.75 1.83-1.83a.996.996 0 0 1 1.41 0l2.34 2.34c.39.39.39 1.02 0 1.41l-1.83 1.83z"),
            ["rect"] = One("M18 4H6c-1.1 0-2 .9-2 2v12c0 1.1.9 2 2 2h12c1.1 0 2-.9 2-2V6c0-1.1-.9-2-2-2zm0 14H6V6h12v12z", true),
            // baris teks dengan satu baris tertutup blok hitam (redaksi)
            ["redact"] = One("M3 5h18v2H3zM3 10h18v5H3zM3 17h12v2H3z"),
            ["fit_width"] = One("M3 5h2v14H3zM19 5h2v14h-2zM8 11h8v2H8zM9.5 8.5L6 12l3.5 3.5zM14.5 8.5L18 12l-3.5 3.5z"),
            // sudut bingkai + halaman di tengah (beda dengan "full" = layar penuh)
            ["fit_page"] = One("M3 3h5v2H5v3H3zM16 3h5v5h-2V5h-3zM3 16h2v3h3v2H3zM19 16h2v5h-5v-2h3zM9 7h6a1 1 0 0 1 1 1v8a1 1 0 0 1-1 1H9a1 1 0 0 1-1-1V8a1 1 0 0 1 1-1z"),
            // panel samping (gambar mini halaman)
            ["sidebar"] = One("M3 4h18v16H3zM5 6h4v12H5zM11 6h8v12h-8z", true),
            ["doc_add"] = One("M14 2H6c-1.1 0-1.99.9-1.99 2L4 20c0 1.1.89 2 1.99 2H18c1.1 0 2-.9 2-2V8l-6-6zm2 14h-3v3h-2v-3H8v-2h3v-3h2v3h3v2zm-3-7V3.5L18.5 9H13z", true),
            ["link"] = One("M3.9 12c0-1.71 1.39-3.1 3.1-3.1h4V7H7c-2.76 0-5 2.24-5 5s2.24 5 5 5h4v-1.9H7c-1.71 0-3.1-1.39-3.1-3.1zM8 13h8v-2H8v2zm9-6h-4v1.9h4c1.71 0 3.1 1.39 3.1 3.1s-1.39 3.1-3.1 3.1h-4V17h4c2.76 0 5-2.24 5-5s-2.24-5-5-5z"),
            // lingkaran berisi huruf i (pesan informasi)
            ["info"] = One("M12 2C6.48 2 2 6.48 2 12s4.48 10 10 10 10-4.48 10-10S17.52 2 12 2zm1 15h-2v-6h2v6zm0-8h-2V7h2v2z", true),
            // segitiga berisi tanda seru (peringatan)
            ["warning"] = One("M1 21h22L12 2 1 21zm12-3h-2v-2h2v2zm0-4h-2v-4h2v4z", true),
            ["restore"] = One("M13 3c-4.97 0-9 4.03-9 9H1l3.89 3.89.07.14L9 12H6c0-3.87 3.13-7 7-7s7 3.13 7 7-3.13 7-7 7c-1.93 0-3.68-.79-4.94-2.06l-1.42 1.42C8.27 19.99 10.51 21 13 21c4.97 0 9-4.03 9-9s-4.03-9-9-9zm-1 5v5l4.28 2.54.72-1.21-3.5-2.08V8H12z"),
        };
    }
}
