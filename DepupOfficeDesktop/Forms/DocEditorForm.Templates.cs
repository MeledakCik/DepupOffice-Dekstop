using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using DepupOfficeDesktop.Controls;
using DepupOfficeDesktop.Core;
using DepupOfficeDesktop.Core.Office;

namespace DepupOfficeDesktop.Forms
{
    // Editor Word: dokumen baru dan templat. Bagian lain kelas ini ada di DocEditorForm*.cs.
    public partial class DocEditorForm
    {
        // ================================================================ dokumen baru & templat
        private static DocxDocument? NewBlank()
        {
            var dir = Path.Combine(Path.GetTempPath(), "DepupOffice", "word_new");
            Directory.CreateDirectory(dir);
            var path = Path.Combine(dir, "baru_" + Guid.NewGuid().ToString("N") + ".docx");
            // format dasar dari Setelan > Format Word, ditulis ke styles.xml dokumen (bukan format langsung per paragraf)
            var c = AppStorage.Config;
            var d = DocxDocument.CreateBlank(path, new DocxDocument.BlankFormat(
                c.DocFontFamily == 1 ? "Times New Roman" : "Calibri",
                c.DocFontSize is >= 6f and <= 72f ? c.DocFontSize : 12f,
                (int)Math.Round(240 * (c.DocLineSpacing is >= 1f and <= 3f ? c.DocLineSpacing : 1.15f)),
                160));
            if (d != null)
            {
                (int w, int h) = AppStorage.Config.DocPageSize switch { "Letter" => (12240, 15840), "F4" => (11907, 18720), _ => (11906, 16838) };
                int m = AppStorage.Config.DocMarginMode switch { 1 => 680, 2 => 2154, _ => 1417 };
                d.Page = new PageSetup(w, h, false, m, m, m, m);
            }
            return d;
        }

        private void ApplyTemplate(string key)
        {
            var first = _doc.Body.OfType<EPara>().FirstOrDefault();
            int tpl = first?.Origin ?? 0;
            _doc.Body.Clear();
            // huruf, ukuran & spasi berasal dari format dasar dokumen (styles.xml dokumen baru), bukan format langsung tiap paragraf:
            // yang tampil di editor sama dengan isi berkas dan tampilan Microsoft Word
            int textW = (_doc.Page ?? new PageSetup(11906, 16838, false, 1440, 1440, 1440, 1440)).TextWidth;
            int half = textW / 2;
            void P(string text, StdStyle style = StdStyle.Normal, bool bold = false, int align = 0, int indent = 0, int? after = null)
            {
                var pf = new ParaFmt(Style: style == StdStyle.Normal ? null : _doc.StyleId(style), Align: align == 0 ? null : align,
                    After: after, Left: indent == 0 ? null : indent);
                _doc.Body.Add(EPara.Blank(tpl, pf, bold ? CharFmt.EMPTY with { B = true } : null, text));
            }
            switch (key)
            {
                case TEMPLATE_SURAT:
                    // surat lamaran perorangan: tanggal & tanda tangan mulai dari tengah halaman, data diri dalam kolom sejajar
                    P($"(Kota), {Today()}", indent: half);
                    Fields(("Lampiran", "4 (empat) berkas"), ("Perihal", "Lamaran Pekerjaan"));
                    P("Kepada Yth.\nHRD Manager\nPT Nama Perusahaan\ndi Tempat");
                    P("Dengan hormat,");
                    P("Berdasarkan informasi lowongan pekerjaan yang saya peroleh, saya bermaksud mengajukan lamaran kerja untuk posisi yang tersedia di perusahaan Bapak/Ibu. Berikut data diri saya:", align: 3);
                    Fields(("Nama", "(Nama Lengkap)"), ("Tempat/Tanggal Lahir", "(Kota, Tanggal)"), ("Pendidikan Terakhir", "(Jenjang / Jurusan)"),
                        ("Alamat", "(Alamat Lengkap)"), ("No. HP", "(Nomor Aktif)"), ("Email", "(Alamat Email)"));
                    P("Sebagai bahan pertimbangan, saya lampirkan Curriculum Vitae, fotokopi ijazah, transkrip nilai, dan dokumen pendukung lainnya. Besar harapan saya untuk dapat diberikan kesempatan wawancara.", align: 3);
                    P("Demikian surat lamaran ini saya buat dengan sebenar-benarnya. Atas perhatian dan kesempatan yang diberikan, saya ucapkan terima kasih.", align: 3);
                    P("Hormat saya,\n\n\n\n(Nama Lengkap)", indent: half);
                    _displayName = "Surat Lamaran Kerja.docx";
                    break;
                case TEMPLATE_CV:
                    P("Curriculum Vitae", StdStyle.Title);
                    P("Data Pribadi & Riwayat Profesional", StdStyle.Subtitle);
                    P("Data Pribadi", StdStyle.H1);
                    Fields(("Nama Lengkap", "(Nama)"), ("Tempat/Tanggal Lahir", "(Kota, Tanggal)"), ("Jenis Kelamin", "(L/P)"),
                        ("Alamat", "(Alamat)"), ("No. HP", "(Nomor)"), ("Email", "(Email)"));
                    P("Ringkasan Profil", StdStyle.H1);
                    P("Profesional yang berorientasi pada hasil dengan pengalaman di bidang teknologi & administrasi. Terbiasa bekerja secara mandiri maupun dalam tim, teliti, dan mampu beradaptasi dengan cepat.", align: 3);
                    P("Pengalaman Kerja", StdStyle.H1);
                    P("(Tahun – Sekarang) — (Nama Perusahaan)\nPosisi: (Jabatan)\nTanggung jawab: (Uraikan pekerjaan dan pencapaian utama)");
                    P("Pendidikan", StdStyle.H1);
                    P("(Tahun – Tahun) — (Nama Institusi)\nJenjang / Jurusan: (S1 / Teknik Informatika)\nIPK: (Nilai)");
                    P("Keahlian", StdStyle.H1);
                    int bul = _doc.NumIdFor(true);
                    var skills = new[] { "Microsoft Office & Administrasi Dokumen", "Analisis Data & Pelaporan", "Komunikasi & Manajemen Proyek" };
                    for (int i = 0; i < skills.Length; i++)   // poin rapat; jarak paragraf biasa hanya setelah poin terakhir
                        _doc.Body.Add(EPara.Blank(tpl, new ParaFmt(NumId: bul, Ilvl: 0, After: i < skills.Length - 1 ? 0 : null), null, skills[i]));
                    _displayName = "Curriculum Vitae.docx";
                    break;
                case TEMPLATE_IZIN:
                    P($"(Kota), {Today()}", indent: half);
                    P("Kepada Yth.\n(Bapak/Ibu Wali Kelas / Atasan)\n(Nama Sekolah / Instansi)\ndi Tempat");
                    P("Perihal: Permohonan Izin", bold: true);
                    P("Dengan hormat,");
                    P("Yang bertanda tangan di bawah ini:");
                    Fields(("Nama", "(Nama Lengkap)"), ("Kelas / Jabatan", "(Kelas / Jabatan)"), ("Alamat", "(Alamat)"));
                    P("Dengan ini memohon izin tidak dapat mengikuti kegiatan belajar / bekerja pada hari (Hari), tanggal (Tanggal), dikarenakan (alasan, misalnya: sakit / keperluan keluarga yang tidak dapat ditinggalkan).", align: 3);
                    P("Demikian surat izin ini saya sampaikan. Atas perhatian dan izin yang diberikan, saya ucapkan terima kasih.", align: 3);
                    P("Hormat saya,\n\n\n\n(Nama Lengkap)", indent: half);
                    _displayName = "Surat Izin.docx";
                    break;
                case TEMPLATE_KET_RTRW:
                    Kop("RUKUN TETANGGA (RT) 00X / RUKUN WARGA (RW) 00X", "Kelurahan (Nama) · Kecamatan (Nama) · Kota/Kabupaten (Nama)");
                    P("SURAT KETERANGAN", bold: true, align: 1, after: 0);
                    P($"Nomor: (00X)/RT.00X/RW.00X/{RomanMonth()}/{DateTime.Now.Year}", align: 1);
                    P("Yang bertanda tangan di bawah ini Ketua RT 00X / RW 00X Kelurahan (Nama), Kecamatan (Nama), menerangkan bahwa:", align: 3);
                    Fields(("Nama", "(Nama Lengkap)"), ("NIK", "(16 digit NIK)"), ("Tempat/Tgl Lahir", "(Kota, Tanggal)"), ("Jenis Kelamin", "(Laki-laki / Perempuan)"),
                        ("Agama", "(Agama)"), ("Pekerjaan", "(Pekerjaan)"), ("Alamat", "(Alamat Lengkap)"));
                    P("Adalah benar warga kami yang berdomisili di alamat tersebut di atas. Surat keterangan ini dibuat untuk keperluan (keperluan, misalnya: pengurusan KTP / KK / SKCK / domisili usaha).", align: 3);
                    P("Demikian surat keterangan ini dibuat dengan sebenarnya untuk dapat dipergunakan sebagaimana mestinya.", align: 3);
                    SignTable("Ketua RW 00X", "Ketua RT 00X", dated: true, leftLead: "Mengetahui,");
                    _displayName = "Surat Keterangan RT-RW.docx";
                    break;
                case TEMPLATE_UNDANGAN:
                    Kop("(NAMA ORGANISASI, misalnya KARANG TARUNA ...)", "Sekretariat: (Alamat) · Telp: (Nomor)");
                    Fields(("Nomor", $"(00X)/UND/(Singkatan)/{RomanMonth()}/{DateTime.Now.Year}"), ("Lampiran", "-"), ("Perihal", "Undangan Rapat"));
                    P($"(Kota), {Today()}", align: 2);
                    P("Kepada Yth.\nSeluruh Pengurus dan Anggota\n(Nama Organisasi)\ndi Tempat");
                    P("Dengan hormat,");
                    P("Sehubungan dengan (maksud rapat, misalnya: persiapan kegiatan peringatan HUT RI), kami mengundang Saudara/i untuk hadir dalam rapat yang akan dilaksanakan pada:", align: 3);
                    Fields(("Hari / Tanggal", "(Hari, Tanggal)"), ("Waktu", "(Jam) WIB s.d. selesai"), ("Tempat", "(Lokasi)"),
                        ("Acara", "1. (Agenda pertama)\n2. (Agenda kedua)\n3. Lain-lain"));
                    P("Mengingat pentingnya acara tersebut, kami mengharapkan kehadiran Saudara/i tepat waktu. Atas perhatian dan kehadirannya, kami ucapkan terima kasih.", align: 3);
                    SignTable("Ketua", "Sekretaris");
                    _displayName = "Undangan Rapat.docx";
                    break;
                case TEMPLATE_NOTULEN:
                    P("Notulen Rapat", StdStyle.Title);
                    P("(Nama Organisasi)", StdStyle.Subtitle);
                    Fields(("Hari / Tanggal", "(Hari, Tanggal)"), ("Waktu", "(Jam mulai) – (Jam selesai) WIB"), ("Tempat", "(Lokasi)"),
                        ("Pimpinan Rapat", "(Nama)"), ("Notulis", "(Nama)"), ("Peserta", "(Jumlah) orang (daftar hadir terlampir)"));
                    P("Agenda", StdStyle.H1);
                    P("1. (Agenda pertama)\n2. (Agenda kedua)\n3. Lain-lain");
                    P("Jalannya Rapat", StdStyle.H1);
                    P("1. Rapat dibuka oleh (Nama) pada pukul (Jam) WIB.\n2. (Ringkasan pembahasan agenda pertama).\n3. (Ringkasan pembahasan agenda kedua).", align: 3);
                    P("Keputusan / Kesimpulan", StdStyle.H1);
                    P("1. (Keputusan pertama)\n2. (Keputusan kedua)");
                    P("Tindak Lanjut", StdStyle.H1);
                    GridTable(new[] { "No", "Kegiatan", "Penanggung Jawab", "Batas Waktu" }, 4, new[] { 1, 5, 3, 3 }, numbered: true);
                    P("Rapat ditutup pada pukul (Jam) WIB.");
                    SignTable("Pimpinan Rapat", "Notulis", dated: true);
                    _displayName = "Notulen Rapat.docx";
                    break;
                case TEMPLATE_HADIR:
                    P("Daftar Hadir", StdStyle.Title);
                    Fields(("Kegiatan", "(Nama Kegiatan / Rapat)"), ("Hari / Tanggal", "(Hari, Tanggal)"), ("Tempat", "(Lokasi)"));
                    GridTable(new[] { "No", "Nama", "Jabatan / Alamat", "No. HP", "Tanda tangan" }, 20, new[] { 1, 5, 4, 3, 3 }, numbered: true);
                    P($"(Kota), {Today()}\nMengetahui,\nKetua\n\n\n\n(Nama Lengkap)", indent: half);
                    _displayName = "Daftar Hadir.docx";
                    break;
                case TEMPLATE_PROPOSAL:
                    P("Proposal Kegiatan", StdStyle.Title);
                    P($"(Nama Kegiatan) · (Nama Organisasi) · {DateTime.Now.Year}", StdStyle.Subtitle);
                    P("I. Latar Belakang", StdStyle.H1);
                    P("(Jelaskan alasan kegiatan perlu diadakan, kondisi saat ini, dan manfaatnya bagi warga / anggota.)", align: 3);
                    P("II. Nama Kegiatan", StdStyle.H1);
                    P("(Nama lengkap kegiatan)");
                    P("III. Tujuan", StdStyle.H1);
                    P("1. (Tujuan pertama)\n2. (Tujuan kedua)\n3. (Tujuan ketiga)");
                    P("IV. Sasaran / Peserta", StdStyle.H1);
                    P("(Siapa peserta dan perkiraan jumlahnya.)");
                    P("V. Waktu dan Tempat", StdStyle.H1);
                    Fields(("Hari / Tanggal", "(Hari, Tanggal)"), ("Waktu", "(Jam) WIB s.d. selesai"), ("Tempat", "(Lokasi)"));
                    P("VI. Susunan Panitia", StdStyle.H1);
                    GridTable(new[] { "No", "Jabatan", "Nama" }, 6, new[] { 1, 4, 6 }, numbered: true,
                        fill: new[] { "Penanggung Jawab", "Ketua Pelaksana", "Sekretaris", "Bendahara", "Sie Acara", "Sie Perlengkapan" });
                    P("VII. Rencana Anggaran Biaya", StdStyle.H1);
                    GridTable(new[] { "No", "Uraian", "Jumlah", "Harga Satuan (Rp)", "Total (Rp)" }, 5, new[] { 1, 5, 2, 3, 3 }, numbered: true,
                        footer: new[] { "", "TOTAL", "", "", "(Jumlah)" });
                    P("VIII. Penutup", StdStyle.H1);
                    P("Demikian proposal ini kami susun. Besar harapan kami atas dukungan dan partisipasi Bapak/Ibu demi terlaksananya kegiatan ini. Atas perhatian dan bantuannya, kami ucapkan terima kasih.", align: 3);
                    SignTable("Ketua Pelaksana", "Sekretaris", dated: true);
                    P("Mengetahui,\n(Ketua Organisasi / Lurah / Kepala Desa)\n\n\n\n(Nama Lengkap)", align: 1);
                    _displayName = "Proposal Kegiatan.docx";
                    break;
                default:
                    P("");
                    break;
            }
            if (_doc.Body.Count == 0 || _doc.Body[^1] is not EPara) P("");

            // ---- bantuan templat
            // lebar teks (twip) dengan huruf dasar dokumen, untuk kolom label & garis kop: lebar tipografis (tanpa hinting
            // layar, tidak bergantung DPI) seperti tata letak Word dan hasil cetak
            float TextTwips(string s)
            {
                var rb = _doc.RunBase(new ParaFmt());
                using var font = new Font(string.IsNullOrWhiteSpace(rb.Font) ? "Calibri" : rb.Font!, (rb.Sz ?? 22) / 2f, GraphicsUnit.Point);
                using var bmp = new Bitmap(1, 1);
                using var g = Graphics.FromImage(bmp);
                g.PageUnit = GraphicsUnit.Point;
                return g.MeasureString(s, font, PointF.Empty, StringFormat.GenericTypographic).Width * 20f;
            }
            void Kop(string org, string addr)
            {
                P(org, bold: true, align: 1, after: 0);
                P(addr, align: 1, after: 0);
                // garis kop selebar teks (tanpa terlipat ke baris kedua pada huruf besar atau margin lebar)
                int n = Math.Clamp((int)((textW - 60) / Math.Max(1f, TextTwips("__________") / 10f)), 10, 200);
                P(new string('_', n), align: 1);
            }
            // blok data "Nama : …" sebagai tabel tanpa garis: titik dua selalu sejajar, berapa pun jenis & ukuran hurufnya
            void Fields(params (string Label, string Value)[] rows)
            {
                const int pad = 2 * 108;   // margin sel kiri + kanan (tblCellMar tabel baru)
                int labelW = (int)Math.Ceiling(rows.Max(r => TextTwips(r.Label)) * 1.05f + pad + 160);   // cadangan untuk huruf pengganti
                labelW = Math.Clamp((labelW + 49) / 50 * 50, 1134, half);
                int colonW = (int)Math.Ceiling(TextTwips(":") + pad + 60);
                var list = new List<ERow>();
                for (int i = 0; i < rows.Length; i++)
                {
                    int? after = i < rows.Length - 1 ? 0 : null;   // baris rapat; jarak paragraf biasa setelah baris terakhir
                    ECell C(string t) => new(-1, new List<EPara> { EPara.Blank(tpl, new ParaFmt(After: after), null, t) });
                    list.Add(new ERow(-1, new List<ECell> { C(rows[i].Label), C(":"), C(rows[i].Value) }));
                }
                _doc.Body.Add(new ETable(-1, list, new List<int> { labelW, colonW, textW - labelW - colonW }, true, bordered: false));
            }
            ECell Cell(string text, bool bold = false) =>
                new(-1, new List<EPara> { EPara.Blank(tpl, new ParaFmt(After: 0), bold ? CharFmt.EMPTY with { B = true } : null, text) });
            void GridTable(string[] header, int rows, int[] weights, bool numbered = false, string[]? fill = null, string[]? footer = null)
            {
                int sum = weights.Sum();
                var grid = weights.Select(w => textW * w / sum).ToList();
                var list = new List<ERow> { new(-1, header.Select(h => Cell(h, true)).ToList()) };
                for (int r = 1; r <= rows; r++)
                    list.Add(new ERow(-1, header.Select((_, c) => Cell(c == 0 && numbered ? r.ToString() : c == 1 && fill != null && r - 1 < fill.Length ? fill[r - 1] : "")).ToList()));
                if (footer != null) list.Add(new ERow(-1, footer.Select(t => Cell(t, true)).ToList()));
                _doc.Body.Add(new ETable(-1, list, grid, true));
                P("");
            }
            // dua kolom tanda tangan; dated: tempat & tanggal tepat di atas penanda tangan kanan, leftLead (mis. "Mengetahui,") sejajar di kiri
            void SignTable(string left, string right, bool dated = false, string? leftLead = null)
            {
                ECell Sign(string? lead, string role)
                {
                    EPara Line(string t = "", bool bold = false, bool last = false) =>
                        EPara.Blank(tpl, new ParaFmt(Align: 1, After: last ? null : 0), bold ? CharFmt.EMPTY with { B = true } : null, t);
                    var ps = new List<EPara>();
                    if (dated || leftLead != null) ps.Add(Line(lead ?? ""));
                    ps.Add(Line(role));
                    ps.Add(Line()); ps.Add(Line()); ps.Add(Line());
                    ps.Add(Line("(Nama Lengkap)", bold: true, last: true));
                    return new ECell(-1, ps);
                }
                _doc.Body.Add(new ETable(-1, new List<ERow> { new(-1, new List<ECell> { Sign(leftLead, left), Sign(dated ? $"(Kota), {Today()}" : null, right) }) },
                    new List<int> { half, textW - half }, true, bordered: false));
            }
        }

        private static string Today() => DateTime.Now.ToString("d MMMM yyyy", new System.Globalization.CultureInfo("id-ID"));
        private static string RomanMonth() => new[] { "I", "II", "III", "IV", "V", "VI", "VII", "VIII", "IX", "X", "XI", "XII" }[DateTime.Now.Month - 1];
    }
}
