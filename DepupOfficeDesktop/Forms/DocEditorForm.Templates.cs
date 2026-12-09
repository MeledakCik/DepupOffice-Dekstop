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
            var d = DocxDocument.CreateBlank(path);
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
            string? font = AppStorage.Config.DocFontFamily == 1 ? "Times New Roman" : null;
            void P(string text, StdStyle style = StdStyle.Normal, bool bold = false, int align = 0)
            {
                var f = CharFmt.EMPTY with { B = bold ? true : null, Font = font };
                var pf = new ParaFmt(Style: style == StdStyle.Normal ? null : _doc.StyleId(style), Align: align == 0 ? null : align);
                if (AppStorage.Config.DocLineSpacing is > 0 and var ls && Math.Abs(ls - 1f) > 0.01f) pf = pf with { Line = (int)(240 * ls), LineRule = "auto" };
                _doc.Body.Add(EPara.Blank(tpl, pf, f, text));
            }
            switch (key)
            {
                case TEMPLATE_SURAT:
                    // format surat lamaran perorangan: tempat & tanggal, perihal, tujuan (tanpa nomor surat seperti surat dinas)
                    P($"(Kota), {DateTime.Now.ToString("d MMMM yyyy", new System.Globalization.CultureInfo("id-ID"))}", align: 2);
                    P("Perihal: Lamaran Pekerjaan\nLampiran: 4 (empat) berkas");
                    P("Kepada Yth.\nHRD Manager\nPT Nama Perusahaan\ndi Tempat", bold: true);
                    P("Dengan hormat,");
                    P("Berdasarkan informasi lowongan pekerjaan yang saya peroleh, saya bermaksud mengajukan lamaran kerja untuk posisi yang tersedia di perusahaan Bapak/Ibu.", align: 3);
                    P("Nama: (Nama Lengkap)\nTempat/Tanggal Lahir: (Kota, Tanggal)\nPendidikan Terakhir: (Jenjang / Jurusan)\nAlamat: (Alamat Lengkap)\nNo. HP: (Nomor Aktif)\nEmail: (Alamat Email)");
                    P("Sebagai bahan pertimbangan, saya lampirkan Curriculum Vitae, fotokopi ijazah, transkrip nilai, dan dokumen pendukung lainnya. Besar harapan saya untuk dapat diberikan kesempatan wawancara.", align: 3);
                    P("Demikian surat lamaran ini saya buat dengan sebenar-benarnya. Atas perhatian dan kesempatan yang diberikan, saya ucapkan terima kasih.", align: 3);
                    P("Hormat saya,\n\n\n(Nama Lengkap)", align: 2);
                    _displayName = "Surat Lamaran Kerja.docx";
                    break;
                case TEMPLATE_CV:
                    P("Curriculum Vitae", StdStyle.Title);
                    P("Data Pribadi & Riwayat Profesional", StdStyle.Subtitle);
                    P("Data Pribadi", StdStyle.H1);
                    P("Nama Lengkap: (Nama)\nTempat/Tanggal Lahir: (Kota, Tanggal)\nJenis Kelamin: (L/P)\nAlamat: (Alamat)\nNo. HP: (Nomor)\nEmail: (Email)");
                    P("Ringkasan Profil", StdStyle.H1);
                    P("Profesional yang berorientasi pada hasil dengan pengalaman di bidang teknologi & administrasi. Terbiasa bekerja secara mandiri maupun dalam tim, teliti, dan mampu beradaptasi dengan cepat.", align: 3);
                    P("Pengalaman Kerja", StdStyle.H1);
                    P("(Tahun – Sekarang) — (Nama Perusahaan)\nPosisi: (Jabatan)\nTanggung jawab: (Uraikan pekerjaan dan pencapaian utama)");
                    P("Pendidikan", StdStyle.H1);
                    P("(Tahun – Tahun) — (Nama Institusi)\nJenjang / Jurusan: (S1 / Teknik Informatika)\nIPK: (Nilai)");
                    P("Keahlian", StdStyle.H1);
                    int bul = _doc.NumIdFor(true);
                    foreach (var s in new[] { "Microsoft Office & Administrasi Dokumen", "Analisis Data & Pelaporan", "Komunikasi & Manajemen Proyek" })
                        _doc.Body.Add(EPara.Blank(tpl, new ParaFmt(NumId: bul, Ilvl: 0), CharFmt.EMPTY with { Font = font }, s));
                    _displayName = "Curriculum Vitae.docx";
                    break;
                case TEMPLATE_IZIN:
                    P($"(Kota), {Today()}", align: 2);
                    P("Kepada Yth.\n(Bapak/Ibu Wali Kelas / Atasan)\n(Nama Sekolah / Instansi)\ndi Tempat");
                    P("Perihal: Permohonan Izin", bold: true);
                    P("Dengan hormat,");
                    P("Yang bertanda tangan di bawah ini:");
                    P("Nama\t\t: (Nama Lengkap)\nKelas / Jabatan\t: (Kelas / Jabatan)\nAlamat\t\t: (Alamat)");
                    P("Dengan ini memohon izin tidak dapat mengikuti kegiatan belajar / bekerja pada hari (Hari), tanggal (Tanggal), dikarenakan (alasan, misalnya: sakit / keperluan keluarga yang tidak dapat ditinggalkan).", align: 3);
                    P("Demikian surat izin ini saya sampaikan. Atas perhatian dan izin yang diberikan, saya ucapkan terima kasih.", align: 3);
                    P("Hormat saya,\n\n\n\n(Nama Lengkap)", align: 2);
                    _displayName = "Surat Izin.docx";
                    break;
                case TEMPLATE_KET_RTRW:
                    Kop("RUKUN TETANGGA (RT) 00X / RUKUN WARGA (RW) 00X", "Kelurahan (Nama) · Kecamatan (Nama) · Kota/Kabupaten (Nama)");
                    P("SURAT KETERANGAN", bold: true, align: 1);
                    P($"Nomor: (00X)/RT.00X/RW.00X/{RomanMonth()}/{DateTime.Now.Year}", align: 1);
                    P("Yang bertanda tangan di bawah ini Ketua RT 00X / RW 00X Kelurahan (Nama), Kecamatan (Nama), menerangkan bahwa:", align: 3);
                    P("Nama\t\t: (Nama Lengkap)\nNIK\t\t: (16 digit NIK)\nTempat/Tgl Lahir\t: (Kota, Tanggal)\nJenis Kelamin\t: (Laki-laki / Perempuan)\nAgama\t\t: (Agama)\nPekerjaan\t\t: (Pekerjaan)\nAlamat\t\t: (Alamat Lengkap)");
                    P("Adalah benar warga kami yang berdomisili di alamat tersebut di atas. Surat keterangan ini dibuat untuk keperluan (keperluan, misalnya: pengurusan KTP / KK / SKCK / domisili usaha).", align: 3);
                    P("Demikian surat keterangan ini dibuat dengan sebenarnya untuk dapat dipergunakan sebagaimana mestinya.", align: 3);
                    P($"(Kota), {Today()}", align: 2);
                    SignTable("Ketua RW 00X", "Ketua RT 00X");
                    _displayName = "Surat Keterangan RT-RW.docx";
                    break;
                case TEMPLATE_UNDANGAN:
                    Kop("(NAMA ORGANISASI, misalnya KARANG TARUNA ...)", "Sekretariat: (Alamat) · Telp: (Nomor)");
                    P($"Nomor\t: (00X)/UND/(Singkatan)/{RomanMonth()}/{DateTime.Now.Year}\nLampiran\t: -\nPerihal\t: Undangan Rapat");
                    P($"(Kota), {Today()}", align: 2);
                    P("Kepada Yth.\nSeluruh Pengurus dan Anggota\n(Nama Organisasi)\ndi Tempat");
                    P("Dengan hormat,");
                    P("Sehubungan dengan (maksud rapat, misalnya: persiapan kegiatan peringatan HUT RI), kami mengundang Saudara/i untuk hadir dalam rapat yang akan dilaksanakan pada:", align: 3);
                    P("Hari / Tanggal\t: (Hari, Tanggal)\nWaktu\t\t: (Jam) WIB s.d. selesai\nTempat\t\t: (Lokasi)\nAcara\t\t: 1. (Agenda pertama)\n\t\t  2. (Agenda kedua)\n\t\t  3. Lain-lain");
                    P("Mengingat pentingnya acara tersebut, kami mengharapkan kehadiran Saudara/i tepat waktu. Atas perhatian dan kehadirannya, kami ucapkan terima kasih.", align: 3);
                    SignTable("Ketua", "Sekretaris");
                    _displayName = "Undangan Rapat.docx";
                    break;
                case TEMPLATE_NOTULEN:
                    P("Notulen Rapat", StdStyle.Title);
                    P("(Nama Organisasi)", align: 1);
                    P("Hari / Tanggal\t: (Hari, Tanggal)\nWaktu\t\t: (Jam mulai) – (Jam selesai) WIB\nTempat\t\t: (Lokasi)\nPimpinan Rapat\t: (Nama)\nNotulis\t\t: (Nama)\nPeserta\t\t: (Jumlah) orang (daftar hadir terlampir)");
                    P("Agenda", StdStyle.H1);
                    P("1. (Agenda pertama)\n2. (Agenda kedua)\n3. Lain-lain");
                    P("Jalannya Rapat", StdStyle.H1);
                    P("1. Rapat dibuka oleh (Nama) pada pukul (Jam) WIB.\n2. (Ringkasan pembahasan agenda pertama).\n3. (Ringkasan pembahasan agenda kedua).", align: 3);
                    P("Keputusan / Kesimpulan", StdStyle.H1);
                    P("1. (Keputusan pertama)\n2. (Keputusan kedua)");
                    P("Tindak Lanjut", StdStyle.H1);
                    GridTable(new[] { "No", "Kegiatan", "Penanggung Jawab", "Batas Waktu" }, 4, new[] { 1, 5, 3, 3 }, numbered: true);
                    P("Rapat ditutup pada pukul (Jam) WIB.");
                    P($"(Kota), {Today()}", align: 2);
                    SignTable("Pimpinan Rapat", "Notulis");
                    _displayName = "Notulen Rapat.docx";
                    break;
                case TEMPLATE_HADIR:
                    P("Daftar Hadir", StdStyle.Title);
                    P("Kegiatan\t\t: (Nama Kegiatan / Rapat)\nHari / Tanggal\t: (Hari, Tanggal)\nTempat\t\t: (Lokasi)");
                    GridTable(new[] { "No", "Nama", "Jabatan / Alamat", "No. HP", "Tanda tangan" }, 20, new[] { 1, 5, 4, 3, 3 }, numbered: true);
                    P($"(Kota), {Today()}", align: 2);
                    P("Mengetahui,\nKetua\n\n\n\n(Nama Lengkap)", align: 2);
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
                    P("Hari / Tanggal\t: (Hari, Tanggal)\nWaktu\t\t: (Jam) WIB s.d. selesai\nTempat\t\t: (Lokasi)");
                    P("VI. Susunan Panitia", StdStyle.H1);
                    GridTable(new[] { "No", "Jabatan", "Nama" }, 6, new[] { 1, 4, 6 }, numbered: true,
                        fill: new[] { "Penanggung Jawab", "Ketua Pelaksana", "Sekretaris", "Bendahara", "Sie Acara", "Sie Perlengkapan" });
                    P("VII. Rencana Anggaran Biaya", StdStyle.H1);
                    GridTable(new[] { "No", "Uraian", "Jumlah", "Harga Satuan (Rp)", "Total (Rp)" }, 5, new[] { 1, 5, 2, 3, 3 }, numbered: true,
                        footer: new[] { "", "TOTAL", "", "", "(Jumlah)" });
                    P("VIII. Penutup", StdStyle.H1);
                    P("Demikian proposal ini kami susun. Besar harapan kami atas dukungan dan partisipasi Bapak/Ibu demi terlaksananya kegiatan ini. Atas perhatian dan bantuannya, kami ucapkan terima kasih.", align: 3);
                    P($"(Kota), {Today()}", align: 2);
                    SignTable("Ketua Pelaksana", "Sekretaris");
                    P("Mengetahui,\n(Ketua Organisasi / Lurah / Kepala Desa)\n\n\n\n(Nama Lengkap)", align: 1);
                    _displayName = "Proposal Kegiatan.docx";
                    break;
                default:
                    P("");
                    break;
            }
            if (_doc.Body.Count == 0 || _doc.Body[^1] is not EPara) P("");

            // ---- bantuan template
            void Kop(string org, string addr)
            {
                P(org, bold: true, align: 1);
                P(addr, align: 1);
                P("______________________________________________________________", align: 1);
            }
            ECell Cell(string text, bool bold = false) =>
                new(-1, new List<EPara> { EPara.Blank(tpl, new ParaFmt(After: 0), CharFmt.EMPTY with { B = bold ? true : null, Font = font }, text) });
            void GridTable(string[] header, int rows, int[] weights, bool numbered = false, string[]? fill = null, string[]? footer = null)
            {
                int tw = (_doc.Page ?? new PageSetup(11906, 16838, false, 1440, 1440, 1440, 1440)).TextWidth;
                int sum = weights.Sum();
                var grid = weights.Select(w => tw * w / sum).ToList();
                var list = new List<ERow> { new(-1, header.Select(h => Cell(h, true)).ToList()) };
                for (int r = 1; r <= rows; r++)
                    list.Add(new ERow(-1, header.Select((_, c) => Cell(c == 0 && numbered ? r.ToString() : c == 1 && fill != null && r - 1 < fill.Length ? fill[r - 1] : "")).ToList()));
                if (footer != null) list.Add(new ERow(-1, footer.Select(t => Cell(t, true)).ToList()));
                _doc.Body.Add(new ETable(-1, list, grid, true));
                P("");
            }
            void SignTable(string left, string right)
            {
                int tw = (_doc.Page ?? new PageSetup(11906, 16838, false, 1440, 1440, 1440, 1440)).TextWidth;
                ECell Sign(string role) => new(-1, new List<EPara>
                {
                    EPara.Blank(tpl, new ParaFmt(Align: 1, After: 0), CharFmt.EMPTY with { Font = font }, role),
                    EPara.Blank(tpl, new ParaFmt(Align: 1, After: 0)), EPara.Blank(tpl, new ParaFmt(Align: 1, After: 0)), EPara.Blank(tpl, new ParaFmt(Align: 1, After: 0)),
                    EPara.Blank(tpl, new ParaFmt(Align: 1, After: 0), CharFmt.EMPTY with { Font = font, B = true }, "(Nama Lengkap)")
                });
                _doc.Body.Add(new ETable(-1, new List<ERow> { new(-1, new List<ECell> { Sign(left), Sign(right) }) }, new List<int> { tw / 2, tw - tw / 2 }, true, bordered: false));
            }
        }

        private static string Today() => DateTime.Now.ToString("d MMMM yyyy", new System.Globalization.CultureInfo("id-ID"));
        private static string RomanMonth() => new[] { "I", "II", "III", "IV", "V", "VI", "VII", "VIII", "IX", "X", "XI", "XII" }[DateTime.Now.Month - 1];
    }
}
