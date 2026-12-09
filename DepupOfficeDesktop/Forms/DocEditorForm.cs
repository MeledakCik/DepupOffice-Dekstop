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
    /// <summary>
    /// Editor Dokumen Word (.docx) — port DocEditorActivity.kt Android v4.1 di atas <see cref="DocxDocument"/>.
    /// Berkas asli TIDAK ditulis ulang dari nol: hanya teks/format/paragraf/tabel/gambar yang diubah pengguna yang disunting,
    /// sehingga tabel kompleks, gambar, header/footer, kotak teks, dan format lain tetap utuh setelah disimpan.
    /// </summary>
    public partial class DocEditorForm : Form, IMessageFilter, IEditorWindow
    {
        public const string TEMPLATE_SURAT = "surat";
        public const string TEMPLATE_CV = "cv";
        public const string TEMPLATE_BLANK = "blank";
        // template organisasi & administrasi warga (DocTemplates.kt Android)
        public const string TEMPLATE_IZIN = "izin", TEMPLATE_KET_RTRW = "ket_rtrw", TEMPLATE_UNDANGAN = "undangan",
            TEMPLATE_NOTULEN = "notulen", TEMPLATE_HADIR = "hadir", TEMPLATE_PROPOSAL = "proposal";

        /// <summary>(kunci, judul, keterangan) template organisasi untuk galeri di tab Buat.</summary>
        public static readonly (string Key, string Title, string Sub)[] OrgTemplates =
        {
            (TEMPLATE_IZIN, "Surat Izin", "Tidak masuk sekolah / kerja"),
            (TEMPLATE_KET_RTRW, "Surat Keterangan RT/RW", "Domisili / pengantar"),
            (TEMPLATE_UNDANGAN, "Undangan Rapat", "Rapat pengurus / warga"),
            (TEMPLATE_NOTULEN, "Notulen Rapat", "Catatan hasil rapat"),
            (TEMPLATE_HADIR, "Daftar Hadir", "Tabel nama & tanda tangan"),
            (TEMPLATE_PROPOSAL, "Proposal Kegiatan", "Latar belakang s.d. anggaran"),
        };

        /// <summary>Password "Batasi Pengeditan" yang akan dipasang saat simpan (null = tidak diubah).</summary>
        private string? _protectPw;
        private bool _removeProtection;
        /// <summary>Dokumen terkunci & password tidak dimasukkan: editor ditutup, dokumen dibuka di Reader.</summary>
        private bool _readOnlyRejected;

        protected override void OnShown(EventArgs e)
        {
            base.OnShown(e);
            if (_readOnlyRejected && _savePath != null)
            {
                var path = _savePath;
                _dirty = false;
                BeginInvoke(new Action(() =>
                {
                    Hide();
                    using (var v = new ViewerForm(path)) v.ShowDialog(Owner ?? EditorWindows.HostOf(this));
                    Close();
                }));
            }
        }

        private DocxDocument _doc = null!;
        private string? _savePath;            // null = dokumen baru (Simpan → pilih nama)
        private AutoRecover? _recover;
        private Recovery.Entry? _recovered;
        private Controls.NoticeBar? _recoveredNotice;
        private string _displayName;
        private bool _dirty;
        private float _zoom = 1f;

        private DocViewport _vp = null!;
        private Label _titleLbl = null!, _statusLbl = null!;
        private ComboBox _cmbStyle = null!, _cmbFont = null!, _cmbSize = null!;
        private ParaBox? _current;
        private readonly List<List<EBlock>> _undo = new(), _redo = new();
        private readonly System.Windows.Forms.Timer _snapTimer = new() { Interval = 900 };
        /// <summary>Jumlah kata di bilah status diperbarui setelah jeda mengetik (menghitung seluruh dokumen).</summary>
        private readonly System.Windows.Forms.Timer _statusTimer = new() { Interval = 700 };
        private bool _typingSnapshotTaken;
        private bool _loadingUi;
        private Dictionary<EPara, string> _labels = new();

        internal float PxScale => DeviceDpi / 96f * _zoom;
        internal int Px(int twips) => (int)Math.Round(twips / 15.0 * PxScale);

        public DocEditorForm(string? filePath = null, string? templateKey = null, Recovery.Entry? recovered = null)
        {
            Text = "Editor Word — " + Theme.AppName;
            Theme.SetDpi(DeviceDpi);   // ukuran tombol & teks mengikuti skala layar (juga bila dibuka langsung)
            Size = new Size(Theme.S(1180), Theme.S(820));
            MinimumSize = new Size(Theme.S(820), Theme.S(560));
            StartPosition = FormStartPosition.CenterParent;
            BackColor = Theme.BG;
            KeyPreview = true;
            _displayName = "Dokumen Baru";

            if (!string.IsNullOrEmpty(filePath) && File.Exists(filePath))
            {
                var d = DocxDocument.Open(filePath);
                if (d == null)
                {
                    Msg.Show("Berkas ini bukan dokumen Word (.docx) yang valid.", "Editor Word", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    d = NewBlank();
                }
                else { _savePath = filePath; _displayName = Path.GetFileName(filePath); }
                _doc = d!;
                // "Batasi Pengeditan" (hanya-baca + password): seperti Word, mengedit butuh password
                if (_savePath != null && DocxProtect.Of(_savePath) is { } prot)
                {
                    string? msg = null;
                    while (true)
                    {
                        var pw = PdfPasswordDialog.Ask(null, _displayName + " (dikunci hanya-baca)", msg);
                        if (pw == null) { _readOnlyRejected = true; break; }
                        if (prot.Check(pw)) break;
                        msg = "Password salah. Coba lagi, atau Batal untuk membuka di Reader (hanya-baca).";
                    }
                }
            }
            else
            {
                _doc = NewBlank()!;
                ApplyTemplate(templateKey ?? TEMPLATE_BLANK);
            }

            // dokumen hasil pemulihan: sumbernya salinan sementara, tujuan Simpan tetap berkas aslinya
            if (recovered != null)
            {
                _recovered = recovered;
                _savePath = AutoRecover.UsableOriginal(recovered);
                if (!string.IsNullOrWhiteSpace(recovered.DisplayName)) _displayName = recovered.DisplayName;
                _dirty = true;
            }

            BuildUi();
            RebuildDocument();
            _snapTimer.Tick += (s, e) => { _snapTimer.Stop(); _typingSnapshotTaken = false; };
            _statusTimer.Tick += (s, e) => { _statusTimer.Stop(); if (!IsDisposed) UpdateStatus(); };
            Application.AddMessageFilter(this);
            _recover = new AutoRecover(this, "docx", () => _dirty, p => _doc.Save(p),
                e => { e.OriginalPath = _savePath; e.DisplayName = _displayName; }, recovered);
            FormClosed += (s, e) =>
            {
                Application.RemoveMessageFilter(this);
                _snapTimer.Dispose();
                _statusTimer.Dispose();
                _recover?.Closed();
                _recover?.Dispose();
                ReleaseGlyphFonts();
            };
        }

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

        // ================================================================ UI (pita gaya Microsoft Word)
        private readonly ToolTip _tips = new();
        private OfficeRibbon _ribbon = null!;
        private OfficeStatusBar _statusBar = null!;
        private readonly Dictionary<string, OfficeButton> _marks = new();

        /// <summary>Tombol pita: aksi lalu fokus kembali ke paragraf (pilihan teks tetap).</summary>
        private OfficeButton Btn(string glyph, string label, string tip, Action act, OfficeButtonKind kind = OfficeButtonKind.Small, bool menu = false)
        {
            var b = new OfficeButton(glyph, label, tip, kind) { DropDown = menu };
            b.Click += (s, e) => { act(); if (!menu) _current?.Focus(); };
            _tips.SetToolTip(b, tip);
            return b;
        }

        private OfficeButton Icon(string glyph, string tip, Action act, bool menu = false) => Btn(glyph, "", tip, act, OfficeButtonKind.Icon, menu);

        private OfficeButton Mark(string key, OfficeButton b) { _marks[key] = b; return b; }

        private void BuildUi()
        {
            int S(int v) => Theme.S(v);
            // ---- bilah judul: Kembali · W · Simpan/Urungkan/Ulangi · judul · Pratinjau · Simpan
            _titleLbl = new Label { AutoSize = true, Font = Theme.FontHead(12f), ForeColor = Theme.TEXT, UseMnemonic = false };
            var top = new OfficeHeader(OfficeApp.Word, _titleLbl, Close);
            top.AddQuick("save", "Simpan (Ctrl+S)", () => Save());
            top.AddQuick("undo", "Urungkan (Ctrl+Z)", Undo);
            top.AddQuick("redo", "Ulangi (Ctrl+Y)", Redo);
            top.AddAction("Pratinjau / PDF", "Pratinjau cetak & ekspor PDF", false, PreviewDoc);
            top.AddAction("Simpan", "Simpan (Ctrl+S)", true, () => Save());

            // ---- kotak pilihan gaya, huruf, ukuran (tetap hidup di tab Beranda)
            _cmbStyle = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Width = S(132), Font = Theme.FontBody(9f), FlatStyle = FlatStyle.System, AccessibleName = "Gaya paragraf" };
            foreach (StdStyle s in Enum.GetValues(typeof(StdStyle))) _cmbStyle.Items.Add(StdStyles.Label(s));
            _cmbStyle.SelectionChangeCommitted += (s, e) => { ApplyStyle((StdStyle)_cmbStyle.SelectedIndex); _current?.Focus(); };
            _cmbFont = new ComboBox { DropDownStyle = ComboBoxStyle.DropDown, Width = S(150), Font = Theme.FontBody(9f), FlatStyle = FlatStyle.System, AccessibleName = "Jenis huruf" };
            _cmbFont.Items.AddRange(new object[] { "Calibri", "Arial", "Times New Roman", "Cambria", "Georgia", "Verdana", "Tahoma", "Segoe UI", "Garamond", "Book Antiqua", "Century Gothic", "Comic Sans MS", "Courier New", "Bookman Old Style" });
            _cmbFont.SelectionChangeCommitted += (s, e) => { if (_cmbFont.SelectedItem is string f) ApplyChar(c => c with { Font = f }); _current?.Focus(); };
            _cmbFont.KeyDown += (s, e) => { if (e.KeyCode == Keys.Enter) { e.SuppressKeyPress = true; var f = _cmbFont.Text.Trim(); if (f.Length > 0) ApplyChar(c => c with { Font = f }); _current?.Focus(); } };
            _cmbSize = new ComboBox { DropDownStyle = ComboBoxStyle.DropDown, Width = S(54), Font = Theme.FontBody(9f), FlatStyle = FlatStyle.System, AccessibleName = "Ukuran huruf" };
            _cmbSize.Items.AddRange(new object[] { "8", "9", "10", "10.5", "11", "12", "14", "16", "18", "20", "24", "28", "36", "48", "72" });
            void SetSize() { if (double.TryParse(_cmbSize.Text.Replace(',', '.'), System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out var pt) && pt >= 1 && pt <= 400) ApplyChar(c => c with { Sz = (int)Math.Round(pt * 2) }); }
            _cmbSize.SelectionChangeCommitted += (s, e) => BeginInvoke(new Action(() => { SetSize(); _current?.Focus(); }));
            _cmbSize.KeyDown += (s, e) => { if (e.KeyCode == Keys.Enter) { e.SuppressKeyPress = true; SetSize(); _current?.Focus(); } };

            _ribbon = new OfficeRibbon(OfficeApp.Word, new[] { "Beranda", "Sisipkan", "Tata Letak", "Tinjau", "Tampilan" }, BuildRibbonTab);
            _ribbon.FileMenuRequested += _ => ShowFileMenu();
            _ribbon.TabChanged += _ => SyncToolbar();

            // ---- status: halaman · kata · zoom
            _statusBar = new OfficeStatusBar(OfficeApp.Word, zoom: true, min: 50, max: 250);
            _statusBar.ZoomChanged += pct => SetZoom(pct / 100f);
            _statusLbl = _statusBar.LeftLabel;

            // ---- kertas: hanya blok di sekitar layar yang dibuatkan kontrol, dokumen ratusan halaman tetap ringan
            _vp = new DocViewport(Units, MakeUnitControl, EstimateUnit) { Dock = DockStyle.Fill, BackColor = Theme.CANVAS };
            Theme.DarkScrollbars(_vp);
            _vp.Keep = c => c.ContainsFocus || (_current is { IsDisposed: false } cur && c.Contains(cur));
            _vp.Removing += c => { if (_current != null && (ReferenceEquals(c, _current) || c.Contains(_current))) _current = null; };
            _vp.EmptyClick += OnPaperClick;
            // paragraf raksasa: kotaknya setinggi layar, jadi ikut berubah saat jendela diubah ukurannya
            _vp.Resize += (s, e) => { foreach (var c in _vp.LiveControls()) if (c is ParaHost { Box: { Windowed: true } b }) b.RefitWindow(); };

            Controls.Add(_vp);
            Controls.Add(_statusBar);
            if (_recovered != null)
            {
                _recoveredNotice = AutoRecover.RecoveredNotice(_recovered, _savePath);
                Controls.Add(_recoveredNotice);
            }
            Controls.Add(_ribbon);
            Controls.Add(top);
            UpdateTitle();
        }

        private void BuildRibbonTab(int tab, OfficeRibbonPage page)
        {
            switch (tab)
            {
                case 0:   // Beranda
                    page.Group("Papan Klip")
                        .Large(Btn("paste", "Tempel", "Tempel (Ctrl+V)", () => { if (_current != null) PasteText(_current); }, OfficeButtonKind.Large))
                        .Stack(Btn("cut", "Potong", "Potong (Ctrl+X)", () => { if (_current is { } b && b.SelectionLength > 0) { TypingSnapshot(); b.Cut(); MarkDirty(); } }),
                               Btn("copy", "Salin", "Salin (Ctrl+C)", () => { if (_current is { } b && b.SelectionLength > 0) b.Copy(); }),
                               Btn("format_clear", "Hapus Format", "Hapus format karakter", () => ApplyChar(_ => CharFmt.EMPTY)));
                    var color = Icon("font_color", "Warna teks", PickColor, menu: true); color.Swatch = Color.FromArgb(0xC0, 0, 0);
                    var hl = Icon("highlight", "Warna stabilo", PickHighlight, menu: true); hl.Swatch = Color.FromArgb(0xFF, 0xE6, 0x00);
                    page.Group("Font").Rows(
                        new Control[] { _cmbFont, _cmbSize, Icon("font_grow", "Perbesar huruf (Ctrl+])", () => StepFont(1)), Icon("font_shrink", "Perkecil huruf (Ctrl+[)", () => StepFont(-1)), Icon("case", "Ubah huruf besar/kecil", CaseMenu, menu: true) },
                        new Control[]
                        {
                            Mark("b", Icon("bold", "Tebal (Ctrl+B)", () => ToggleChar(c => c.B == true, (c, v) => c with { B = v }))),
                            Mark("i", Icon("italic", "Miring (Ctrl+I)", () => ToggleChar(c => c.I == true, (c, v) => c with { I = v }))),
                            Mark("u", Icon("underline", "Garis bawah (Ctrl+U)", () => ToggleChar(c => c.U == true, (c, v) => c with { U = v }))),
                            Mark("s", Icon("strike", "Coret", () => ToggleChar(c => c.S == true, (c, v) => c with { S = v }))),
                            Mark("sub", Icon("subscript", "Subskrip (H₂O)", () => ToggleChar(c => c.Va == 2, (c, v) => c with { Va = v ? 2 : 0 }))),
                            Mark("sup", Icon("superscript", "Superskrip (x²)", () => ToggleChar(c => c.Va == 1, (c, v) => c with { Va = v ? 1 : 0 }))),
                            color, hl,
                        });
                    page.Group("Paragraf").Rows(
                        new Control[]
                        {
                            Mark("bul", Icon("list_bullet", "Daftar poin", () => ToggleList(true))),
                            Mark("num", Icon("list_number", "Daftar nomor", () => ToggleList(false))),
                            Icon("indent_dec", "Kurangi indentasi", () => Indent(-1)),
                            Icon("indent_inc", "Tambah indentasi", () => Indent(1)),
                            Icon("line_spacing", "Spasi baris & paragraf", LineSpacingMenu, menu: true),
                        },
                        new Control[]
                        {
                            Mark("a0", Icon("align_left", "Rata kiri (Ctrl+L)", () => ApplyPara(p => p with { Align = 0 }))),
                            Mark("a1", Icon("align_center", "Rata tengah (Ctrl+E)", () => ApplyPara(p => p with { Align = 1 }))),
                            Mark("a2", Icon("align_right", "Rata kanan (Ctrl+R)", () => ApplyPara(p => p with { Align = 2 }))),
                            Mark("a3", Icon("align_justify", "Rata kiri-kanan (Ctrl+J)", () => ApplyPara(p => p with { Align = 3 }))),
                        });
                    page.Group("Gaya").Rows(
                        new Control[] { _cmbStyle },
                        new Control[]
                        {
                            Btn("", "Judul 1", "Gaya Judul 1", () => { ApplyStyle(StdStyle.H1); }),
                            Btn("", "Judul 2", "Gaya Judul 2", () => { ApplyStyle(StdStyle.H2); }),
                            Btn("", "Normal", "Gaya Normal", () => { ApplyStyle(StdStyle.Normal); }),
                        });
                    page.Group("Pengeditan").Stack(
                        Btn("find", "Cari", "Cari (Ctrl+F)", () => ShowFindReplace(false)),
                        Btn("replace", "Ganti", "Ganti (Ctrl+H)", () => ShowFindReplace(true)));
                    break;
                case 1:   // Sisipkan
                    page.Group("Halaman").Large(Btn("page_break", "Pemisah\nHalaman", "Sisipkan pemisah halaman (Ctrl+Enter)", InsertPageBreak, OfficeButtonKind.Large));
                    page.Group("Tabel").Large(Btn("table", "Tabel", "Sisipkan tabel", InsertTable, OfficeButtonKind.Large));
                    page.Group("Ilustrasi")
                        .Large(Btn("image", "Gambar", "Sisipkan gambar dari berkas", InsertImage, OfficeButtonKind.Large))
                        .Large(Btn("sign", "Tanda\nTangan", "Sisipkan tanda tangan / stempel dari pustaka", InsertSignature, OfficeButtonKind.Large));
                    break;
                case 2:   // Tata Letak
                    page.Group("Pengaturan halaman")
                        .Large(Btn("margins", "Margin", "Margin halaman", MarginMenu, OfficeButtonKind.Large, menu: true))
                        .Large(Btn("orientation", "Orientasi", "Potret atau lanskap", OrientationMenu, OfficeButtonKind.Large, menu: true))
                        .Large(Btn("page", "Ukuran", "Ukuran kertas", PaperMenu, OfficeButtonKind.Large, menu: true))
                        .Large(Btn("page_setup", "Atur\nHalaman", "Ukuran kertas, orientasi & margin", PageSetupDialog, OfficeButtonKind.Large))
                        .Large(Btn("page_break", "Pemisah", "Sisipkan pemisah halaman", InsertPageBreak, OfficeButtonKind.Large));
                    page.Group("Paragraf").Stack(
                        Btn("indent_inc", "Tambah indentasi", "Tambah indentasi", () => Indent(1)),
                        Btn("indent_dec", "Kurangi indentasi", "Kurangi indentasi", () => Indent(-1)),
                        Btn("line_spacing", "Spasi", "Spasi baris & paragraf", LineSpacingMenu, menu: true));
                    break;
                case 3:   // Tinjau
                    page.Group("Pemeriksaan").Large(Btn("word_count", "Jumlah\nKata", "Statistik dokumen", ShowWordCount, OfficeButtonKind.Large));
                    page.Group("Ucapan").Large(Btn("volume", "Bacakan", "Bacakan dokumen dengan suara", () =>
                        VoiceReaderManager.ShowVoiceReaderDialog(this, _displayName, string.Join("\n", _doc.AllParas().Select(p => p.Text))), OfficeButtonKind.Large));
                    page.Group("Lindungi").Large(Btn("lock", "Batasi\nPengeditan", "Kunci dokumen (hanya-baca + password) atau lepas kunci", ProtectMenu, OfficeButtonKind.Large, menu: true));
                    break;
                default:  // Tampilan
                    page.Group("Zoom")
                        .Large(Btn("zoom_in", "Zoom", "Pilih tingkat zoom", ZoomMenu, OfficeButtonKind.Large, menu: true))
                        .Large(Btn("zoom_fit", "100%", "Zoom 100%", () => SetZoom(1f), OfficeButtonKind.Large))
                        .Large(Btn("page", "Lebar\nHalaman", "Paskan lebar halaman dengan jendela", FitPageWidth, OfficeButtonKind.Large));
                    page.Group("Pratinjau").Large(Btn("preview", "Pratinjau\n& PDF", "Pratinjau cetak, cetak & ekspor PDF", PreviewDoc, OfficeButtonKind.Large));
                    break;
            }
        }

        private void ShowFileMenu()
        {
            var m = new ContextMenuStrip { Font = Theme.FontBody(10f) };
            m.Items.Add("Simpan\tCtrl+S", DepupIcons.Render("download", Theme.S(18), Theme.TEXT), (s, e) => Save());
            m.Items.Add("Simpan sebagai…\tCtrl+Shift+S", null, (s, e) => SaveAs());
            m.Items.Add("Pratinjau, cetak & ekspor PDF…", DepupIcons.Render("pdf", Theme.S(18), Theme.TEXT), (s, e) => PreviewDoc());
            m.Items.Add(new ToolStripSeparator());
            m.Items.Add("Pengaturan halaman…", null, (s, e) => PageSetupDialog());
            m.Items.Add(new ToolStripSeparator());
            m.Items.Add("Tutup", DepupIcons.Render("close", Theme.S(18), Theme.TEXT), (s, e) => Close());
            _ribbon.ShowFileMenu(m);
        }

        private void StepFont(int dir)
        {
            var b = _current; if (b == null) return;
            int[] steps = { 16, 18, 20, 21, 22, 24, 28, 32, 36, 40, 48, 56, 72, 96, 144 };
            int cur = b.EffectiveAtSelection().Sz ?? 22;
            int next = dir > 0 ? steps.FirstOrDefault(v => v > cur, Math.Min(800, cur + 8)) : steps.LastOrDefault(v => v < cur, Math.Max(2, cur - 2));
            ApplyChar(c => c with { Sz = next });
            SyncToolbar();
        }

        private void CaseMenu()
        {
            var m = new ContextMenuStrip();
            m.Items.Add("HURUF BESAR SEMUA", null, (s, e) => ChangeCase(true));
            m.Items.Add("huruf kecil semua", null, (s, e) => ChangeCase(false));
            m.Show(Cursor.Position);
        }

        private void ProtectMenu()
        {
            bool locked = _protectPw != null || (!_removeProtection && _savePath != null && DocxProtect.Of(_savePath) != null);
            if (locked) { _protectPw = null; _removeProtection = true; MarkDirty(); Theme.Toast(this, "Kunci dilepas saat dokumen disimpan"); }
            else LockDocument();
        }

        private void SetPage(Func<PageSetup, PageSetup> change)
        {
            Snapshot();
            _doc.Page = change(Page);
            MarkDirty();
            RebuildDocument(_current?.Para, _current?.SelectionStart ?? 0, keepHeights: 0);
        }

        private void MarginMenu()
        {
            var m = new ContextMenuStrip();
            foreach (var (label, v) in new[] { ("Normal (2,54 cm)", 1440), ("Sempit (1,27 cm)", 720), ("Sedang (1,9 cm)", 1080), ("Lebar (3,8 cm)", 2160), ("Standar Indonesia (2,5 cm)", 1417) })
            {
                var it = new ToolStripMenuItem(label) { Checked = Page.Top == v && Page.Left == v };
                it.Click += (s, e) => SetPage(p => p with { Top = v, Right = v, Bottom = v, Left = v });
                m.Items.Add(it);
            }
            m.Items.Add(new ToolStripSeparator());
            m.Items.Add("Margin khusus…", null, (s, e) => PageSetupDialog());
            m.Show(Cursor.Position);
        }

        private void OrientationMenu()
        {
            var m = new ContextMenuStrip();
            bool land = Page.W > Page.H;
            var p1 = new ToolStripMenuItem("Potret") { Checked = !land };
            p1.Click += (s, e) => { if (land) SetPage(p => p with { W = Math.Min(p.W, p.H), H = Math.Max(p.W, p.H), Landscape = false }); };
            var p2 = new ToolStripMenuItem("Lanskap") { Checked = land };
            p2.Click += (s, e) => { if (!land) SetPage(p => p with { W = Math.Max(p.W, p.H), H = Math.Min(p.W, p.H), Landscape = true }); };
            m.Items.AddRange(new ToolStripItem[] { p1, p2 });
            m.Show(Cursor.Position);
        }

        private void PaperMenu()
        {
            var m = new ContextMenuStrip();
            bool land = Page.W > Page.H;
            int sw = Math.Min(Page.W, Page.H), sh = Math.Max(Page.W, Page.H);
            foreach (var (label, w, h) in new[] { ("A4 (21 × 29,7 cm)", 11906, 16838), ("Letter (21,6 × 27,9 cm)", 12240, 15840), ("F4 / Folio (21,5 × 33 cm)", 11907, 18720), ("Legal (21,6 × 35,6 cm)", 12240, 20160) })
            {
                var it = new ToolStripMenuItem(label) { Checked = sw == w && sh == h };
                it.Click += (s, e) => SetPage(p => land ? p with { W = h, H = w } : p with { W = w, H = h });
                m.Items.Add(it);
            }
            m.Show(Cursor.Position);
        }

        private void ZoomMenu()
        {
            var m = new ContextMenuStrip();
            foreach (var z in new[] { 50, 75, 100, 125, 150, 200, 250 })
            {
                var it = new ToolStripMenuItem(z + "%") { Checked = Math.Abs(_zoom * 100 - z) < 1 };
                it.Click += (s, e) => SetZoom(z / 100f);
                m.Items.Add(it);
            }
            m.Items.Add(new ToolStripSeparator());
            m.Items.Add("Lebar halaman", null, (s, e) => FitPageWidth());
            m.Show(Cursor.Position);
        }

        private void FitPageWidth()
        {
            float avail = _vp.ClientSize.Width - Theme.S(48);
            float at1 = Page.W / 15f * (DeviceDpi / 96f);
            if (at1 > 0) SetZoom((float)Math.Round(avail / at1, 2));
        }

        private void ShowWordCount()
        {
            var paras = _doc.AllParas().ToList();
            int words = paras.Sum(p => CountWords(p.Text));
            int chars = paras.Sum(p => p.Text.Length);
            int noSpace = paras.Sum(p => p.Text.Count(c => !char.IsWhiteSpace(c)));
            int nonEmpty = paras.Count(p => p.Text.Trim().Length > 0);
            Msg.Show(this, $"Kata\t\t\t{words:N0}\nKarakter (tanpa spasi)\t{noSpace:N0}\nKarakter (dengan spasi)\t{chars:N0}\nParagraf\t\t\t{nonEmpty:N0}",
                "Jumlah Kata", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }


        private PageSetup Page => _doc.Page ?? new PageSetup(11906, 16838, false, 1440, 1440, 1440, 1440);
        internal int TextWidthPx => Px(Page.TextWidth);

        private void SetPaper()
        {
            var pg = Page;
            _vp.SetPaper(Px(pg.W), Px(pg.H), Px(pg.Left), Px(pg.Top), Px(pg.Bottom));
        }

        // ================================================================ membangun tampilan dari model
        /// <summary>
        /// Bangun ulang kontrol dari model; posisi gulir dipertahankan. <paramref name="keepHeights"/>: tinggi blok yang sudah
        /// diketahui dipakai lagi sebagai perkiraan (dikali rasio zoom); 0 = lebar teks berubah, perkirakan ulang semuanya.
        /// </summary>
        private void RebuildDocument(EPara? focusPara = null, int caret = 0, float keepHeights = 1f)
        {
            _loadingUi = true;
            try
            {
                if (_vp.ContainsFocus) ActiveControl = null;   // fokus tidak berpindah-pindah ke kotak yang sedang dibuang
                _current = null;
                _labels = _doc.ListLabels();
                SetPaper();
                _vp.Reset(keepHeights);
            }
            finally { _loadingUi = false; }
            UpdateStatus();
            var target = focusPara ?? DocOrderParas().FirstOrDefault();
            if (target == null) return;
            void FocusTarget() { if (!IsDisposed) GoToParagraph(target, caret); }
            if (IsHandleCreated) BeginInvoke(new Action(FocusTarget));
            else
            {
                // dipanggil dari konstruktor: jendela belum ada → fokuskan saat pertama tampil
                void OnShown(object? s, EventArgs e) { Shown -= OnShown; FocusTarget(); }
                Shown += OnShown;
            }
        }

        private Control MakeUnitControl(object u)
        {
            bool was = _loadingUi;
            _loadingUi = true;
            try { return u is TablePart tp ? new TableHost(this, tp) : MakeBlock((EBlock)u); }
            finally { _loadingUi = was; }
        }

        private Control MakeBlock(EBlock b) => b switch
        {
            EPara p => new ParaHost(this, p, _doc.Body, null, null, TextWidthPx),
            ETable t => new TableHost(this, new TablePart(t, 0, t.Rows.Count)),   // tidak terjadi: tabel tampil per bagian
            EImage im => MakeImageBlock(im),
            EBreak br => MakeBreakBlock(br),
            _ => new Panel { Width = TextWidthPx, Height = Theme.S(20), BackColor = Color.White }
        };

        private Control MakeImageBlock(EImage im)
        {
            var host = new Panel { Width = TextWidthPx, BackColor = Color.White, Margin = new Padding(0, Theme.S(4), 0, Theme.S(4)), Tag = im };
            try
            {
                // salin ke bitmap sendiri: gambar dari Image.FromStream butuh alirannya tetap terbuka selama dipakai
                Bitmap img;
                using (var ms = new MemoryStream(im.Bytes))
                using (var raw = Image.FromStream(ms))
                    img = new Bitmap(raw);
                var (w, h) = ImageBlockSize(im, img.Width, img.Height);
                var pb = new PictureBox { Image = img, SizeMode = PictureBoxSizeMode.Zoom, Size = new Size(w, h), Location = new Point((TextWidthPx - w) / 2, 0), Cursor = Cursors.Hand };
                pb.Disposed += (s, e) => img.Dispose();
                host.Height = h;
                host.Controls.Add(pb);
                pb.ContextMenuStrip = BlockMenu(pb, im, "gambar");
            }
            catch { host.Height = Theme.S(30); }
            return host;
        }

        private Control MakeBreakBlock(EBreak br)
        {
            var l = new Label { Width = TextWidthPx, Height = Theme.S(22), Margin = Padding.Empty, BackColor = Color.White, Text = "──────── Pemisah halaman ────────", TextAlign = ContentAlignment.MiddleCenter, ForeColor = Theme.PAPER_MUTED, Font = Theme.FontBody(8.5f), Tag = br };
            l.ContextMenuStrip = BlockMenu(l, br, "pemisah halaman");
            return l;
        }

        /// <summary>Menu "Hapus" gambar / pemisah halaman; ikut dibuang bersama kontrolnya.</summary>
        private ContextMenuStrip BlockMenu(Control owner, EBlock b, string what)
        {
            var m = new ContextMenuStrip();
            // dijalankan setelah menu tertutup: kontrol pemilik menu ikut dibuang saat bloknya dihapus
            m.Items.Add("Hapus " + what, null, (s, e) => BeginInvoke(new Action(() => DeleteBlock(b))));
            owner.Disposed += (s, e) => m.Dispose();
            return m;
        }

        private void DeleteBlock(EBlock b)
        {
            int i = _doc.Body.IndexOf(b);
            if (i < 0) return;
            Snapshot();
            _doc.Body.RemoveAt(i);
            MarkDirty();
            _vp.Sync();
            RefreshLabels();
            var near = _doc.Body.Skip(i).OfType<EPara>().FirstOrDefault() ?? _doc.Body.Take(i).OfType<EPara>().LastOrDefault();
            if (near != null) GoToParagraph(near);
        }

        /// <summary>Perkiraan tinggi satuan tampilan yang belum dibuatkan kontrol (dikoreksi begitu tampil).</summary>
        private int EstimateUnit(object u)
        {
            switch (u)
            {
                case EPara p: return EstimatePara(p, TextWidthPx, body: true);
                case TablePart tp: return EstimatePart(tp);
                case EImage im: return ImageBlockSize(im, im.WPx, im.HPx).H + Theme.S(8);
                case EBreak: return Theme.S(22);
                default: return Theme.S(20);
            }
        }

        /// <summary>Tinggi area teks halaman dalam piksel layar: batas tinggi gambar, seperti Word.</summary>
        internal int PageTextHeightPx => Math.Max(Theme.S(100), Px(Page.TextHeight));

        /// <summary>
        /// Kotak paragraf paling tinggi: kontrol setinggi ribuan baris melewati batas koordinat jendela dan tergambar di tempat
        /// yang salah. Paragraf body yang lebih tinggi menjadi kotak setinggi layar yang isinya ikut gulir dokumen
        /// (<see cref="WindowedBoxHeight"/>); di sel tabel menjadi area teks dengan bilah gulir sendiri (<see cref="TextAreaHeight"/>).
        /// </summary>
        internal int MaxBoxHeight => Theme.S(12000);

        /// <summary>Tinggi area teks untuk isi sel tabel yang melewati <see cref="MaxBoxHeight"/>.</summary>
        internal int TextAreaHeight => Math.Max(Theme.S(200), (_vp?.ClientSize.Height ?? Theme.S(600)) - Theme.S(48));

        /// <summary>Tinggi kotak paragraf body yang melewati <see cref="MaxBoxHeight"/>: setinggi layar, ditambah sedikit di atas dan di bawahnya.</summary>
        internal int WindowedBoxHeight => Math.Max(Theme.S(200), _vp?.ClientSize.Height ?? Theme.S(600)) + 2 * DocViewport.WindowSlack;

        /// <summary>Ukuran gambar blok di kertas: selebar pecahan lebar teks, paling tinggi setinggi area teks halaman.</summary>
        private (int W, int H) ImageBlockSize(EImage im, int pxW, int pxH)
        {
            double w = TextWidthPx * Math.Clamp(im.WidthFrac, EImage.MinWidthFrac, 1f), h = w * pxH / Math.Max(1, pxW);
            int maxH = PageTextHeightPx;
            if (h > maxH) { w *= maxH / h; h = maxH; }
            return (Math.Max(1, (int)w), Math.Max(1, (int)h));
        }

        /// <summary>Pecahan lebar teks untuk gambar baru: dikecilkan bila gambar akan lebih tinggi dari area teks halaman.</summary>
        private float FitImageFrac(float frac, int pxW, int pxH)
        {
            double h = TextWidthPx * frac * pxH / Math.Max(1, pxW);
            if (h > PageTextHeightPx) frac = (float)(frac * PageTextHeightPx / h);
            return Math.Clamp(frac, EImage.MinWidthFrac, 1f);
        }

        /// <param name="body">Paragraf body: setinggi isinya walau ribuan baris (kotaknya ikut gulir dokumen); isi sel tabel
        /// setinggi area teks bila melewati <see cref="MaxBoxHeight"/>.</param>
        internal int EstimatePara(EPara p, int width, bool body = false)
        {
            int textH = LayoutText(p, width, null) + 2;   // kotak 2 piksel lebih tinggi dari isinya (ParaBox.FitHeight)
            if (textH > MaxBoxHeight && !body) textH = TextAreaHeight;
            int h = textH;
            foreach (var im in p.Images)
            {
                int w = im.Cx > 0 ? (int)(im.Cx / 12700.0 * 96 / 72 * PxScale) : (int)(120 * PxScale);
                int ih = im.Cy > 0 ? (int)(im.Cy / 12700.0 * 96 / 72 * PxScale) : w;
                if (w > width && w > 0) ih = (int)(ih * (double)width / w);
                h += Math.Clamp(ih, 8, PageTextHeightPx) + 4;
            }
            if (p.HasObject) h += Theme.S(18);
            return Math.Max(h, MinBoxHeight(p));
        }

        /// <summary>
        /// Tinggi paling rendah kotak paragraf ini, seperti ParaBox.FitHeight: 1,1 × tinggi huruf kotaknya (kotak paragraf
        /// kosong memakai huruf paragraf itu, kotak lain huruf area kertas).
        /// </summary>
        internal int MinBoxHeight(EPara p)
        {
            var boxFont = p.Text.Length == 0 ? ParaBox.MakeFont(_doc.RunBase(p.Pf).Over(p.Fmts.FirstOrDefault()), _zoom) : _vp?.Font ?? Font;
            return (int)(boxFont.Height * 1.1);
        }

        // ================================================================ satuan tampilan: tabel besar dipecah per bagian
        private readonly Dictionary<ETable, TablePart[]> _parts = new(ReferenceEqualityComparer.Instance);
        private List<object> _units = new();
        private EBlock[] _unitsOf = Array.Empty<EBlock>();
        private bool _unitsStale = true;

        /// <summary>
        /// Isi kertas sebagai satuan tampilan: blok body apa adanya, kecuali tabel yang diganti bagian-bagiannya. Disusun ulang
        /// hanya bila body berubah (dibandingkan per referensi) atau ada tabel yang perlu dipecah ulang.
        /// </summary>
        private IReadOnlyList<object> Units()
        {
            var body = _doc.Body;
            if (!_unitsStale && _unitsOf.Length == body.Count)
            {
                int i = 0;
                while (i < body.Count && ReferenceEquals(body[i], _unitsOf[i])) i++;
                if (i == body.Count) return _units;
            }
            var units = new List<object>(body.Count);
            var keep = new Dictionary<ETable, TablePart[]>(ReferenceEqualityComparer.Instance);
            foreach (var b in body)
            {
                if (b is not ETable t) { units.Add(b); continue; }
                if (!keep.TryGetValue(t, out var parts))
                {
                    parts = _parts.TryGetValue(t, out var old) ? old : SplitTable(t);
                    keep[t] = parts;
                }
                units.AddRange(parts);
            }
            _parts.Clear();
            foreach (var (t, parts) in keep) _parts[t] = parts;
            _units = units;
            _unitsOf = body.ToArray();
            _unitsStale = false;
            return _units;
        }

        /// <summary>Bagian tampilan tabel ini (untuk uji dan navigasi).</summary>
        internal IReadOnlyList<TablePart> PartsOf(ETable t)
        {
            Units();
            return _parts.TryGetValue(t, out var parts) ? parts : Array.Empty<TablePart>();
        }

        /// <summary>Susunan tabel berubah (baris/kolom, atau paragraf sel di baris yang dipotong): bagian-bagiannya disusun ulang.</summary>
        internal void RebuildTable(ETable t)
        {
            _parts.Remove(t);
            _unitsStale = true;
            _vp.Sync();
        }

        /// <summary>Potongan bagian tabel sudah tidak cocok dengan isi sel: disusun ulang setelah pesan ini, kursor dipertahankan.</summary>
        internal void RequestTableResplit(ETable t)
        {
            if (!IsHandleCreated) { _parts.Remove(t); _unitsStale = true; return; }
            BeginInvoke(new Action(() =>
            {
                if (IsDisposed || !_doc.Body.Contains(t)) return;
                var cur = _current is { IsDisposed: false } c && ReferenceEquals(c.Table, t) ? c : null;
                var para = cur?.Para; int caret = cur?.SelectionStart ?? 0;
                RebuildTable(t);
                if (para != null && cur!.IsDisposed) GoToParagraph(para, caret);
            }));
        }

        /// <summary>
        /// Pecah tabel menjadi bagian tampilan. Tabel biasa tetap satu bagian (tampil persis seperti sebelumnya); tabel besar
        /// dipecah per beberapa baris, dan baris yang lebih tinggi dari ±2 layar dipotong per rentang paragraf.
        /// </summary>
        private TablePart[] SplitTable(ETable t)
        {
            int n = t.Rows.Count;
            if (n == 0) return new[] { new TablePart(t, 0, 0) };
            // sel kosong diberi paragraf kosong lebih dulu (seperti saat digambar), agar batas potongan selalu berupa paragraf
            foreach (var row in t.Rows)
                foreach (var cell in row.Cells)
                    if (!cell.VCont && cell.Paras.Count == 0) cell.Paras.Add(EPara.Blank(-1, new ParaFmt()));
            var colX = ColumnX(t);
            var rowH = new int[n];
            int total = 0, cells = 0, tallest = 0;
            for (int r = 0; r < n; r++)
            {
                rowH[r] = EstimateRow(t, r, colX);
                total += rowH[r];
                cells += t.Rows[r].Cells.Count;
                tallest = Math.Max(tallest, rowH[r]);
            }
            int sliceAbove = Theme.S(2400);
            if (total <= Theme.S(1600) && cells <= 160 && tallest <= sliceAbove) return new[] { new TablePart(t, 0, n) };
            int bandPx = Theme.S(240), bandCells = 24;   // bagian kecil: tiap kali menggulir hanya sedikit sel yang dibuat
            var parts = new List<TablePart>();
            for (int r = 0; r < n;)
            {
                if (rowH[r] > sliceAbove) { parts.AddRange(SliceRow(t, r, colX)); r++; continue; }
                int r0 = r, acc = 0, cc = 0;
                while (r < n && rowH[r] <= sliceAbove && (r == r0 || (acc + rowH[r] <= bandPx && cc + t.Rows[r].Cells.Count <= bandCells)))
                {
                    acc += rowH[r];
                    cc += t.Rows[r].Cells.Count;
                    r++;
                }
                parts.Add(new TablePart(t, r0, r));
            }
            return parts.ToArray();
        }

        /// <summary>
        /// Potong baris yang sangat tinggi per ±1 layar. Tiap sel dipotong di paragraf pertama yang mulai di bawah batas, jadi
        /// paragraf tidak pernah terbelah; batas yang tidak memajukan sel mana pun dilewati.
        /// </summary>
        private List<TablePart> SliceRow(ETable t, int r, int[] colX)
        {
            var row = t.Rows[r];
            int cn = row.Cells.Count, step = Theme.S(900), height = 0, col = 0;
            var tops = new int[cn][];
            for (int ci = 0; ci < cn; ci++)
            {
                var cell = row.Cells[ci];
                int span = Math.Max(1, cell.Span), w = CellTextWidth(colX, col, span);
                col += span;
                if (cell.VCont) { tops[ci] = Array.Empty<int>(); continue; }
                tops[ci] = new int[cell.Paras.Count];
                int y = cell.Locked ? Theme.S(18) : 0;
                for (int i = 0; i < cell.Paras.Count; i++) { tops[ci][i] = y; y += EstimatePara(cell.Paras[i], w); }
                height = Math.Max(height, y);
            }
            var starts = new List<int[]> { new int[cn] };   // per potongan: indeks paragraf pertamanya di tiap sel
            var cur = starts[0];
            for (int y = step; y < height; y += step)
            {
                var next = new int[cn];
                bool advances = false, remains = false;
                for (int ci = 0; ci < cn; ci++)
                {
                    int k = cur[ci];
                    while (k < tops[ci].Length && tops[ci][k] < y) k++;
                    next[ci] = k;
                    advances |= k > cur[ci];
                    remains |= k < tops[ci].Length;
                }
                if (!advances || !remains) continue;
                starts.Add(next);
                cur = next;
            }
            EPara? At(int ci, int k) => k < tops[ci].Length ? row.Cells[ci].Paras[k] : null;
            var parts = new List<TablePart>(starts.Count);
            for (int m = 0; m < starts.Count; m++)
            {
                var from = new EPara?[cn];
                var to = new EPara?[cn];
                for (int ci = 0; ci < cn; ci++)
                {
                    from[ci] = At(ci, starts[m][ci]);
                    to[ci] = m + 1 < starts.Count ? At(ci, starts[m + 1][ci]) : null;
                }
                parts.Add(new TablePart(t, r, m, starts.Count, from, to));
            }
            return parts;
        }

        /// <summary>Batas kolom tabel di kertas (piksel), dikecilkan seperlunya agar muat selebar teks halaman.</summary>
        internal int[] ColumnX(ETable t)
        {
            int cols = t.Grid.Count > 0 ? t.Grid.Count : Math.Max(1, t.Rows.Count == 0 ? 1 : t.Rows.Max(r => r.Cells.Sum(c => Math.Max(1, c.Span))));
            var grid = t.Grid.Count > 0 ? t.Grid : Enumerable.Repeat(2000, cols).ToList();
            double k = Math.Min(1.0, TextWidthPx / (double)Math.Max(1, Px(Math.Max(1, grid.Sum()))));
            var x = new int[grid.Count + 1];
            for (int i = 0; i < grid.Count; i++) x[i + 1] = x[i] + (int)(Px(grid[i]) * k);
            return x;
        }

        /// <summary>Lebar teks sel yang mulai di kolom <paramref name="col"/> selebar <paramref name="span"/> kolom.</summary>
        internal static int CellTextWidth(int[] colX, int col, int span)
        {
            int x0 = colX[Math.Min(col, colX.Length - 1)], x1 = colX[Math.Min(col + span, colX.Length - 1)];
            return Math.Max(20, x1 - x0 - TableHost.PAD * 2);
        }

        private int EstimateCell(ECell cell, int width, int from, int to)
        {
            int h = cell.Locked && from == 0 ? Theme.S(18) : 0;
            for (int i = from; i < to && i < cell.Paras.Count; i++) h += EstimatePara(cell.Paras[i], width);
            return h;
        }

        private int EstimateRow(ETable t, int r, int[] colX)
        {
            int h = 22, col = 0;
            foreach (var cell in t.Rows[r].Cells)
            {
                int span = Math.Max(1, cell.Span);
                if (!cell.VCont) h = Math.Max(h, EstimateCell(cell, CellTextWidth(colX, col, span), 0, cell.Paras.Count) + TableHost.PAD * 2);
                col += span;
            }
            return h;
        }

        private int EstimatePart(TablePart tp)
        {
            var t = tp.Table;
            var colX = ColumnX(t);
            int h = 0;
            if (!tp.IsSlice)
                for (int r = tp.Row0; r < Math.Min(tp.Row1, t.Rows.Count); r++) h += EstimateRow(t, r, colX);
            else if (tp.Row0 < t.Rows.Count)
            {
                var row = t.Rows[tp.Row0];
                int col = 0;
                for (int ci = 0; ci < row.Cells.Count; ci++)
                {
                    var cell = row.Cells[ci];
                    int span = Math.Max(1, cell.Span);
                    if (!cell.VCont && tp.Range(ci, cell, out int from, out int to)) h = Math.Max(h, EstimateCell(cell, CellTextWidth(colX, col, span), from, to));
                    col += span;
                }
                h += (tp.Slice == 0 ? TableHost.PAD : 0) + (tp.Slice == tp.Slices - 1 ? TableHost.PAD : 0);
            }
            return Math.Max(1, h + (tp.Last ? 1 + 4 : 0) + (tp.First ? 2 : 0));
        }

        /// <summary>Kotak paragraf yang sedang punya kontrol (di sekitar layar), urut dokumen.</summary>
        internal IEnumerable<ParaBox> AllBoxes()
        {
            foreach (var c in _vp.LiveControls())
            {
                if (c is ParaHost { Box: { } box }) yield return box;
                else if (c is TableHost th) foreach (var b in th.Boxes().ToList()) yield return b;
            }
        }

        // ================================================================ navigasi (kotak paragraf dibuat saat dituju)
        /// <summary>Paragraf yang punya kotak teks, urut dokumen: paragraf body dan isi tabel baris demi baris (sel gabungan dilewati).</summary>
        internal List<EPara> DocOrderParas()
        {
            var list = new List<EPara>();
            foreach (var b in _doc.Body)
                if (b is EPara p) list.Add(p);
                else if (b is ETable t)
                    foreach (var r in t.Rows) foreach (var c in r.Cells) if (!c.VCont) list.AddRange(c.Paras);
            return list;
        }

        /// <summary>Satuan tampilan yang memuat paragraf ini: paragraf body itu sendiri, atau bagian tabel yang memuat selnya.</summary>
        internal object? UnitOf(EPara p)
        {
            foreach (var b in _doc.Body)
            {
                if (ReferenceEquals(b, p)) return b;
                if (b is not ETable t) continue;
                for (int ri = 0; ri < t.Rows.Count; ri++)
                {
                    var cells = t.Rows[ri].Cells;
                    for (int ci = 0; ci < cells.Count; ci++)
                    {
                        if (cells[ci].VCont) continue;
                        var paras = cells[ci].Paras;
                        for (int k = 0; k < paras.Count; k++)
                            if (ReferenceEquals(paras[k], p)) return PartAt(t, ri, ci, k);
                    }
                }
            }
            return null;
        }

        private TablePart? PartAt(ETable t, int row, int ci, int k)
        {
            TablePart? any = null;
            foreach (var tp in PartsOf(t))
            {
                if (row < tp.Row0 || row >= tp.Row1) continue;
                if (!tp.IsSlice) return tp;
                any ??= tp;
                if (tp.Range(ci, t.Rows[row].Cells[ci], out int from, out int to) && k >= from && k < to) return tp;
            }
            return any;
        }

        /// <summary>Kotak paragraf ini di dalam kontrol satuannya; isi sel yang masih digambar tanpa kotak dibuatkan kotaknya.</summary>
        private static ParaBox? BoxIn(Control? c, EPara p) => c switch
        {
            ParaHost ph when ReferenceEquals(ph.Para, p) => ph.Realize(),
            TableHost th => th.HostOf(p)?.Realize(),
            _ => null
        };

        /// <summary>Pindah ke paragraf (kotaknya dibuat bila belum ada), letakkan kursor atau pilih teks, lalu gulir seperlunya.</summary>
        internal ParaBox? GoToParagraph(EPara p, int caret = 0, int length = 0)
        {
            var unit = UnitOf(p);
            if (unit == null) return null;
            var box = BoxIn(_vp.Ensure(unit), p);
            if (box == null || box.IsDisposed) return null;
            int at = Math.Clamp(caret, 0, box.TextLength);
            box.Focus();
            box.Select(at, Math.Clamp(length, 0, box.TextLength - at));
            if (box.ScrollBars != RichTextBoxScrollBars.None) box.ScrollToCaret();   // isi sel yang sangat panjang: digulir di dalam kotaknya
            if (!ReferenceEquals(_current, box)) OnBoxFocused(box);   // jendela belum aktif: Focus() tidak memicu GotFocus
            RevealCaret(box);
            return box;
        }

        [DllImport("user32.dll")] private static extern bool GetCaretPos(out Point p);

        /// <summary>Gulir seperlunya agar kursor teks di kotak ini terlihat (mis. mengetik di paragraf yang sudah digulir menjauh).</summary>
        internal void RevealCaret(ParaBox box)
        {
            if (box.IsDisposed || !box.IsHandleCreated || !_vp.IsHandleCreated) return;
            if (!box.Focused || !GetCaretPos(out var pt))
                pt = box.GetPositionFromCharIndex(Math.Min(box.SelectionStart + box.SelectionLength, box.TextLength));
            int line = Math.Max(Theme.S(16), (int)((box.FormatAtCaret().Sz ?? 22) / 2f * _zoom * DeviceDpi / 72f * 1.35f));
            _vp.Reveal(box, new Rectangle(pt.X, pt.Y, 2, line), Theme.S(24));
        }

        /// <summary>Kotak paragraf yang terlihat dan paling dekat dengan titik ini (koordinat area kertas).</summary>
        private (ParaBox Box, Rectangle Rect)? BoxAt(Point pt)
        {
            (ParaBox, Rectangle)? best = null;
            long bestD = long.MaxValue;
            foreach (var b in AllBoxes())
            {
                if (b.IsDisposed || !b.IsHandleCreated || !b.Visible) continue;
                var r = _vp.RectangleToClient(b.RectangleToScreen(b.ClientRectangle));
                if (r.Bottom <= 0 || r.Top >= _vp.ClientSize.Height) continue;   // di luar layar, termasuk yang diparkir
                long dy = pt.Y < r.Top ? r.Top - pt.Y : pt.Y >= r.Bottom ? pt.Y - r.Bottom + 1 : 0;
                long dx = pt.X < r.Left ? r.Left - pt.X : pt.X >= r.Right ? pt.X - r.Right + 1 : 0;
                long d = dy * 4 + dx;
                if (d < bestD) { best = (b, r); bestD = d; }
            }
            return best;
        }

        /// <summary>Letakkan kursor di titik ini (koordinat area kertas) pada kotak paragraf terdekat.</summary>
        private bool PlaceCaretAt(Point pt)
        {
            RealizeAt(pt);
            var hit = BoxAt(pt);
            if (hit == null) return false;
            var (box, r) = hit.Value;
            int idx;
            if (pt.Y >= r.Bottom) idx = box.TextLength;   // di bawah paragraf: akhir paragraf
            else if (pt.Y < r.Top) idx = 0;
            else
            {
                var local = box.PointToClient(_vp.PointToScreen(pt));
                idx = box.GetCharIndexFromPosition(new Point(Math.Clamp(local.X, 0, Math.Max(0, box.Width - 1)), local.Y));
            }
            box.Focus();
            box.Select(Math.Clamp(idx, 0, box.TextLength), 0);
            if (!ReferenceEquals(_current, box)) OnBoxFocused(box);
            RevealCaret(box);
            return true;
        }

        /// <summary>
        /// Titik ini setinggi baris tabel yang isinya masih digambar tanpa kotak: buat kotak paragraf sel terdekat, agar kursor
        /// jatuh di sel itu dan bukan di kotak lain yang kebetulan sudah ada.
        /// </summary>
        private void RealizeAt(Point pt)
        {
            foreach (var c in _vp.LiveControls())
            {
                if (c is not TableHost th || !th.IsHandleCreated) continue;
                var local = th.PointToClient(_vp.PointToScreen(pt));
                if (local.Y < 0 || local.Y >= th.Height) continue;
                th.HostAt(new Point(Math.Clamp(local.X, 0, Math.Max(0, th.Width - 1)), local.Y))?.Realize();
                return;
            }
        }

        /// <summary>Klik di kertas di luar teks (margin, di bawah paragraf terakhir): kursor ke baris terdekat, seperti Word.</summary>
        private void OnPaperClick(Point pt)
        {
            if (_vp.PaperBounds.Contains(pt)) PlaceCaretAt(pt);
        }

        /// <summary>Page Up / Page Down: gulir satu layar, kursor ikut ke posisi layar yang sama.</summary>
        private void PageMove(ParaBox box, int dir)
        {
            if (!box.IsHandleCreated) return;
            if (!box.Focused || !GetCaretPos(out var cp)) cp = box.GetPositionFromCharIndex(box.SelectionStart);
            var at = _vp.PointToClient(box.PointToScreen(cp));
            int before = _vp.ScrollY;
            _vp.ScrollBy(0, dir * Math.Max(Theme.S(40), _vp.ClientSize.Height - Theme.S(40)));
            var pt = new Point(Math.Clamp(at.X, 0, Math.Max(0, _vp.ClientSize.Width - 1)), Math.Clamp(at.Y + Theme.S(4), 0, Math.Max(0, _vp.ClientSize.Height - 1)));
            if (_vp.ScrollY != before && PlaceCaretAt(pt)) return;
            // sudah di awal / akhir dokumen: kursor ke paragraf pertama / terakhir
            var paras = DocOrderParas();
            var target = dir > 0 ? paras.LastOrDefault() : paras.FirstOrDefault();
            if (target != null) GoToParagraph(target, dir > 0 ? int.MaxValue : 0);
        }

        internal string? LabelFor(EPara p) => _labels.TryGetValue(p, out var l) ? l : null;

        internal void RefreshLabels()
        {
            _labels = _doc.ListLabels();
            foreach (var c in _vp.LiveControls())
            {
                if (c is ParaHost ph) ph.UpdateLabel();
                else if (c is TableHost th)
                    foreach (var h in th.Hosts().ToList())
                        if (h.Box != null) h.UpdateLabel();
                        else if (_labels.ContainsKey(h.Para)) h.Realize();   // label daftar hanya tampil di kotak sungguhan
            }
        }

        // ================================================================ status & kotor
        internal void MarkDirty()
        {
            if (!_dirty) { _dirty = true; UpdateTitle(); }
            _recover?.Changed();
            _redo.Clear();
            _statusTimer.Stop(); _statusTimer.Start();
        }

        private void UpdateTitle()
        {
            _titleLbl.Text = (_dirty ? "● " : "") + _displayName;
            Text = _displayName + " — Editor Word — " + Theme.AppName;
        }

        internal void UpdateStatus()
        {
            var pg = Page;
            string size = (pg.W, pg.H) switch
            {
                (11906, 16838) or (16838, 11906) => "A4",
                (12240, 15840) or (15840, 12240) => "Letter",
                (11907, 18720) or (18720, 11907) => "F4",
                _ => $"{pg.W / 567.0:0.#}×{pg.H / 567.0:0.#} cm"
            };
            int words = _doc.AllParas().Sum(p => CountWords(p.Text));
            _statusLbl.Text = $"{size} {(pg.Landscape || pg.W > pg.H ? "lanskap" : "potret")}     {words:N0} kata     Bahasa Indonesia";
            _statusBar.RightText = "Ctrl + roda mouse untuk zoom";
            _statusBar.SetZoom((int)Math.Round(_zoom * 100));
        }

        /// <summary>Jumlah kata (dipisah spasi), tanpa membuat larik potongan teks.</summary>
        private static int CountWords(string s)
        {
            int n = 0;
            bool inWord = false;
            foreach (char ch in s)
            {
                bool ws = char.IsWhiteSpace(ch);
                if (!ws && !inWord) n++;
                inWord = !ws;
            }
            return n;
        }

        private void SetZoom(float z)
        {
            z = Math.Clamp(z, 0.5f, 2.5f);
            if (Math.Abs(z - _zoom) < 0.001f) return;
            var focus = _current?.Para; int caret = _current?.SelectionStart ?? 0;
            float ratio = z / _zoom;
            _zoom = z;
            RebuildDocument(focus, caret, ratio);
        }

        // ================================================================ undo / redo
        private List<EBlock> CloneBody() => _doc.Body.Select(b => b.DeepCopy()).ToList();

        /// <summary>Simpan titik urungkan sebelum perubahan.</summary>
        internal void Snapshot()
        {
            _undo.Add(CloneBody());
            if (_undo.Count > 60) _undo.RemoveAt(0);
        }

        /// <summary>Titik urungkan untuk mengetik: satu per jeda mengetik, bukan per huruf.</summary>
        internal void TypingSnapshot()
        {
            if (!_typingSnapshotTaken) { Snapshot(); _typingSnapshotTaken = true; }
            _snapTimer.Stop(); _snapTimer.Start();
        }

        private void Undo()
        {
            if (_undo.Count == 0) { Theme.Toast(this, "Tidak ada yang bisa diurungkan"); return; }
            _redo.Add(CloneBody());
            Restore(_undo[^1]); _undo.RemoveAt(_undo.Count - 1);
        }

        private void Redo()
        {
            if (_redo.Count == 0) return;
            _undo.Add(CloneBody());
            Restore(_redo[^1]); _redo.RemoveAt(_redo.Count - 1);
        }

        private void Restore(List<EBlock> body)
        {
            // kursor tetap di paragraf ke-n yang sama dan posisi gulir dipertahankan, bukan kembali ke awal dokumen
            var cur = _current is { IsDisposed: false } c ? c : null;
            int idx = cur != null ? DocOrderParas().IndexOf(cur.Para) : -1;
            int caret = cur?.SelectionStart ?? 0;
            _doc.Body.Clear(); _doc.Body.AddRange(body);
            _typingSnapshotTaken = false;
            _dirty = true; UpdateTitle();
            _recover?.Changed();
            var paras = DocOrderParas();
            RebuildDocument(idx >= 0 && paras.Count > 0 ? paras[Math.Min(idx, paras.Count - 1)] : null, caret);
        }

        // ================================================================ fokus & toolbar sinkron
        internal void OnBoxFocused(ParaBox b)
        {
            _current = b;
            SyncToolbar();
        }

        internal void SyncToolbar()
        {
            var b = _current; if (b == null) return;
            var p = b.Para;
            var lvl = _doc.Styles.HeadingLevel(p.Pf.Style);
            var name = _doc.Styles.Name(p.Pf.Style).ToLowerInvariant();
            int idx = name switch { "title" => 1, "subtitle" => 2, "quote" => 6, _ => lvl switch { 1 => 3, 2 => 4, 3 => 5, _ => 0 } };
            if (_cmbStyle.SelectedIndex != idx) _cmbStyle.SelectedIndex = idx;
            var f = b.FormatAtCaret();
            if (!_cmbFont.Focused) _cmbFont.Text = f.Font ?? "Calibri";
            if (!_cmbSize.Focused) _cmbSize.Text = ((f.Sz ?? 22) / 2.0).ToString("0.#", System.Globalization.CultureInfo.InvariantCulture);
            // tombol tertekan mengikuti teks & paragraf di kursor (seperti Word)
            var c = b.EffectiveAtSelection();
            var eff = _doc.EffPara(p.Pf);
            void M(string k, bool on) { if (_marks.TryGetValue(k, out var btn) && !btn.IsDisposed) btn.Checked = on; }
            M("b", c.B == true); M("i", c.I == true); M("u", c.U == true); M("s", c.S == true);
            M("sub", c.Va == 2); M("sup", c.Va == 1);
            bool list = eff.NumId is > 0;
            M("bul", list && _doc.IsBulletList(eff.NumId)); M("num", list && !_doc.IsBulletList(eff.NumId));
            int al = eff.Align ?? 0;
            for (int i = 0; i < 4; i++) M("a" + i, al == i);
        }

        // ================================================================ perintah format
        private void ApplyChar(Func<CharFmt, CharFmt> change)
        {
            var b = _current; if (b == null) return;
            Snapshot();
            b.ApplyCharFormat(change);
            MarkDirty();
            SyncToolbar();
        }

        private void ToggleChar(Func<CharFmt, bool> isOn, Func<CharFmt, bool, CharFmt> set)
        {
            var b = _current; if (b == null) return;
            bool on = isOn(b.EffectiveAtSelection());
            ApplyChar(c => set(c, !on));
        }

        private void ApplyPara(Func<ParaFmt, ParaFmt> change)
        {
            var b = _current; if (b == null) return;
            Snapshot();
            b.Para.Pf = change(b.Para.Pf);
            b.RenderAll();
            RefreshLabels();
            MarkDirty();
            SyncToolbar();
        }

        private void ApplyStyle(StdStyle s)
        {
            var id = _doc.StyleId(s);
            ApplyPara(p => p with { Style = id });
            SyncToolbar();
        }

        private void ToggleList(bool bullet)
        {
            var b = _current; if (b == null) return;
            var eff = _doc.EffPara(b.Para.Pf);
            bool isThis = eff.NumId is > 0 && _doc.IsBulletList(eff.NumId) == bullet;
            if (isThis) ApplyPara(p => p with { NumId = _doc.Styles.ParaBase(p.Style).NumId is > 0 ? 0 : null, Ilvl = null, Left = null, FirstLine = null });
            else { int id = _doc.NumIdFor(bullet); ApplyPara(p => p with { NumId = id, Ilvl = 0, Left = null, FirstLine = null }); }
        }

        private void Indent(int dir)
        {
            var b = _current; if (b == null) return;
            var eff = _doc.EffPara(b.Para.Pf);
            if (eff.NumId is > 0) ApplyPara(p => p with { Ilvl = Math.Clamp((eff.Ilvl ?? 0) + dir, 0, 8), Left = null, FirstLine = null });
            else ApplyPara(p => p with { Left = Math.Max(0, (eff.Left ?? 0) + dir * 720) });
        }

        private void LineSpacingMenu()
        {
            var m = new ContextMenuStrip();
            foreach (var (label, v) in new[] { ("1,0", 240), ("1,15", 276), ("1,5", 360), ("2,0", 480), ("2,5", 600), ("3,0", 720) })
                m.Items.Add(label, null, (s, e) => ApplyPara(p => p with { Line = v, LineRule = "auto" }));
            m.Items.Add(new ToolStripSeparator());
            m.Items.Add("Tambah spasi sesudah paragraf", null, (s, e) => ApplyPara(p => p with { After = 200 }));
            m.Items.Add("Hapus spasi sesudah paragraf", null, (s, e) => ApplyPara(p => p with { After = 0 }));
            m.Show(Cursor.Position);
        }

        private void PickColor()
        {
            if (_current == null) return;
            var m = new ContextMenuStrip();
            m.Items.Add("Otomatis (hitam)", null, (s, e) => ApplyChar(c => c with { Color = CharFmt.AUTO }));
            foreach (var (n, hex) in new[] { ("Merah", 0xC00000), ("Biru", 0x1F4E79), ("Biru terang", 0x2F5496), ("Hijau", 0x38761D), ("Oranye", 0xC55A11), ("Ungu", 0x7030A0), ("Abu-abu", 0x595959) })
            {
                var item = new ToolStripMenuItem(n) { Image = Swatch(Color.FromArgb(hex | unchecked((int)0xFF000000))) };
                int v = hex;
                item.Click += (s, e) => ApplyChar(c => c with { Color = unchecked((int)0xFF000000) | v });
                m.Items.Add(item);
            }
            m.Items.Add("Warna lain…", null, (s, e) =>
            {
                using var cd = new ColorDialog { FullOpen = true };
                if (cd.ShowDialog(this) == DialogResult.OK) ApplyChar(c => c with { Color = cd.Color.ToArgb() | unchecked((int)0xFF000000) });
            });
            m.Show(Cursor.Position);
        }

        private void PickHighlight()
        {
            if (_current == null) return;
            var m = new ContextMenuStrip();
            m.Items.Add("Tanpa stabilo", null, (s, e) => ApplyChar(c => c with { Bg = CharFmt.NONE }));
            foreach (var (n, key) in new[] { ("Kuning", "yellow"), ("Hijau", "green"), ("Biru muda", "cyan"), ("Merah muda", "magenta"), ("Abu-abu", "lightGray") })
            {
                int v = Fmt.HIGHLIGHT.First(h => h.Key == key).Value;
                var item = new ToolStripMenuItem(n) { Image = Swatch(Color.FromArgb(v)) };
                item.Click += (s, e) => ApplyChar(c => c with { Bg = v });
                m.Items.Add(item);
            }
            m.Show(Cursor.Position);
        }

        private void ChangeCase(bool upper)
        {
            var b = _current; if (b == null || b.SelectionLength == 0) { Theme.Toast(this, "Pilih teks terlebih dahulu"); return; }
            Snapshot();
            int s = b.SelectionStart, l = b.SelectionLength;
            var t = b.Para.Text;
            var seg = upper ? t.Substring(s, l).ToUpper(new System.Globalization.CultureInfo("id-ID")) : t.Substring(s, l).ToLower(new System.Globalization.CultureInfo("id-ID"));
            if (seg.Length != l) return;
            b.Para.Text = t[..s] + seg + t[(s + l)..];
            b.RenderAll(); b.Select(s, l);
            MarkDirty();
        }

        private void LockDocument()
        {
            using var dlg = new Form { Text = "Kunci Dokumen", ClientSize = new Size(Theme.S(380), Theme.S(210)), FormBorderStyle = FormBorderStyle.FixedDialog, StartPosition = FormStartPosition.CenterParent, MaximizeBox = false, MinimizeBox = false, BackColor = Theme.SURFACE };
            var info = new Label { Text = "Dokumen hanya bisa dibaca di Word / Depup Office. Untuk mengedit perlu password ini.", Location = new Point(Theme.S(16), Theme.S(12)), Size = new Size(Theme.S(350), Theme.S(40)), Font = Theme.FontBody(9.5f), ForeColor = Theme.MUTED };
            var p1 = new TextBox { UseSystemPasswordChar = true, PlaceholderText = "Password", Location = new Point(Theme.S(16), Theme.S(60)), Width = Theme.S(348) };
            var p2 = new TextBox { UseSystemPasswordChar = true, PlaceholderText = "Ulangi password", Location = new Point(Theme.S(16), Theme.S(98)), Width = Theme.S(348) };
            var ok = Theme.CreateButton("Kunci", true, Theme.ACCENT, Theme.S(36), Theme.S(120)); ok.Location = new Point(Theme.S(244), Theme.S(150));
            ok.Click += (s, e) =>
            {
                if (p1.Text.Length < 4) { Theme.Toast(dlg, "Password minimal 4 karakter"); return; }
                if (p1.Text != p2.Text) { Theme.Toast(dlg, "Password tidak sama"); return; }
                dlg.DialogResult = DialogResult.OK;
            };
            dlg.Controls.AddRange(new Control[] { info, p1, p2, ok }); dlg.AcceptButton = ok;
            if (dlg.ShowDialog(this) != DialogResult.OK) return;
            _protectPw = p1.Text; _removeProtection = false;
            MarkDirty();
            Theme.Toast(this, "Dokumen dikunci saat disimpan");
        }

        // ================================================================ Cari & Ganti
        private Form? _findForm;

        private void ShowFindReplace(bool replace)
        {
            if (_findForm is { IsDisposed: false }) { _findForm.Activate(); return; }
            var f = new Form { Text = "Cari & ganti", ClientSize = new Size(Theme.S(420), Theme.S(196)), FormBorderStyle = FormBorderStyle.FixedToolWindow, StartPosition = FormStartPosition.Manual, Owner = this, ShowInTaskbar = false, BackColor = Theme.SURFACE };
            f.Location = new Point(Right - f.Width - Theme.S(40), Top + Theme.S(140));
            var q = new TextBox { PlaceholderText = "Cari…", Location = new Point(Theme.S(14), Theme.S(14)), Width = Theme.S(392), Font = Theme.FontBody(10.5f) };
            var r = new TextBox { PlaceholderText = "Ganti dengan…", Location = new Point(Theme.S(14), Theme.S(52)), Width = Theme.S(392), Font = Theme.FontBody(10.5f) };
            var cs = new CheckBox { Text = "Huruf besar/kecil sama persis", Location = new Point(Theme.S(14), Theme.S(90)), AutoSize = true, Font = Theme.FontBody(9.5f) };
            var info = new Label { Location = new Point(Theme.S(240), Theme.S(92)), AutoSize = true, ForeColor = Theme.MUTED, Font = Theme.FontBody(9f) };
            Button B(string t, int x, bool primary) { var b = Theme.CreateButton(t, primary, Theme.ACCENT, Theme.S(34), Theme.S(124)); b.Location = new Point(Theme.S(x), Theme.S(138)); if (!primary) b.BackColor = Theme.SOFT; return b; }
            var next = B("Berikutnya", 14, true); var rep = B("Ganti", 148, false); var all = B("Ganti Semua", 282, false);
            StringComparison Cmp() => cs.Checked ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase;
            next.Click += (s, e) => info.Text = FindNext(q.Text, Cmp()) ? "" : "Tidak ditemukan";
            rep.Click += (s, e) =>
            {
                var b = _current;
                if (b != null && q.Text.Length > 0 && b.SelectionLength == q.Text.Length && string.Equals(b.SelectedText, q.Text, Cmp())) { b.SelectedText = r.Text; }
                info.Text = FindNext(q.Text, Cmp()) ? "" : "Tidak ada lagi";
            };
            all.Click += (s, e) => info.Text = $"{ReplaceAll(q.Text, r.Text, Cmp())} diganti";
            q.KeyDown += (s, e) => { if (e.KeyCode == Keys.Enter) { e.SuppressKeyPress = true; next.PerformClick(); } };
            f.Controls.AddRange(new Control[] { q, r, cs, info, next, rep, all });
            f.AcceptButton = next;
            if (_current?.SelectionLength > 0 && !_current.SelectedText.Contains('\n')) q.Text = _current.SelectedText;
            _findForm = f;
            f.Show(this);
            (replace ? r : q).Focus();
        }

        /// <summary>Cari di model (seluruh dokumen, termasuk paragraf yang belum dibuatkan kotak), mulai dari kursor.</summary>
        private bool FindNext(string q, StringComparison cmp)
        {
            if (q.Length == 0) return false;
            var paras = DocOrderParas();
            if (paras.Count == 0) return false;
            var cur = _current is { IsDisposed: false } c ? c : null;
            int start = cur != null ? Math.Max(0, paras.IndexOf(cur.Para)) : 0;
            int from = cur != null ? cur.SelectionStart + Math.Max(1, cur.SelectionLength) : 0;
            for (int k = 0; k <= paras.Count; k++)
            {
                var p = paras[(start + k) % paras.Count];
                int pos = k == 0 ? (from <= p.Text.Length ? p.Text.IndexOf(q, from, cmp) : -1) : p.Text.IndexOf(q, cmp);
                if (k == paras.Count && pos >= from) pos = -1;
                if (pos < 0) continue;
                return GoToParagraph(p, pos, q.Length) != null;
            }
            return false;
        }

        private int ReplaceAll(string q, string rep, StringComparison cmp)
        {
            if (q.Length == 0) return 0;
            int count = 0;
            var paras = _doc.AllParas().Where(p => p.Text.IndexOf(q, cmp) >= 0).ToList();
            if (paras.Count == 0) return 0;
            Snapshot();
            foreach (var p in paras)
            {
                var sb = new System.Text.StringBuilder(); var fm = new List<CharFmt>();
                int i = 0;
                while (i < p.Text.Length)
                {
                    int at = p.Text.IndexOf(q, i, cmp);
                    if (at < 0) { sb.Append(p.Text, i, p.Text.Length - i); fm.AddRange(p.Fmts.Skip(i).Take(p.Text.Length - i)); break; }
                    sb.Append(p.Text, i, at - i); fm.AddRange(p.Fmts.Skip(i).Take(at - i));
                    var f = at < p.Fmts.Length ? p.Fmts[at] : CharFmt.EMPTY;
                    sb.Append(rep); fm.AddRange(Enumerable.Repeat(f, rep.Length));
                    i = at + q.Length; count++;
                }
                p.Text = sb.ToString(); p.Fmts = fm.ToArray();
            }
            MarkDirty();
            RebuildDocument(_current?.Para, _current?.SelectionStart ?? 0);
            return count;
        }

        private static Bitmap Swatch(Color c)
        {
            var b = new Bitmap(16, 16);
            using var g = Graphics.FromImage(b);
            g.Clear(c); g.DrawRectangle(Pens.Gray, 0, 0, 15, 15);
            return b;
        }

        // ================================================================ sisip blok
        /// <summary>Indeks blok tingkat-body tempat kursor berada (paragraf, atau tabel yang memuat sel aktif).</summary>
        private int CurrentBodyIndex()
        {
            var b = _current; if (b == null) return _doc.Body.Count - 1;
            if (b.Table != null) return _doc.Body.IndexOf(b.Table);
            return _doc.Body.IndexOf(b.Para);
        }

        private EPara NewNormalPara()
        {
            int tpl = _current?.Para.Origin >= 0 ? _current.Para.Origin : _current?.Para.Tpl ?? -1;
            return EPara.Blank(tpl, new ParaFmt());
        }

        private void InsertTable()
        {
            using var dlg = new Form { Text = "Sisipkan tabel", ClientSize = new Size(Theme.S(300), Theme.S(150)), FormBorderStyle = FormBorderStyle.FixedDialog, StartPosition = FormStartPosition.CenterParent, MaximizeBox = false, MinimizeBox = false, BackColor = Theme.SURFACE };
            var lr = new Label { Text = "Baris", Location = new Point(Theme.S(20), Theme.S(22)), AutoSize = true, Font = Theme.FontBody(10f) };
            var nr = new NumericUpDown { Minimum = 1, Maximum = 200, Value = 3, Location = new Point(Theme.S(110), Theme.S(18)), Width = Theme.S(80) };
            var lc = new Label { Text = "Kolom", Location = new Point(Theme.S(20), Theme.S(58)), AutoSize = true, Font = Theme.FontBody(10f) };
            var nc = new NumericUpDown { Minimum = 1, Maximum = 20, Value = 3, Location = new Point(Theme.S(110), Theme.S(54)), Width = Theme.S(80) };
            var ok = Theme.CreateButton("Sisipkan", true, Theme.ACCENT, Theme.S(36), Theme.S(120)); ok.Location = new Point(Theme.S(160), Theme.S(100)); ok.DialogResult = DialogResult.OK;
            dlg.Controls.AddRange(new Control[] { lr, nr, lc, nc, ok }); dlg.AcceptButton = ok;
            if (dlg.ShowDialog(this) != DialogResult.OK) return;
            int rows = (int)nr.Value, cols = (int)nc.Value;
            int tpl = _current?.Para.Origin >= 0 ? _current.Para.Origin : -1;
            int colW = Math.Max(400, Page.TextWidth / cols);
            var t = new ETable(-1, Enumerable.Range(0, rows).Select(_ => new ERow(-1, Enumerable.Range(0, cols).Select(_ => new ECell(-1, new List<EPara> { EPara.Blank(tpl, new ParaFmt(After: 0)) })).ToList())).ToList(),
                Enumerable.Repeat(colW, cols).ToList(), true);
            Snapshot();
            int at = CurrentBodyIndex() + 1;
            _doc.Body.Insert(at, t);
            if (at + 1 >= _doc.Body.Count || _doc.Body[at + 1] is not EPara) _doc.Body.Insert(at + 1, NewNormalPara());
            MarkDirty();
            _vp.Sync();
            RefreshLabels();
            GoToParagraph(t.Rows[0].Cells[0].Paras[0]);
        }

        private void InsertImage()
        {
            using var ofd = new OpenFileDialog { Title = "Pilih gambar", Filter = "Gambar (*.jpg;*.jpeg;*.png)|*.jpg;*.jpeg;*.png" };
            if (ofd.ShowDialog(this) != DialogResult.OK) return;
            try
            {
                var bytes = File.ReadAllBytes(ofd.FileName);
                using var ms = new MemoryStream(bytes);
                using var img = Image.FromStream(ms);
                var ext = Path.GetExtension(ofd.FileName).TrimStart('.').ToLowerInvariant() == "png" ? "png" : "jpeg";
                Snapshot();
                int at = CurrentBodyIndex() + 1;
                var block = new EImage(bytes, ext, img.Width, img.Height, FitImageFrac(0.6f, img.Width, img.Height));
                _doc.Body.Insert(at, block);
                MarkDirty();
                ShowInserted(block);
            }
            catch (Exception ex) { Msg.Show(this, "Gambar tidak dapat dibaca: " + ex.Message, "Editor Word", MessageBoxButtons.OK, MessageBoxIcon.Warning); }
        }

        private void InsertSignature()
        {
            using var sig = Ui.PickStamp(this, "Sisipkan Tanda Tangan / Stempel");
            if (sig == null) return;
            using var ms = new MemoryStream();
            sig.Save(ms, System.Drawing.Imaging.ImageFormat.Png);
            Snapshot();
            int at = CurrentBodyIndex() + 1;
            // TTD kira-kira 4,5 cm lebarnya: pecahan dari lebar teks halaman
            float frac = Math.Clamp(2551f / Math.Max(1, Page.TextWidth), 0.12f, 0.5f);
            var block = new EImage(ms.ToArray(), "png", sig.Width, sig.Height, FitImageFrac(frac, sig.Width, sig.Height));
            _doc.Body.Insert(at, block);
            MarkDirty();
            ShowInserted(block);
        }

        /// <summary>Blok baru di bawah kursor: tampilkan, kursor tetap di paragrafnya.</summary>
        private void ShowInserted(EBlock block)
        {
            var keep = _current;
            _vp.Sync();
            RefreshLabels();
            _vp.RevealUnit(block);
            if (keep is { IsDisposed: false }) keep.Focus();
        }

        private void InsertPageBreak()
        {
            Snapshot();
            int at = CurrentBodyIndex() + 1;
            _doc.Body.Insert(at, new EBreak());
            var np = NewNormalPara();
            _doc.Body.Insert(at + 1, np);
            MarkDirty();
            _vp.Sync();
            RefreshLabels();
            GoToParagraph(np);
        }

        private void PageSetupDialog()
        {
            var pg = Page;
            using var dlg = new Form { Text = "Pengaturan halaman", ClientSize = new Size(Theme.S(380), Theme.S(250)), FormBorderStyle = FormBorderStyle.FixedDialog, StartPosition = FormStartPosition.CenterParent, MaximizeBox = false, MinimizeBox = false, BackColor = Theme.SURFACE };
            Label L(string t, int y) => new() { Text = t, Location = new Point(Theme.S(20), Theme.S(y + 4)), AutoSize = true, Font = Theme.FontBody(10f) };
            var size = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Location = new Point(Theme.S(150), Theme.S(20)), Width = Theme.S(200) };
            size.Items.AddRange(new object[] { "A4 (21 × 29,7 cm)", "Letter (21,6 × 27,9 cm)", "F4 / Folio (21,5 × 33 cm)", "Legal (21,6 × 35,6 cm)" });
            int sw = Math.Min(pg.W, pg.H), sh = Math.Max(pg.W, pg.H);
            size.SelectedIndex = (sw, sh) switch { (12240, 15840) => 1, (11907, 18720) => 2, (12240, 20160) => 3, _ => 0 };
            var orient = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Location = new Point(Theme.S(150), Theme.S(60)), Width = Theme.S(200) };
            orient.Items.AddRange(new object[] { "Potret", "Lanskap" }); orient.SelectedIndex = pg.W > pg.H ? 1 : 0;
            var margin = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Location = new Point(Theme.S(150), Theme.S(100)), Width = Theme.S(200) };
            margin.Items.AddRange(new object[] { "Biarkan seperti sekarang", "Normal (2,54 cm)", "Sempit (1,27 cm)", "Sedang (1,9 cm)", "Lebar (3,8 cm)" }); margin.SelectedIndex = 0;
            var ok = Theme.CreateButton("Terapkan", true, Theme.ACCENT, Theme.S(36), Theme.S(120)); ok.Location = new Point(Theme.S(230), Theme.S(190)); ok.DialogResult = DialogResult.OK;
            dlg.Controls.AddRange(new Control[] { L("Ukuran kertas", 20), size, L("Orientasi", 60), orient, L("Margin", 100), margin, ok });
            dlg.AcceptButton = ok;
            if (dlg.ShowDialog(this) != DialogResult.OK) return;
            (int w, int h) = size.SelectedIndex switch { 1 => (12240, 15840), 2 => (11907, 18720), 3 => (12240, 20160), _ => (11906, 16838) };
            bool land = orient.SelectedIndex == 1;
            if (land) (w, h) = (h, w);
            int? m = margin.SelectedIndex switch { 1 => 1440, 2 => 720, 3 => 1080, 4 => 2160, _ => null };
            Snapshot();
            _doc.Page = new PageSetup(w, h, land, m ?? pg.Top, m ?? pg.Right, m ?? pg.Bottom, m ?? pg.Left);
            MarkDirty();
            RebuildDocument(_current?.Para, _current?.SelectionStart ?? 0, keepHeights: 0);
        }

        // ================================================================ struktur paragraf (dipanggil ParaBox)
        internal void SplitParagraph(ParaBox box)
        {
            var p = box.Para;
            var list = box.OwnerList;
            int pos = box.SelectionStart;
            if (box.SelectionLength > 0) { box.SelectedText = ""; pos = box.SelectionStart; }
            Snapshot();
            var eff = _doc.EffPara(p.Pf);
            // Enter pada butir daftar kosong = keluar dari daftar (seperti Word)
            if (p.Text.Length == 0 && eff.NumId is > 0)
            {
                p.Pf = p.Pf with { NumId = _doc.Styles.ParaBase(p.Pf.Style).NumId is > 0 ? 0 : null, Ilvl = null, Left = null, FirstLine = null };
                box.RenderAll(); RefreshLabels(); MarkDirty();
                return;
            }
            var right = p.Text[pos..];
            var rightF = p.Fmts.Skip(pos).ToArray();
            var carry = pos > 0 && p.Fmts.Length >= pos ? p.Fmts[pos - 1] : p.Fmts.FirstOrDefault() ?? CharFmt.EMPTY;
            p.Text = p.Text[..pos];
            p.Fmts = p.Fmts.Take(pos).ToArray();
            // judul → paragraf berikutnya kembali Normal (bila Enter di akhir judul)
            var pf = p.Pf;
            if (right.Length == 0 && _doc.Styles.HeadingLevel(pf.Style) > 0) pf = pf with { Style = null };
            var np = new EPara(-1, right, rightF, pf with { }, p.Origin >= 0 ? p.Origin : p.Tpl);
            if (right.Length == 0) np.Fmts = Array.Empty<CharFmt>();
            int idx = list.IndexOf(p);
            list.Insert(idx + 1, np);
            box.RenderAll();
            ParaBox? nb;
            if (box.Table == null) nb = BoxIn(_vp.Ensure(np), np);   // paragraf body: kotaknya dibuat area kertas
            else
            {
                var host = (ParaHost)box.Parent!;
                var newHost = host.CloneFor(np);
                ((CellPanel)host.Parent!).InsertAfter(newHost, host);
                nb = newHost.Box;
            }
            RefreshLabels();
            MarkDirty();
            if (nb == null) { RebuildDocument(np); return; }
            nb.TypingFormat = right.Length == 0 && carry != CharFmt.EMPTY ? carry : null;
            if (nb.TypingFormat != null) nb.RenderAll();   // paragraf kosong memakai huruf yang dibawa dari Enter
            nb.Focus(); nb.Select(0, 0);
            RevealCaret(nb);
        }

        internal void MergeWithPrevious(ParaBox box)
        {
            var list = box.OwnerList;
            int idx = list.IndexOf(box.Para);
            if (idx <= 0) { if (box.Para.Pf.NumId is > 0) ToggleListOff(box); return; }
            if (list[idx - 1] is not EPara prev) return;   // di atasnya tabel/gambar: tidak digabung
            if (box.Para.Locked) return;
            // Backspace di awal butir daftar: lepas daftar dulu
            if (_doc.EffPara(box.Para.Pf).NumId is > 0 && box.Para.Pf.NumId != 0) { ToggleListOff(box); return; }
            Snapshot();
            int caret = prev.Text.Length;
            prev.Text += box.Para.Text;
            prev.Fmts = prev.Fmts.Concat(box.Para.Fmts).ToArray();
            prev.Images.AddRange(box.Para.Images);
            list.RemoveAt(idx);
            ParaBox? pb;
            if (box.Table == null)
            {
                // paragraf body: kotak paragraf sebelumnya bisa saja belum dibuat (jauh dari layar)
                pb = BoxIn(_vp.ControlOf(prev), prev) ?? BoxIn(_vp.Ensure(prev), prev);
                if (pb == null) { RefreshLabels(); MarkDirty(); RebuildDocument(prev, caret); return; }
                ((ParaHost)pb.Parent!).Rebuild();
                pb.Focus(); pb.Select(caret, 0);
                _vp.Sync();   // kotak paragraf yang digabung dibuang
            }
            else
            {
                var host = (ParaHost)box.Parent!;
                var flow = (CellPanel)host.Parent!;
                var prevHost = flow.Controls.OfType<ParaHost>().FirstOrDefault(h => ReferenceEquals(h.Para, prev));
                if (prevHost == null)
                {
                    // paragraf sebelumnya ada di potongan lain dari baris tabel yang sama: potongannya disusun ulang
                    // setelah tombol ini selesai diproses (kotak ini ikut dibuang)
                    var table = box.Table;
                    RefreshLabels(); MarkDirty();
                    BeginInvoke(new Action(() => { RebuildTable(table); RefreshLabels(); GoToParagraph(prev, caret); }));
                    return;
                }
                flow.Controls.Remove(host); host.Dispose();
                if (prevHost.Box != null) prevHost.Rebuild();
                pb = prevHost.Realize();   // paragraf sebelumnya masih digambar tanpa kotak: kotaknya dibuat dengan isi gabungan
                pb.Focus(); pb.Select(caret, 0);
            }
            RefreshLabels();
            MarkDirty();
            RevealCaret(pb);
        }

        private void ToggleListOff(ParaBox box)
        {
            Snapshot();
            box.Para.Pf = box.Para.Pf with { NumId = _doc.Styles.ParaBase(box.Para.Pf.Style).NumId is > 0 ? 0 : null, Ilvl = null, Left = null, FirstLine = null };
            box.RenderAll(); RefreshLabels(); MarkDirty();
        }

        internal void MergeNext(ParaBox box)
        {
            var list = box.OwnerList;
            int idx = list.IndexOf(box.Para);
            if (idx < 0 || idx + 1 >= list.Count) return;
            if (list[idx + 1] is not EPara next || next.Locked) return;
            Snapshot();
            int caret = box.Para.Text.Length;
            box.Para.Text += next.Text;
            box.Para.Fmts = box.Para.Fmts.Concat(next.Fmts).ToArray();
            box.Para.Images.AddRange(next.Images);
            list.RemoveAt(idx + 1);
            var host = (ParaHost)box.Parent!;
            if (box.Table is not { } table) _vp.Sync();   // kotak paragraf berikutnya (bila sudah dibuat) dibuang
            else
            {
                var flow = (CellPanel)host.Parent!;
                var nextHost = flow.Controls.OfType<ParaHost>().FirstOrDefault(h => ReferenceEquals(h.Para, next));
                if (nextHost == null)
                {
                    // paragraf berikutnya ada di potongan lain dari baris tabel yang sama: potongannya disusun ulang
                    var para = box.Para;
                    RefreshLabels(); MarkDirty();
                    BeginInvoke(new Action(() => { RebuildTable(table); RefreshLabels(); GoToParagraph(para, caret); }));
                    return;
                }
                flow.Controls.Remove(nextHost); nextHost.Dispose();
            }
            host.Rebuild();
            RefreshLabels(); MarkDirty();
            box.Focus(); box.Select(caret, 0);
            RevealCaret(box);
        }

        /// <summary>
        /// Tempel teks polos; baris baru menjadi paragraf baru (format paragraf dan huruf di kursor ikut). Semua paragraf
        /// disisipkan ke model sekaligus, jadi menempel ribuan baris tidak membuat ribuan kotak satu per satu.
        /// </summary>
        internal void PasteText(ParaBox box)
        {
            string text;
            try { text = Clipboard.GetText(TextDataFormat.UnicodeText); } catch { return; }
            if (string.IsNullOrEmpty(text)) return;
            text = text.Replace("\r\n", "\n").Replace('\r', '\n');
            Snapshot();
            // sel berisi tabel bersarang: jumlah paragrafnya tetap, baris baru menjadi pindah baris biasa
            if (!text.Contains('\n') || box.Cell?.Locked == true) { box.SelectedText = text; return; }
            var lines = text.Split('\n');
            box.SelectedText = lines[0];
            var p = box.Para;
            int pos = Math.Clamp(box.SelectionStart, 0, p.Text.Length);
            var carry = pos > 0 && pos - 1 < p.Fmts.Length ? p.Fmts[pos - 1] : p.Fmts.FirstOrDefault() ?? CharFmt.EMPTY;
            string right = p.Text[pos..];
            var rightF = p.Fmts.Skip(pos).ToArray();
            p.Text = p.Text[..pos];
            p.Fmts = p.Fmts.Take(pos).ToArray();
            var list = box.OwnerList;
            int at = list.IndexOf(p) + 1, tpl = p.Origin >= 0 ? p.Origin : p.Tpl;
            EPara last = p;
            for (int i = 1; i < lines.Length; i++)
            {
                bool end = i == lines.Length - 1;
                var fmts = Enumerable.Repeat(carry, lines[i].Length);
                last = new EPara(-1, end ? lines[i] + right : lines[i], (end ? fmts.Concat(rightF) : fmts).ToArray(), p.Pf with { }, tpl);
                list.Insert(at++, last);
            }
            box.RenderAll();
            MarkDirty();
            int caret = lines[^1].Length;
            if (box.Table is { } table)
            {
                // paragraf baru di sel tabel: tabelnya dibangun ulang setelah tombol selesai diproses (kotak ini ikut dibuang)
                BeginInvoke(new Action(() => { RebuildTable(table); RefreshLabels(); GoToParagraph(last, caret); }));
                return;
            }
            _vp.Sync();
            RefreshLabels();
            GoToParagraph(last, caret);
        }

        /// <summary>Panah di tepi paragraf: pindah ke paragraf sebelum / sesudahnya (kotaknya dibuat bila belum ada).</summary>
        internal void MoveFocus(ParaBox from, int dir)
        {
            var all = DocOrderParas();
            int i = all.IndexOf(from.Para), j = i + dir;
            if (i < 0 || j < 0 || j >= all.Count) return;
            GoToParagraph(all[j], dir > 0 ? 0 : int.MaxValue);
        }

        // ================================================================ tabel (dipanggil TableHost)
        internal void TableOp(ETable t, ERow row, ECell cell, string op)
        {
            int ri = t.Rows.IndexOf(row), ci = row.Cells.IndexOf(cell), bodyIdx = _doc.Body.IndexOf(t);
            if (ri < 0 || ci < 0 || bodyIdx < 0) return;   // tabel / baris sudah berubah sejak menu dibuka
            Snapshot();
            switch (op)
            {
                case "rowBelow":
                case "rowAbove":
                    {
                        var nr = new ERow(-1, row.Cells.Select(c => new ECell(-1, new List<EPara> { EPara.Blank(c.Paras.FirstOrDefault()?.Origin ?? c.Paras.FirstOrDefault()?.Tpl ?? -1, c.Paras.FirstOrDefault()?.Pf ?? new ParaFmt()) }, c.Span, false, null, c.Origin >= 0 ? c.Origin : c.TplCell)).ToList(), row.Origin >= 0 ? row.Origin : row.TplRow);
                        t.Rows.Insert(op == "rowBelow" ? ri + 1 : ri, nr);
                        break;
                    }
                case "rowDel":
                    if (t.Rows.Count <= 1) { _doc.Body.Remove(t); break; }
                    t.Rows.RemoveAt(ri);
                    break;
                case "colRight":
                    {
                        int w = t.Grid[ci];
                        int half = Math.Max(400, w / 2);
                        t.Grid[ci] = Math.Max(400, w - half); t.Grid.Insert(ci + 1, half);
                        foreach (var r in t.Rows)
                        {
                            var src = r.Cells[Math.Min(ci, r.Cells.Count - 1)];
                            r.Cells.Insert(Math.Min(ci + 1, r.Cells.Count), new ECell(-1, new List<EPara> { EPara.Blank(src.Paras.FirstOrDefault()?.Origin ?? -1, src.Paras.FirstOrDefault()?.Pf ?? new ParaFmt()) }, 1, false, null, src.Origin >= 0 ? src.Origin : src.TplCell));
                        }
                        break;
                    }
                case "colDel":
                    if (t.Grid.Count <= 1) { _doc.Body.Remove(t); break; }
                    {
                        int w = t.Grid[ci]; t.Grid.RemoveAt(ci);
                        t.Grid[Math.Min(ci, t.Grid.Count - 1)] += w;
                        foreach (var r in t.Rows) if (ci < r.Cells.Count) r.Cells.RemoveAt(ci);
                    }
                    break;
                case "tableDel":
                    _doc.Body.Remove(t);
                    break;
            }
            MarkDirty();
            if (_doc.Body.Contains(t) && t.Rows.Count > 0)
            {
                RebuildTable(t);
                RefreshLabels();
                var focus = t.Rows[Math.Clamp(ri, 0, t.Rows.Count - 1)].Cells.FirstOrDefault(c => !c.VCont)?.Paras.FirstOrDefault();
                if (focus != null) GoToParagraph(focus);
            }
            else
            {
                // tabel dihapus: kursor ke paragraf yang tadinya sesudah tabel
                _vp.Sync();
                RefreshLabels();
                var near = _doc.Body.Skip(bodyIdx).OfType<EPara>().FirstOrDefault() ?? _doc.Body.OfType<EPara>().LastOrDefault();
                if (near != null) GoToParagraph(near);
            }
        }

        // ================================================================ simpan / pratinjau
        private bool Save()
        {
            if (_savePath == null) return SaveAs();
            return SaveTo(_savePath);
        }

        private bool SaveAs()
        {
            using var sfd = new SaveFileDialog
            {
                Title = "Simpan dokumen Word (.docx)",
                InitialDirectory = _savePath != null ? Path.GetDirectoryName(_savePath) : AppStorage.OutDir,
                FileName = _savePath != null ? Path.GetFileName(_savePath) : _displayName,
                Filter = "Dokumen Word (*.docx)|*.docx"
            };
            if (sfd.ShowDialog(this) != DialogResult.OK) return false;
            return SaveTo(sfd.FileName);
        }

        private bool SaveTo(string path)
        {
            try
            {
                Cursor = Cursors.WaitCursor;
                var focus = _current?.Para; int caret = _current?.SelectionStart ?? 0;
                int focusIdx = focus != null ? _doc.AllParas().IndexOf(focus) : -1;
                _doc.Save(path);
                if (_protectPw != null) DocxProtect.Apply(path, _protectPw);
                else if (_removeProtection) DocxProtect.Remove(path);
                _protectPw = null; _removeProtection = false;
                // muat ulang dari berkas tersimpan agar penyimpanan berikutnya berbasis isi terbaru
                var re = DocxDocument.Open(path) ?? throw new IOException("Berkas tersimpan tidak dapat dibuka kembali.");
                _doc = re; _savePath = path; _displayName = Path.GetFileName(path);
                _dirty = false; _undo.Clear(); _redo.Clear(); _typingSnapshotTaken = false;
                _recover?.Saved();
                if (_recoveredNotice != null) _recoveredNotice.Visible = false;
                AppStorage.AddRecent(path);
                AppStorage.SetLastJob("Dokumen Word disimpan", path);
                _documentSaved?.Invoke(path);
                UpdateTitle();
                var paras = _doc.AllParas();
                RebuildDocument(focusIdx >= 0 && focusIdx < paras.Count ? paras[focusIdx] : null, caret);
                Theme.Toast(this, "Tersimpan: " + Path.GetFileName(path));
                return true;
            }
            catch (Exception ex)
            {
                Msg.Show(this, "Gagal menyimpan dokumen: " + ex.Message, "Editor Word", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return false;
            }
            finally { Cursor = Cursors.Default; }
        }

        private void PreviewDoc()
        {
            try
            {
                var dir = Path.Combine(Path.GetTempPath(), "DepupOffice", "word_preview");
                Directory.CreateDirectory(dir);
                var tmp = Path.Combine(dir, Path.GetFileNameWithoutExtension(_displayName) + "_pratinjau.docx");
                _doc.Save(tmp);
                using var v = new ViewerForm(tmp);
                v.ShowDialog(this);
            }
            catch (Exception ex) { Msg.Show(this, "Pratinjau gagal: " + ex.Message, "Editor Word", MessageBoxButtons.OK, MessageBoxIcon.Warning); }
        }

        protected override void OnFormClosing(FormClosingEventArgs e)
        {
            _recover?.Closing(e);
            if (_dirty && Ui.ShouldAskToSave(e))
            {
                var choice = Ui.AskSaveChanges(this, _displayName);
                if (choice == SaveChoice.Cancel || (choice == SaveChoice.Save && !Save())) { e.Cancel = true; return; }
            }
            base.OnFormClosing(e);
        }

        protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
        {
            switch (keyData)
            {
                case Keys.Control | Keys.V: case Keys.Shift | Keys.Insert: if (ActiveControlDeep() is ParaBox pb) { PasteText(pb); return true; } break;
                case Keys.Control | Keys.D1: case Keys.Control | Keys.D2: case Keys.Control | Keys.D5: case Keys.Control | Keys.Shift | Keys.L: return true;
                case Keys.Control | Keys.F: ShowFindReplace(false); return true;
                // dokumen panjang: Ctrl+Home/End ke awal/akhir dokumen, Page Up/Down satu layar (bukan hanya di dalam satu paragraf)
                case Keys.Control | Keys.Home:
                    if (ActiveControlDeep() is ParaBox && DocOrderParas().FirstOrDefault() is { } first) { GoToParagraph(first, 0); return true; }
                    break;
                case Keys.Control | Keys.End:
                    if (ActiveControlDeep() is ParaBox && DocOrderParas().LastOrDefault() is { } last) { GoToParagraph(last, int.MaxValue); return true; }
                    break;
                case Keys.PageDown: case Keys.PageUp:
                    if (ActiveControlDeep() is ParaBox pg) { PageMove(pg, keyData == Keys.PageDown ? 1 : -1); return true; }
                    break;
                case Keys.Control | Keys.OemCloseBrackets: StepFont(1); return true;
                case Keys.Control | Keys.OemOpenBrackets: StepFont(-1); return true;
                case Keys.Control | Keys.H: ShowFindReplace(true); return true;
                case Keys.Control | Keys.S: Save(); return true;
                case Keys.Control | Keys.Shift | Keys.S: SaveAs(); return true;
                case Keys.Control | Keys.Z: Undo(); return true;
                case Keys.Control | Keys.Y: case Keys.Control | Keys.Shift | Keys.Z: Redo(); return true;
                case Keys.Control | Keys.B: ToggleChar(c => c.B == true, (c, v) => c with { B = v }); return true;
                case Keys.Control | Keys.I: ToggleChar(c => c.I == true, (c, v) => c with { I = v }); return true;
                case Keys.Control | Keys.U: ToggleChar(c => c.U == true, (c, v) => c with { U = v }); return true;
                case Keys.Control | Keys.L: ApplyPara(p => p with { Align = 0 }); return true;
                case Keys.Control | Keys.E: ApplyPara(p => p with { Align = 1 }); return true;
                case Keys.Control | Keys.R: ApplyPara(p => p with { Align = 2 }); return true;
                case Keys.Control | Keys.J: ApplyPara(p => p with { Align = 3 }); return true;
                case Keys.Control | Keys.Oemplus: case Keys.Control | Keys.Add: SetZoom(_zoom + 0.1f); return true;
                case Keys.Control | Keys.OemMinus: case Keys.Control | Keys.Subtract: SetZoom(_zoom - 0.1f); return true;
            }
            return base.ProcessCmdKey(ref msg, keyData);
        }

        private Control? ActiveControlDeep() { Control? c = ActiveControl; while (c is ContainerControl cc && cc.ActiveControl != null) c = cc.ActiveControl; return c; }

        /// <summary>
        /// Roda mouse: Ctrl + roda di mana pun di editor ini = zoom; roda di atas kertas (juga di atas paragraf) menggulir
        /// dokumen, Shift + roda / roda miring menggeser ke samping.
        /// </summary>
        public bool PreFilterMessage(ref Message m)
        {
            const int WM_MOUSEWHEEL = 0x020A, WM_MOUSEHWHEEL = 0x020E;
            if (m.Msg != WM_MOUSEWHEEL && m.Msg != WM_MOUSEHWHEEL) return false;
            if (IsDisposed || Control.FromChildHandle(m.HWnd) is not { } target || !ReferenceEquals(target.FindForm(), this)) return false;
            int delta = (short)((long)m.WParam >> 16);
            if (m.Msg == WM_MOUSEWHEEL && (ModifierKeys & Keys.Control) != 0)
            {
                SetZoom(_zoom + (delta > 0 ? 0.1f : -0.1f));
                return true;
            }
            if (!ReferenceEquals(target, _vp) && !_vp.Contains(target)) return false;   // pita, kotak pilihan: roda milik mereka
            if (m.Msg == WM_MOUSEWHEEL && (ModifierKeys & Keys.Shift) == 0 && target is ParaBox { ScrollBars: RichTextBoxScrollBars.Vertical })
                return false;   // isi sel tabel yang sangat panjang: digulir di dalam kotaknya sendiri
            if (m.Msg == WM_MOUSEHWHEEL) _vp.Wheel(-delta, horizontal: true);
            else _vp.Wheel(delta, horizontal: (ModifierKeys & Keys.Shift) != 0);
            return true;
        }

        // ================================================================ akses untuk kontrol anak
        internal DocxDocument Doc => _doc;
        internal bool LoadingUi => _loadingUi;
        internal float Zoom => _zoom;
        internal DocViewport Viewport => _vp;

        // ================================================================ jendela editor (EditorWindows)
        private Action<string>? _documentSaved;
        string? IEditorWindow.DocumentPath => _savePath;
        event Action<string>? IEditorWindow.DocumentSaved { add => _documentSaved += value; remove => _documentSaved -= value; }
        void IEditorWindow.FlushRecovery() => _recover?.Flush();
    }

    // =================================================================================================
    // Paragraf: wadah (label daftar + kotak teks + gambar)
    // =================================================================================================
    internal sealed class ParaHost : Panel, IWindowedBlock
    {
        private readonly DocEditorForm _ed;
        public readonly EPara Para;
        /// <summary>
        /// Kotak teks paragraf. null = paragraf sel tabel yang masih digambar dari tata letaknya oleh panel sel / tabel
        /// induknya, tanpa jendela sama sekali; kotaknya dibuat <see cref="Realize"/> saat sel diklik, dituju, atau disunting.
        /// </summary>
        public ParaBox? Box { get; private set; }
        private DocEditorForm.ParaLayout? _layout;
        private Color? _fill;
        // label daftar dan deretan gambar dibuat hanya bila paragrafnya punya: sebagian besar paragraf (dan hampir semua
        // isi sel tabel) tidak punya, dan kotak paragraf dibuat terus selama menggulir
        private Label? _label;
        private FlowLayoutPanel? _imgs;
        private readonly int _width;
        private readonly System.Collections.IList _container;
        private readonly ETable? _table; private readonly ECell? _cell;

        /// <param name="paint">Paragraf sel tabel: bila tata letaknya bisa digambar persis, belum dibuatkan kotak.</param>
        public ParaHost(DocEditorForm ed, EPara p, System.Collections.IList container, ETable? table, ECell? cell, int width, bool paint = false, Color? fill = null)
        {
            _ed = ed; Para = p; _width = width; _container = container; _table = table; _cell = cell; _fill = fill;
            Width = width; Margin = Padding.Empty; Padding = Padding.Empty;
            // di sel tabel latarnya warna sel (tidak tembus pandang): panel sel menggambar paragraf lain di sekitarnya
            BackColor = table != null ? fill ?? Color.White : Color.Transparent;
            if (paint && (_layout = ed.PaintLayout(p, width)) != null)
            {
                Visible = false;   // tanpa jendela: digambar panel sel atau tabelnya
                Height = Math.Max(_layout.TextHeight + 2, ed.MinBoxHeight(p));
                return;
            }
            CreateBox();
        }

        private void CreateBox()
        {
            var box = new ParaBox(_ed, Para, _container, _table, _cell) { Width = _width, Location = Point.Empty };
            if (_fill is { } f) box.BackColor = f;
            Box = box;
            Controls.Add(box);
            box.SizeChanged += (s, e) => Relayout();
            BuildImages();
            UpdateLabel();
            box.RenderAll();
            Relayout();
        }

        /// <summary>Kotak teks paragraf ini, dibuat sekarang bila masih digambar tanpa kotak.</summary>
        public ParaBox Realize()
        {
            if (Box != null) return Box;
            _layout = null;
            CreateBox();
            Visible = true;
            (Parent as CellPanel)?.ShowWindow();
            return Box!;
        }

        /// <summary>Paragraf yang masih digambar tanpa kotak: gambar teksnya dengan pojok kiri atas di (x, y).</summary>
        public void PaintText(IntPtr hdc, int x, int y)
        {
            if (Box == null && _layout != null) DocEditorForm.PaintLayout(hdc, Para, _layout, x, y);
        }

        /// <summary>
        /// Tombol mouse ditekan di atas paragraf ini selagi digambar tanpa kotak (di panel sel atau tabel induknya): kotaknya
        /// dibuat di tempat yang sama, lalu tekanan itu diteruskan ke sana, jadi kursor, seret untuk memilih, dan menu klik
        /// kanan bekerja seperti mengeklik kotak yang sudah ada.
        /// </summary>
        public void TakeMouseDown(Control from, MouseEventArgs e)
        {
            int msg = e.Button switch { MouseButtons.Left => 0x0201, MouseButtons.Right => 0x0204, _ => 0 };
            if (msg == 0) return;
            var screen = from.PointToScreen(e.Location);
            from.Capture = false;   // WinForms menangkap mouse untuk panel yang diklik; kini kotak teks yang menangkapnya
            var box = Realize();
            var mods = Control.ModifierKeys;
            int keys = (msg == 0x0201 ? 1 : 2) | ((mods & Keys.Shift) != 0 ? 4 : 0) | ((mods & Keys.Control) != 0 ? 8 : 0);
            box.ForwardMouseDown(msg, keys, screen);
        }

        public ParaHost CloneFor(EPara p) => new(_ed, p, _container, _table, _cell, _width, fill: _fill);

        public void Rebuild()
        {
            if (Box == null)
            {
                // isi berubah (mis. Ganti semua) selagi digambar tanpa kotak: tata letak baru, atau kotak bila tak bisa digambar
                _layout = _ed.PaintLayout(Para, _width);
                if (_layout == null) { Realize(); return; }
                Height = Math.Max(_layout.TextHeight + 2, _ed.MinBoxHeight(Para));
                Parent?.Invalidate(Bounds);
                if (Parent is { Visible: false } hidden) hidden.Parent?.Invalidate(new Rectangle(hidden.Left + Left, hidden.Top + Top, Width, Height));
                return;
            }
            BuildImages(); Box.RenderAll(); UpdateLabel(); Relayout();
        }

        private void BuildImages()
        {
            var p = Para;
            if (_imgs == null)
            {
                if (p.Images.Count == 0 && !p.HasObject) return;
                _imgs = new FlowLayoutPanel { AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, WrapContents = true, MaximumSize = new Size(_width, 0), BackColor = Color.Transparent, Margin = Padding.Empty };
                _imgs.SizeChanged += (s, e) => Relayout();
                Controls.Add(_imgs);
            }
            foreach (Control c in _imgs.Controls.Cast<Control>().ToList()) { _imgs.Controls.Remove(c); c.Dispose(); }
            foreach (var im in p.Images)
            {
                var bytes = _ed.Doc.ImageBytes(im.RId);
                Image? img = null;
                if (bytes != null) { try { using var ms = new MemoryStream(bytes); using var raw = Image.FromStream(ms); img = new Bitmap(raw); } catch { } }
                int w = im.Cx > 0 ? (int)(im.Cx / 12700.0 * 96 / 72 * _ed.PxScale) : _ed.PxScale > 0 ? (int)(120 * _ed.PxScale) : 120;
                int h = im.Cy > 0 ? (int)(im.Cy / 12700.0 * 96 / 72 * _ed.PxScale) : w;
                if (w > _width) { h = (int)(h * (double)_width / w); w = _width; }
                int maxH = _ed.PageTextHeightPx;   // seperti Word: gambar paling tinggi setinggi area teks halaman
                if (h > maxH) { w = Math.Max(8, (int)(w * (double)maxH / h)); h = maxH; }
                var pb = new PictureBox { Size = new Size(Math.Max(8, w), Math.Max(8, h)), SizeMode = PictureBoxSizeMode.Zoom, Image = img, BackColor = img == null ? Theme.PAPER_SOFT : Color.Transparent, Margin = new Padding(0, 2, 6, 2), Cursor = Cursors.Hand };
                var m = new ContextMenuStrip();
                var imRef = im;
                // setelah menu tertutup: gambar beserta menunya dibuang saat daftar gambar dibangun ulang
                m.Items.Add("Hapus gambar", null, (s, e) => _ed.BeginInvoke(new Action(() =>
                {
                    if (IsDisposed) return;
                    _ed.Snapshot(); Para.Images.Remove(imRef); _ed.MarkDirty(); BuildImages(); Relayout();
                })));
                pb.ContextMenuStrip = m;
                pb.Disposed += (s, e) => { m.Dispose(); img?.Dispose(); };
                _imgs.Controls.Add(pb);
            }
            if (p.HasObject)
                _imgs.Controls.Add(new Label { Text = "▣ kotak teks / bentuk dipertahankan", AutoSize = true, ForeColor = Theme.PAPER_MUTED, Font = Theme.FontBody(8f), Margin = new Padding(0, 2, 0, 2) });
            _imgs.Visible = _imgs.Controls.Count > 0;
        }

        public void UpdateLabel()
        {
            if (Box == null) return;   // digambar tanpa kotak hanya bila tidak berlabel daftar
            var lbl = _ed.LabelFor(Para);
            bool hasLabel = !string.IsNullOrEmpty(lbl);   // bukan _label.Visible: false selama jendela belum tampil
            if (hasLabel && _label == null)
            {
                _label = new Label { AutoSize = true, BackColor = Color.Transparent, UseMnemonic = false };
                Controls.Add(_label);
                _label.BringToFront();
            }
            if (_label != null) _label.Visible = hasLabel;
            if (hasLabel && _label != null)
            {
                var eff = _ed.Doc.EffPara(Para.Pf);
                var bf = _ed.Doc.RunBase(Para.Pf).Over(Para.Fmts.FirstOrDefault());
                _label.Text = lbl;
                _label.Font = ParaBox.MakeFont(bf, _ed.Zoom);
                _label.ForeColor = ParaBox.ColorOf(bf.Color, Color.Black);
                int first = (eff.Left ?? 0) + (eff.FirstLine ?? 0);
                _label.Left = Math.Max(0, _ed.Px(first));
                _labelTop = _ed.Px(eff.Before ?? 0) + 1;
                _label.Top = _labelTop - (Box is { Windowed: true } b ? b.InnerOffset : 0);
            }
            Box.HasLabel = hasLabel;
            Box.ApplyParaFormat();
        }

        // ---------------------------------------------------------------- paragraf raksasa: kotak setinggi layar (IWindowedBlock)
        private int _labelTop;
        private int ImagesHeight => _imgs is { Controls.Count: > 0 } ? _imgs.Height : 0;

        int IWindowedBlock.WindowedHeight => Box is { Windowed: true } b ? b.ContentHeight + ImagesHeight : 0;
        int IWindowedBlock.ShownOffset => Box is { Windowed: true } b ? b.InnerOffset : 0;

        int IWindowedBlock.ShowFrom(int offset)
        {
            int shown = Box?.ShowFrom(offset) ?? 0;
            if (_label != null) _label.Top = _labelTop - shown;   // label daftar ikut tergulir bersama baris pertama
            return shown;
        }

        /// <summary>Tinggi isi paragraf raksasa berubah walau kotaknya tetap setinggi layar: kertas mengukur ulang satuannya.</summary>
        public void WindowedContentChanged()
        {
            if (Parent is DocViewport vp) vp.Remeasure(this);
        }

        private void Relayout()
        {
            if (Box == null) return;
            int y = Box.Height;
            if (_imgs != null) _imgs.Location = new Point(_ed.Px(_ed.Doc.EffPara(Para.Pf).Left ?? 0), y);
            Height = y + (_imgs is { Controls.Count: > 0 } ? _imgs.Height : 0);
            _label?.BringToFront();
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            if (Para.PageBreak)
            {
                using var pen = new Pen(Theme.BLUE_LINE) { DashStyle = System.Drawing.Drawing2D.DashStyle.Dash };
                e.Graphics.DrawLine(pen, 0, 0, Width, 0);
            }
        }
    }

    // =================================================================================================
    // Kotak teks satu paragraf (RichTextBox) yang terikat ke EPara
    // =================================================================================================
    internal sealed class ParaBox : RichTextBox
    {
        private readonly DocEditorForm _ed;
        public readonly EPara Para;
        public readonly System.Collections.IList OwnerList;
        public readonly ETable? Table; public readonly ECell? Cell;
        private bool _suppress;
        /// <summary>Format untuk teks yang akan diketik (tombol B/I/warna ditekan tanpa seleksi).</summary>
        public CharFmt? TypingFormat;
        public bool HasLabel;

        public ParaBox(DocEditorForm ed, EPara para, System.Collections.IList container, ETable? table, ECell? cell)
        {
            _ed = ed; Para = para; OwnerList = container; Table = table; Cell = cell;
            BorderStyle = BorderStyle.None; ScrollBars = RichTextBoxScrollBars.None; WordWrap = true; Multiline = true;
            DetectUrls = false; ShortcutsEnabled = true; AcceptsTab = true; BackColor = Color.White;
            Margin = Padding.Empty;
            Height = 20;
            ContentsResized += (s, e) => FitHeight(e.NewRectangle.Height);
            // dipanggil di tengah pembuatan handle, sebelum RichTextBox memulihkan seleksi yang diset sebelum ada handle
            HandleCreated += (s, e) => LoadPendingText();
        }

        protected override void WndProc(ref Message m)
        {
            // menu klik kanan dibuat saat pertama dibutuhkan: kotak paragraf dibuat dan dibuang terus selama menggulir
            const int WM_CONTEXTMENU = 0x007B, WM_LBUTTONDOWN = 0x0201, WM_LBUTTONDBLCLK = 0x0203;
            if (m.Msg == WM_CONTEXTMENU && ContextMenuStrip == null && !IsDisposed) ContextMenuStrip = BuildMenu();
            if (m.Msg == WM_LBUTTONDOWN && _forwarded is { } fw)
            {
                // klik pertama jatuh di sel yang masih digambar tanpa kotak dan diteruskan ke sini: Windows menganggap klik kedua
                // klik baru karena jendelanya lain, padahal bagi pengguna itu klik ganda (memilih satu kata)
                _forwarded = null;
                var at = PointToScreen(new Point((short)((long)m.LParam & 0xFFFF), (short)(((long)m.LParam >> 16) & 0xFFFF)));
                var size = SystemInformation.DoubleClickSize;
                if (Environment.TickCount64 - fw.Time <= SystemInformation.DoubleClickTime
                    && Math.Abs(at.X - fw.At.X) * 2 <= size.Width && Math.Abs(at.Y - fw.At.Y) * 2 <= size.Height)
                    m.Msg = WM_LBUTTONDBLCLK;
            }
            base.WndProc(ref m);
            if (_shownOff >= 0 && !_settingScroll && !_rendering && !_suppress && MayScrollContent(m.Msg) && Windowed && IsHandleCreated)
            {
                // paragraf raksasa: RichEdit menggulir isinya sendiri (kursor keluar dari kotak setinggi layar ini) → dokumen ikut
                int now = InnerOffset;
                if (now != _shownOff)
                {
                    int delta = now - _shownOff;
                    _shownOff = now;
                    if (Parent is ParaHost host) _ed.Viewport.FollowInner(host, delta);
                }
            }
        }

        private (long Time, Point At)? _forwarded;

        /// <summary>Tekan tombol mouse di titik layar ini, diteruskan dari sel tabel yang tadinya digambar tanpa kotak.</summary>
        internal void ForwardMouseDown(int msg, int keys, Point screen)
        {
            if (IsDisposed) return;
            if (!IsHandleCreated) { Focus(); return; }
            var p = PointToClient(screen);
            p = new Point(Math.Clamp(p.X, 0, Math.Max(0, Width - 1)), Math.Clamp(p.Y, 0, Math.Max(0, Height - 1)));
            SendMessage(Handle, msg, (IntPtr)keys, (IntPtr)((p.Y << 16) | (p.X & 0xFFFF)));
            _forwarded = msg == 0x0201 ? (Environment.TickCount64, screen) : null;
        }

        private bool _renderPending;
        /// <summary>Teks yang sudah dimuat saat handle dibuat; RenderAll pertama sesudahnya tidak perlu memuatnya lagi.</summary>
        private string? _streamed;
        /// <summary>Teks yang dimuat begitu handle dibuat (RenderAll sebelum kotak terpasang).</summary>
        private string? _pendingText;

        /// <summary>Sebelum ada handle, teks yang akan dimuat sudah terbaca (panjang teks untuk menaruh kursor, misalnya).</summary>
        [System.Diagnostics.CodeAnalysis.AllowNull]
        public override string Text
        {
            get => !IsHandleCreated && _pendingText != null ? _pendingText : base.Text;
            set { _pendingText = null; base.Text = value; }
        }

        private void LoadPendingText()
        {
            if (_pendingText is not { } t) return;
            _pendingText = null;
            bool sup = _suppress;
            _suppress = true;
            try { LoadText(t); _streamed = t; }
            finally { _suppress = sup; }
        }

        /// <summary>
        /// Ganti seluruh teks dengan satu pesan EM_SETTEXTEX. Properti Text milik RichTextBox mengalirkan teks lewat callback
        /// (EM_STREAMIN), dan itu bagian termahal saat kotak dibuat sambil menggulir tabel besar.
        /// </summary>
        private void LoadText(string text)
        {
            // teks yang diawali kode RTF akan dibaca sebagai RTF oleh EM_SETTEXTEX: muat sebagai teks biasa lewat aliran
            if (text.StartsWith("{\\rtf", StringComparison.Ordinal) || text.StartsWith("{urtf", StringComparison.Ordinal) || text.IndexOf('\0') >= 0) { base.Text = text; return; }
            var st = new SETTEXTEX { flags = 0, codepage = 1200 };   // ST_DEFAULT: ganti semua, kosongkan urungan bawaan
            SendMessage(Handle, EM_SETTEXTEX, ref st, text);
        }

        protected override void OnHandleCreated(EventArgs e)
        {
            // isi dan format diterapkan RenderAll di bawah: perubahan tinggi selama RichTextBox memuat teksnya sendiri tidak
            // perlu diterapkan (setiap perubahan tinggi ikut menggeser sel dan tabelnya)
            _rendering = _renderPending;
            try { base.OnHandleCreated(e); }
            finally { _rendering = false; }
            if (_renderPending) { _renderPending = false; RenderAll(); }
        }

        // ---------------------------------------------------------------- tinggi kotak
        private int _contentH;
        private bool _barsQueued, _rendering;

        /// <summary>Tinggi isi seluruhnya: tinggi kotak ini bila tidak dibatasi.</summary>
        public int ContentHeight => Math.Max(_contentH + 2, (int)(Font.Height * 1.1));

        private bool OverCap => ContentHeight > _ed.MaxBoxHeight;

        /// <summary>
        /// Paragraf body yang lebih tinggi dari <see cref="DocEditorForm.MaxBoxHeight"/>: kotaknya setinggi layar dan isinya
        /// digeser mengikuti gulir dokumen (ParaHost sebagai <see cref="IWindowedBlock"/>), seperti Word, tanpa bilah gulir sendiri.
        /// </summary>
        public bool Windowed => Table == null && OverCap;

        /// <summary>
        /// Tinggi kotak mengikuti isinya. Kotak yang lebih tinggi dari <see cref="DocEditorForm.MaxBoxHeight"/> tergambar di
        /// tempat yang salah, jadi paragraf body sepanjang itu menjadi kotak setinggi layar yang ikut gulir dokumen, dan isi sel
        /// tabel menjadi area teks setinggi layar dengan bilah gulir sendiri.
        /// </summary>
        private void FitHeight(int contentH)
        {
            _contentH = contentH;
            if (_rendering) return;
            int h = !OverCap ? ContentHeight : Table == null ? _ed.WindowedBoxHeight : _ed.TextAreaHeight;
            if (Height != h) Height = h;
            if (!Windowed && _shownOff >= 0) { if (_shownOff > 0) ShowFrom(0); _shownOff = -1; }
            if (Windowed ? _reported != ContentHeight : _reported >= 0)
            {
                // satuan di kertas setinggi isi, bukan setinggi kotak: kertas diberi tahu walau kotaknya tetap setinggi layar
                _reported = Windowed ? ContentHeight : -1;
                (Parent as ParaHost)?.WindowedContentChanged();
            }
            bool wantBar = OverCap && Table != null, bar = ScrollBars == RichTextBoxScrollBars.Vertical;
            if (wantBar != bar && !_barsQueued && IsHandleCreated)
            {
                _barsQueued = true;
                BeginInvoke(new Action(UpdateScrollBar));   // mengganti bilah gulir membuat ulang handle: tidak di tengah pesan kotak ini
            }
        }

        /// <summary>Kertas berubah tinggi: kotak paragraf raksasa ikut setinggi layar.</summary>
        public void RefitWindow()
        {
            if (Windowed) FitHeight(_contentH);
        }

        private int _shownOff = -1, _reported = -1;
        private bool _settingScroll;

        /// <summary>Paragraf raksasa: tampilkan isi mulai <paramref name="offset"/> piksel dari atas di tepi atas kotak; kembalikan posisi yang tampil.</summary>
        public int ShowFrom(int offset)
        {
            if (!IsHandleCreated) return 0;
            int cur = InnerOffset;
            if (cur != offset)
            {
                var pt = new SCROLLPT { Y = offset };
                _settingScroll = true;
                try { SendMessage(Handle, EM_SETSCROLLPOS, IntPtr.Zero, ref pt); }
                finally { _settingScroll = false; }
                cur = InnerOffset;
            }
            _shownOff = cur;
            return cur;
        }

        /// <summary>Posisi gulir isi kotak ini dalam piksel dari atas isi (RichEdit 4.1 ke atas: 32 bit, tepat per piksel).</summary>
        public int InnerOffset
        {
            get
            {
                if (!IsHandleCreated) return 0;
                var pt = new SCROLLPT();
                bool was = _settingScroll;
                _settingScroll = true;
                try { SendMessage(Handle, EM_GETSCROLLPOS, IntPtr.Zero, ref pt); }
                finally { _settingScroll = was; }
                return pt.Y;
            }
        }

        /// <summary>Pesan yang bisa membuat RichEdit menggulir isinya sendiri (kursor pindah, mengetik, seret memilih, menempel).</summary>
        private static bool MayScrollContent(int msg) => msg is 0x0100 or 0x0102 or 0x0104 or 0x010E or 0x010F or 0x0286
            or 0x0200 or 0x0201 or 0x0202 or 0x0203 or 0x0113 or 0x0300 or 0x0302 or 0x0303 or 0x0304
            or 0x000C or 0x00B1 or 0x00B5 or 0x00B6 or 0x00B7 or 0x00C2 or 0x00C7 or 0x0115 or 0x0437 or 0x0454 or 0x0461;

        private const int EM_GETSCROLLPOS = 0x04DD, EM_SETSCROLLPOS = 0x04DE;
        [StructLayout(LayoutKind.Sequential)] private struct SCROLLPT { public int X, Y; }
        [DllImport("user32.dll")] private static extern IntPtr SendMessage(IntPtr hWnd, int msg, IntPtr wParam, ref SCROLLPT lParam);

        private void UpdateScrollBar()
        {
            _barsQueued = false;
            if (IsDisposed) return;
            var bars = OverCap && Table != null ? RichTextBoxScrollBars.Vertical : RichTextBoxScrollBars.None;
            if (ScrollBars == bars) return;
            int start = SelectionStart, length = SelectionLength;
            bool focused = Focused, sup = _suppress;
            _suppress = true;
            try { ScrollBars = bars; }
            finally { _suppress = sup; }
            Select(Math.Min(start, TextLength), Math.Min(length, Math.Max(0, TextLength - start)));
            if (focused) Focus();
            if (bars != RichTextBoxScrollBars.None) ScrollToCaret();
        }

        private ContextMenuStrip BuildMenu()
        {
            var m = new ContextMenuStrip();
            m.Items.Add("Potong", null, (s, e) => { _ed.TypingSnapshot(); Cut(); });
            m.Items.Add("Salin", null, (s, e) => Copy());
            m.Items.Add("Tempel", null, (s, e) => _ed.PasteText(this));
            if (Table != null && Cell != null)
            {
                var row = Table.Rows.First(r => r.Cells.Contains(Cell));
                var table = Table; var cell = Cell;
                // dijalankan setelah menu tertutup: tabel dibangun ulang, kotak ini beserta menunya ikut dibuang
                void Op(string label, string op) => m.Items.Add(label, null, (s, e) => _ed.BeginInvoke(new Action(() => _ed.TableOp(table, row, cell, op))));
                m.Items.Add(new ToolStripSeparator());
                Op("Sisipkan baris di atas", "rowAbove");
                Op("Sisipkan baris di bawah", "rowBelow");
                if (table.Simple)
                {
                    Op("Sisipkan kolom di kanan", "colRight");
                    Op("Hapus kolom", "colDel");
                }
                Op("Hapus baris", "rowDel");
                m.Items.Add(new ToolStripSeparator());
                Op("Hapus tabel", "tableDel");
            }
            return m;
        }

        // ---------------------------------------------------------------- tampilan dari model
        /// <summary>
        /// Huruf dipakai bersama (tidak pernah dibuang): kotak paragraf dibuat ulang setiap kali digulir ke layar. Satu cache
        /// per thread UI: objek GDI+ yang sama tidak boleh dipakai dua thread sekaligus.
        /// </summary>
        [ThreadStatic] private static Dictionary<(string, float, FontStyle), Font>? _fonts;

        internal static Font MakeFont(CharFmt f, float zoom)
        {
            var style = FontStyle.Regular;
            if (f.B == true) style |= FontStyle.Bold;
            if (f.I == true) style |= FontStyle.Italic;
            if (f.U == true) style |= FontStyle.Underline;
            if (f.S == true) style |= FontStyle.Strikeout;
            // Ukuran titik dirender RichTextBox pada DPI layar; cukup dikalikan zoom editor
            float pt = (float)Math.Round(Math.Max(1f, (f.Sz ?? 22) / 2f * (f.Va is 1 or 2 ? 0.65f : 1f) * zoom), 2);
            var key = (string.IsNullOrWhiteSpace(f.Font) ? "Calibri" : f.Font!, pt, style);
            var fonts = _fonts ??= new();
            if (fonts.TryGetValue(key, out var hit)) return hit;
            Font font;
            try { font = new Font(key.Item1, pt, style, GraphicsUnit.Point); }
            catch { font = new Font("Calibri", pt, style, GraphicsUnit.Point); }
            if (fonts.Count > 512) fonts.Clear();   // hanya lupa; huruf yang masih dipakai kontrol tetap hidup
            fonts[key] = font;
            return font;
        }

        internal static Color ColorOf(int? argb, Color auto) => argb is null or CharFmt.AUTO ? auto : Color.FromArgb(argb.Value | unchecked((int)0xFF000000));

        private CharFmt Base => _ed.Doc.RunBase(Para.Pf);

        public void RenderAll()
        {
            if (!IsHandleCreated)
            {
                // belum terpasang: cukup teksnya; format lengkap diterapkan sekali saat handle dibuat di tempatnya (tidak
                // membuat handle di jendela parkir lalu memindahkannya, tidak menggambar dua kali)
                _pendingText = Para.Text;
                _renderPending = true;
                return;
            }
            _suppress = true;
            _rendering = true;
            int ss = SelectionStart, sl = SelectionLength, keep = _shownOff;
            try
            {
                // teks yang sama sudah dimuat RichTextBox saat handle dibuat: memuatnya lagi hanya membuang waktu
                if (_streamed == null || _streamed != Para.Text) LoadText(Para.Text);
                _streamed = null;
                var b = Base;
                int k = 0, n = Para.Text.Length;
                if (n == 0)
                {
                    var f0 = b.Over(TypingFormat ?? Para.Fmts.FirstOrDefault());
                    Font = MakeFont(f0, _ed.Zoom);
                    SelectAll(); SetSelectionFormat(Font, ColorOf(f0.Color, Color.Black), null, 0);
                }
                while (k < n)
                {
                    int j = k;
                    var fk = k < Para.Fmts.Length ? Para.Fmts[k] : CharFmt.EMPTY;
                    while (j < n && (j < Para.Fmts.Length ? Para.Fmts[j] : CharFmt.EMPTY) == fk) j++;
                    ApplyRun(k, j - k, b.Over(fk));
                    k = j;
                }
                ApplyParaFormat();
                Select(Math.Min(ss, TextLength), Math.Min(sl, Math.Max(0, TextLength - ss)));
            }
            finally { _suppress = false; _rendering = false; }
            // paragraf raksasa: memuat ulang teks menggulir isinya ke atas, padahal kotaknya tetap di bagian yang terlihat
            if (keep >= 0 && Windowed) ShowFrom(keep);
            FitHeight(_contentH);   // tinggi diterapkan sekali, bukan pada setiap perubahan format di atas
        }

        private void ApplyRun(int start, int len, CharFmt f)
        {
            Select(start, len);
            SetSelectionFormat(MakeFont(f, _ed.Zoom), ColorOf(f.Color, Color.Black),
                f.Bg is null or CharFmt.NONE ? BackColor : Color.FromArgb(f.Bg.Value | unchecked((int)0xFF000000)),
                f.Va switch { 1 => (int)(4 * _ed.PxScale), 2 => (int)(-3 * _ed.PxScale), _ => 0 });
        }

        /// <summary>
        /// Huruf, warna, warna latar, dan geser naik/turun untuk seleksi dalam satu pesan EM_SETCHARFORMAT: hasilnya sama
        /// dengan SelectionFont, SelectionColor, SelectionBackColor, lalu SelectionCharOffset, tanpa empat kali menata ulang
        /// baris. <paramref name="back"/> null = warna latar dan geser tidak diubah.
        /// </summary>
        private void SetSelectionFormat(Font font, Color fore, Color? back, int offsetPx)
        {
            var lf = LogFontOf(font);
            uint effects = (font.Bold ? 1u : 0) | (font.Italic ? 2u : 0) | (font.Underline ? 4u : 0) | (font.Strikeout ? 8u : 0);
            var cf = new CHARFORMAT2W
            {
                cbSize = Marshal.SizeOf<CHARFORMAT2W>(),
                dwMask = CFM_FACE | CFM_SIZE | CFM_BOLD | CFM_ITALIC | CFM_STRIKEOUT | CFM_UNDERLINE | CFM_CHARSET | CFM_COLOR,
                dwEffects = effects,   // tanpa CFE_AUTOCOLOR / CFE_AUTOBACKCOLOR: warna yang diberikan berlaku
                yHeight = (int)(font.SizeInPoints * 20),
                bCharSet = lf.CharSet, bPitchAndFamily = lf.Pitch, szFaceName = lf.Face,
                crTextColor = ColorTranslator.ToWin32(fore),
            };
            if (back is { } bc)
            {
                cf.dwMask |= CFM_BACKCOLOR | CFM_OFFSET;
                cf.crBackColor = ColorTranslator.ToWin32(bc);
                cf.yOffset = (int)(offsetPx / (double)LogPixelsY * 72.0 * 20.0);   // seperti SelectionCharOffset
            }
            SendMessage(Handle, EM_SETCHARFORMAT, (IntPtr)SCF_SELECTION, ref cf);
        }

        [ThreadStatic] private static Dictionary<Font, (byte CharSet, byte Pitch, string Face)>? _logFonts;
        private static int _logPixelsY;

        private static int LogPixelsY
        {
            get
            {
                if (_logPixelsY == 0)
                {
                    IntPtr dc = GetDC(IntPtr.Zero);
                    try { _logPixelsY = dc == IntPtr.Zero ? 96 : Math.Max(1, GetDeviceCaps(dc, 90)); }   // LOGPIXELSY
                    finally { if (dc != IntPtr.Zero) ReleaseDC(IntPtr.Zero, dc); }
                }
                return _logPixelsY;
            }
        }

        /// <summary>LOGFONT huruf ini (set karakter, keluarga, nama) seperti yang dipakai SelectionFont; dibaca sekali per huruf.</summary>
        private static (byte CharSet, byte Pitch, string Face) LogFontOf(Font f)
        {
            var map = _logFonts ??= new Dictionary<Font, (byte, byte, string)>(ReferenceEqualityComparer.Instance);
            if (map.TryGetValue(f, out var v)) return v;
            var lf = new LOGFONTW();
            f.ToLogFont(lf);
            v = (lf.lfCharSet, lf.lfPitchAndFamily, string.IsNullOrEmpty(lf.lfFaceName) ? f.Name : lf.lfFaceName);
            if (map.Count > 512) map.Clear();
            map[f] = v;
            return v;
        }

        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
        private sealed class LOGFONTW
        {
            public int lfHeight, lfWidth, lfEscapement, lfOrientation, lfWeight;
            public byte lfItalic, lfUnderline, lfStrikeOut, lfCharSet, lfOutPrecision, lfClipPrecision, lfQuality, lfPitchAndFamily;
            [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 32)] public string lfFaceName = "";
        }

        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
        private struct CHARFORMAT2W
        {
            public int cbSize; public uint dwMask; public uint dwEffects; public int yHeight; public int yOffset; public int crTextColor;
            public byte bCharSet; public byte bPitchAndFamily;
            [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 32)] public string szFaceName;
            public short wWeight; public short sSpacing; public int crBackColor; public int lcid; public int dwReserved;
            public short sStyle; public short wKerning; public byte bUnderlineType; public byte bAnimation; public byte bRevAuthor; public byte bUnderlineColor;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct SETTEXTEX { public uint flags; public uint codepage; }

        private const int EM_SETCHARFORMAT = 0x0444, EM_SETTEXTEX = 0x0461, SCF_SELECTION = 0x0001;
        private const uint CFM_BOLD = 0x1, CFM_ITALIC = 0x2, CFM_UNDERLINE = 0x4, CFM_STRIKEOUT = 0x8, CFM_SIZE = 0x80000000, CFM_COLOR = 0x40000000,
            CFM_FACE = 0x20000000, CFM_OFFSET = 0x10000000, CFM_CHARSET = 0x08000000, CFM_BACKCOLOR = 0x04000000;
        [DllImport("user32.dll", CharSet = CharSet.Unicode)] private static extern IntPtr SendMessage(IntPtr hWnd, int msg, IntPtr wParam, ref CHARFORMAT2W lParam);
        [DllImport("user32.dll")] private static extern IntPtr SendMessage(IntPtr hWnd, int msg, IntPtr wParam, IntPtr lParam);
        [DllImport("user32.dll", CharSet = CharSet.Unicode)] private static extern IntPtr SendMessage(IntPtr hWnd, int msg, ref SETTEXTEX wParam, string lParam);
        [DllImport("user32.dll")] private static extern IntPtr GetDC(IntPtr hwnd);
        [DllImport("user32.dll")] private static extern int ReleaseDC(IntPtr hwnd, IntPtr dc);
        [DllImport("gdi32.dll")] private static extern int GetDeviceCaps(IntPtr dc, int index);

        // PARAFORMAT2 (perataan rata kiri-kanan, indentasi, spasi) — tidak semua tersedia lewat properti RichTextBox
        [StructLayout(LayoutKind.Sequential)]
        private struct PARAFORMAT2
        {
            public int cbSize; public uint dwMask; public short wNumbering; public short wReserved; public int dxStartIndent; public int dxRightIndent; public int dxOffset;
            public short wAlignment; public short cTabCount; [MarshalAs(UnmanagedType.ByValArray, SizeConst = 32)] public int[] rgxTabs;
            public int dySpaceBefore; public int dySpaceAfter; public int dyLineSpacing; public short sStyle; public byte bLineSpacingRule; public byte bOutlineLevel;
            public short wShadingWeight; public short wShadingStyle; public short wNumberingStart; public short wNumberingStyle; public short wNumberingTab; public short wBorderSpace; public short wBorderWidth; public short wBorders;
        }
        [DllImport("user32.dll", CharSet = CharSet.Auto)] private static extern IntPtr SendMessage(IntPtr hWnd, int msg, IntPtr wParam, ref PARAFORMAT2 lParam);

        public void ApplyParaFormat()
        {
            if (!IsHandleCreated) { _renderPending = true; return; }   // diterapkan RenderAll saat handle dibuat
            var e = _ed.Doc.EffPara(Para.Pf);
            float z = _ed.Zoom;   // twip RichEdit sudah mengikuti DPI layar; kalikan zoom saja
            int T(int tw) => (int)Math.Round(tw * z);
            int left = e.Left ?? 0, first = e.FirstLine ?? 0;
            var pf = new PARAFORMAT2
            {
                cbSize = Marshal.SizeOf<PARAFORMAT2>(), rgxTabs = new int[32],
                dwMask = 0x1 | 0x2 | 0x4 | 0x8 | 0x40 | 0x80 | 0x100,
                dxStartIndent = T(HasLabel ? left : Math.Max(0, left + first)),
                dxOffset = HasLabel ? 0 : T(-first),
                dxRightIndent = T(e.Right ?? 0),
                wAlignment = (short)(e.Align switch { 1 => 3, 2 => 2, 3 => 4, _ => 1 }),
                dySpaceBefore = T(e.Before ?? 0),
                dySpaceAfter = T(e.After ?? 0),
            };
            int line = e.Line ?? 240;
            if (e.LineRule == "exact") { pf.bLineSpacingRule = 4; pf.dyLineSpacing = T(line); }
            else if (e.LineRule == "atLeast") { pf.bLineSpacingRule = 3; pf.dyLineSpacing = T(line); }
            else { pf.bLineSpacingRule = 5; pf.dyLineSpacing = (int)Math.Round(line / 240.0 * 20); }
            bool sup = _suppress; _suppress = true;
            int ss = SelectionStart, sl = SelectionLength;
            SelectAll();
            SendMessage(Handle, 0x447, IntPtr.Zero, ref pf);
            Select(ss, sl);
            _suppress = sup;
        }

        // ---------------------------------------------------------------- model dari ketikan
        protected override void OnTextChanged(EventArgs e)
        {
            base.OnTextChanged(e);
            if (_suppress || _ed.LoadingUi) return;
            var now = Text.Replace("\r", "");
            var old = Para.Text;
            if (now == old) return;
            _ed.TypingSnapshot();
            var d = TextDiff.Align(old, now);
            var nf = new CharFmt[now.Length];
            for (int k = 0; k < old.Length; k++) { int j = d.OldToNew[k]; if (j >= 0 && j < nf.Length) nf[j] = k < Para.Fmts.Length ? Para.Fmts[k] : CharFmt.EMPTY; }
            var typed = new List<(int, int)>();
            foreach (var ins in d.Inserts)
            {
                CharFmt inherit = TypingFormat ?? (ins.At > 0 && ins.At - 1 < Para.Fmts.Length ? Para.Fmts[ins.At - 1] : Para.Fmts.Length > 0 ? Para.Fmts[0] : CharFmt.EMPTY);
                for (int j = ins.From; j < ins.To && j < nf.Length; j++) nf[j] = inherit;
                if (TypingFormat != null) typed.Add((ins.From, ins.To - ins.From));
            }
            for (int j = 0; j < nf.Length; j++) nf[j] ??= CharFmt.EMPTY;
            Para.Text = now; Para.Fmts = nf;
            if (typed.Count > 0)
            {
                _suppress = true;
                int ss = SelectionStart;
                foreach (var (s, l) in typed) ApplyRun(s, l, Base.Over(TypingFormat));
                Select(ss, 0);
                _suppress = false;
            }
            _ed.MarkDirty();
        }

        // ---------------------------------------------------------------- format seleksi
        public CharFmt FormatAtCaret()
        {
            int i = SelectionLength > 0 ? SelectionStart : SelectionStart - 1;
            var f = TypingFormat ?? (i >= 0 && i < Para.Fmts.Length ? Para.Fmts[i] : Para.Fmts.FirstOrDefault() ?? CharFmt.EMPTY);
            return Base.Over(f);
        }

        public CharFmt EffectiveAtSelection() => FormatAtCaret();

        public void ApplyCharFormat(Func<CharFmt, CharFmt> change)
        {
            int s = SelectionStart, l = SelectionLength;
            if (l == 0)
            {
                // tanpa seleksi: berlaku untuk ketikan berikutnya; bila paragraf kosong, juga tanda paragraf
                var cur = TypingFormat ?? (s > 0 && s - 1 < Para.Fmts.Length ? Para.Fmts[s - 1] : Para.Fmts.FirstOrDefault() ?? CharFmt.EMPTY);
                TypingFormat = change(cur);
                if (Para.Text.Length == 0) RenderAll();
                return;
            }
            var nf = (CharFmt[])Para.Fmts.Clone();
            if (nf.Length < Para.Text.Length) nf = nf.Concat(Enumerable.Repeat(CharFmt.EMPTY, Para.Text.Length - nf.Length)).ToArray();
            for (int k = s; k < s + l && k < nf.Length; k++) nf[k] = change(nf[k]);
            Para.Fmts = nf;
            RenderAll();
            Select(s, l);
            (Parent as ParaHost)?.UpdateLabel();
        }

        // ---------------------------------------------------------------- keyboard
        protected override void OnGotFocus(EventArgs e) { base.OnGotFocus(e); _ed.OnBoxFocused(this); }

        protected override void OnMouseDown(MouseEventArgs e) { TypingFormat = null; base.OnMouseDown(e); }

        protected override void OnSelectionChanged(EventArgs e)
        {
            base.OnSelectionChanged(e);
            if (!_suppress && Focused)
            {
                _ed.SyncToolbar();
                _ed.RevealCaret(this);   // mengetik / panah di paragraf yang sudah digulir menjauh: tampilkan lagi
            }
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                var m = ContextMenuStrip;
                ContextMenuStrip = null;
                m?.Dispose();
            }
            base.Dispose(disposing);
        }

        protected override void OnKeyDown(KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter && !e.Shift && !e.Control)
            {
                e.SuppressKeyPress = true; e.Handled = true;
                if (Cell != null && Cell.Locked) return;
                _ed.SplitParagraph(this);
                return;
            }
            if (e.KeyCode == Keys.Enter && e.Shift) { e.SuppressKeyPress = true; SelectedText = "\n"; return; }
            if (e.KeyCode == Keys.Back && SelectionLength == 0 && SelectionStart == 0 && !(Cell?.Locked ?? false)) { e.SuppressKeyPress = true; _ed.MergeWithPrevious(this); return; }
            if (e.KeyCode == Keys.Delete && SelectionLength == 0 && SelectionStart == TextLength && !(Cell?.Locked ?? false)) { e.SuppressKeyPress = true; _ed.MergeNext(this); return; }
            if (e.KeyCode == Keys.Up && !e.Shift && GetLineFromCharIndex(SelectionStart) == 0) { e.Handled = true; _ed.MoveFocus(this, -1); return; }
            if (e.KeyCode == Keys.Down && !e.Shift && GetLineFromCharIndex(SelectionStart) == GetLineFromCharIndex(TextLength)) { e.Handled = true; _ed.MoveFocus(this, 1); return; }
            if (e.KeyCode == Keys.Left && !e.Shift && SelectionStart == 0 && SelectionLength == 0) { e.Handled = true; _ed.MoveFocus(this, -1); return; }
            if (e.KeyCode == Keys.Right && !e.Shift && SelectionStart == TextLength && SelectionLength == 0) { e.Handled = true; _ed.MoveFocus(this, 1); return; }
            if (e.Control && e.KeyCode == Keys.V) { e.SuppressKeyPress = true; _ed.PasteText(this); return; }
            if (e.Shift && e.KeyCode == Keys.Insert) { e.SuppressKeyPress = true; _ed.PasteText(this); return; }
            if (e.KeyCode is Keys.Left or Keys.Right or Keys.Up or Keys.Down or Keys.Home or Keys.End) TypingFormat = null;
            base.OnKeyDown(e);
        }
    }

    // =================================================================================================
    // Bagian tabel: beberapa baris utuh, atau potongan satu baris yang sangat tinggi
    // =================================================================================================
    /// <summary>
    /// Bagian tabel yang menjadi satu kontrol di kertas. Tabel biasa cukup satu bagian; tabel besar dipecah per beberapa
    /// baris, dan baris yang sangat tinggi (mis. tabel tata letak 1×1 berisi seluruh dokumen) dipotong per rentang paragraf.
    /// Dengan begitu tabel ribuan baris tidak membuat ribuan kotak sekaligus, dan tidak ada kontrol yang melewati batas
    /// koordinat jendela.
    /// </summary>
    internal sealed class TablePart
    {
        public readonly ETable Table;
        /// <summary>Baris [Row0, Row1).</summary>
        public readonly int Row0, Row1;
        /// <summary>Potongan ke berapa dari baris <see cref="Row0"/> (0 sampai <see cref="Slices"/> − 1); baris utuh: 0 dari 1.</summary>
        public readonly int Slice, Slices;
        // per sel baris yang dipotong: paragraf pertama potongan ini dan paragraf pertama potongan berikutnya (null = akhir sel)
        private readonly EPara?[]? _from, _to;

        public TablePart(ETable table, int row0, int row1)
        {
            Table = table; Row0 = row0; Row1 = row1; Slice = 0; Slices = 1;
        }

        public TablePart(ETable table, int row, int slice, int slices, EPara?[] from, EPara?[] to)
        {
            Table = table; Row0 = row; Row1 = row + 1; Slice = slice; Slices = slices; _from = from; _to = to;
        }

        public bool IsSlice => Slices > 1;
        /// <summary>Bagian pertama tabel: jarak atas tabel ada di sini.</summary>
        public bool First => Row0 == 0 && Slice == 0;
        /// <summary>Bagian terakhir tabel: garis bawah dan jarak bawah tabel ada di sini.</summary>
        public bool Last => Row1 >= Table.Rows.Count && Slice == Slices - 1;

        /// <summary>
        /// Rentang paragraf sel ke-<paramref name="ci"/> baris <see cref="Row0"/> yang tampil di bagian ini. false = potongan
        /// sudah tidak cocok dengan isi sel (paragraf batasnya terhapus): perlu disusun ulang.
        /// </summary>
        public bool Range(int ci, ECell cell, out int from, out int to)
        {
            from = 0; to = cell.Paras.Count;
            if (!IsSlice || _from == null || _to == null || ci >= _from.Length) return true;
            int a = _from[ci] is { } f ? IndexOf(cell.Paras, f) : cell.Paras.Count;
            int b = _to[ci] is { } t ? IndexOf(cell.Paras, t) : cell.Paras.Count;
            if (a < 0 || b < a) { from = to = cell.Paras.Count; return false; }
            from = a; to = b;
            return true;
        }

        private static int IndexOf(List<EPara> list, EPara p)
        {
            for (int i = 0; i < list.Count; i++) if (ReferenceEquals(list[i], p)) return i;
            return -1;
        }
    }

    // =================================================================================================
    // Tabel: sel berisi paragraf yang bisa diedit, garis tepi digambar sendiri
    // =================================================================================================
    internal sealed class TableHost : Panel
    {
        private sealed record CellBox(ECell Cell, CellPanel Panel, int Col, int Span);

        private readonly DocEditorForm _ed;
        private readonly ETable _t;
        /// <summary>Baris (atau potongan baris) tabel yang digambar kontrol ini.</summary>
        public readonly TablePart Part;
        private readonly List<List<CellBox>> _rows = new();
        private bool _layoutPending;
        private int[] _colX = Array.Empty<int>();
        internal const int PAD = 5;

        public TableHost(DocEditorForm ed, TablePart part)
        {
            _ed = ed; Part = part; _t = part.Table;
            // sel diletakkan sendiri (DoLayout): tata letak bawaan WinForms tidak perlu berjalan setiap kali tinggi satu sel
            // berubah, dan itu yang paling mahal saat ratusan sel dibuat sambil menggulir
            SuspendLayout();
            DoubleBuffered = true; BackColor = Color.White; Cursor = Cursors.IBeam;
            Margin = new Padding(0, part.First ? 2 : 0, 0, part.Last ? 4 : 0);
            Width = ed.TextWidthPx;
            Build();
            DoLayout();
        }

        /// <summary>Kotak paragraf yang sudah dibuat (isi sel lain masih digambar tanpa kotak).</summary>
        public IEnumerable<ParaBox> Boxes()
        {
            foreach (var h in Hosts()) if (h.Box is { } b) yield return b;
        }

        /// <summary>Semua paragraf sel di bagian ini, urut baris lalu sel.</summary>
        public IEnumerable<ParaHost> Hosts()
        {
            foreach (var row in _rows) foreach (var c in row) foreach (Control k in c.Panel.Controls) if (k is ParaHost ph) yield return ph;
        }

        public ParaHost? HostOf(EPara p) => Hosts().FirstOrDefault(h => ReferenceEquals(h.Para, p));

        /// <summary>Paragraf sel di bawah titik ini (koordinat bagian tabel), atau yang terdekat di sel itu.</summary>
        public ParaHost? HostAt(Point pt)
        {
            for (int i = 0; i < _rows.Count && i + 1 < _rowY.Count; i++)
            {
                if (pt.Y >= _rowY[i + 1] && i + 2 < _rowY.Count) continue;
                foreach (var c in _rows[i])
                {
                    int x1 = _colX[Math.Min(c.Col + c.Span, _colX.Length - 1)];
                    if (pt.X >= x1 && !ReferenceEquals(c, _rows[i][^1])) continue;
                    return c.Cell.VCont ? null : c.Panel.HostAt(new Point(pt.X - c.Panel.Left, pt.Y - c.Panel.Top));
                }
            }
            return null;
        }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            base.OnMouseDown(e);
            HostAt(e.Location)?.TakeMouseDown(this, e);
        }

        private void Build()
        {
            _colX = _ed.ColumnX(_t);
            Width = Math.Max(_colX[^1] + 1, 40);
            bool stale = false;
            for (int ri = Part.Row0; ri < Math.Min(Part.Row1, _t.Rows.Count); ri++)
            {
                var row = _t.Rows[ri];
                var cells = new List<CellBox>(row.Cells.Count);
                int col = 0;
                for (int ci = 0; ci < row.Cells.Count; ci++)
                {
                    var cell = row.Cells[ci];
                    int span = Math.Max(1, cell.Span);
                    int w = DocEditorForm.CellTextWidth(_colX, col, span);
                    Color? fill = cell.Fill is { } f ? ParaBox.ColorOf(f, Color.White) : null;
                    var panel = new CellPanel(fill ?? Color.White);
                    if (!cell.VCont)
                    {
                        if (cell.Locked && Part.Slice == 0)
                            panel.Controls.Add(new Label
                            {
                                Text = "⊞ berisi tabel di dalam sel — teks bisa diedit, susunan tabel dalamnya tetap utuh saat disimpan",
                                AutoSize = true, MaximumSize = new Size(w, 0), ForeColor = Theme.PAPER_MUTED, Font = Theme.FontBody(8f), Margin = new Padding(0, 0, 0, 4)
                            });
                        if (cell.Paras.Count == 0 && !Part.IsSlice) cell.Paras.Add(EPara.Blank(-1, new ParaFmt()));
                        if (!Part.Range(ci, cell, out int from, out int to)) stale = true;
                        for (int i = from; i < to; i++)
                        {
                            panel.Controls.Add(new ParaHost(_ed, cell.Paras[i], cell.Paras, _t, cell, w, paint: true, fill: fill));
                        }
                    }
                    panel.SizeChanged += (s, e) => RequestLayout();
                    Controls.Add(panel);
                    cells.Add(new CellBox(cell, panel, col, span));
                    col += span;
                }
                _rows.Add(cells);
            }
            if (stale) _ed.RequestTableResplit(_t);
        }

        protected override void OnCreateControl()
        {
            base.OnCreateControl();
            DoLayout();   // semua kotak teks sudah dibuat dan digambar: tinggi bagian ini langsung benar
        }

        private void RequestLayout()
        {
            if (_layoutPending || !IsHandleCreated) { if (!IsHandleCreated) DoLayout(); return; }
            _layoutPending = true;
            BeginInvoke(new Action(() => { _layoutPending = false; if (!IsDisposed) DoLayout(); }));
        }

        private readonly List<int> _rowY = new();

        // potongan baris: jarak dalam sel hanya di atas potongan pertama dan di bawah potongan terakhir, agar isi sel menyambung
        private int PadTop => Part.Slice == 0 ? PAD : 0;
        private int PadBottom => Part.Slice == Part.Slices - 1 ? PAD : 0;

        private void DoLayout()
        {
            _rowY.Clear();
            int y = 0, minH = Part.IsSlice ? 0 : 22;
            foreach (var cells in _rows)
            {
                _rowY.Add(y);
                int h = minH;
                foreach (var c in cells) if (!c.Cell.VCont) h = Math.Max(h, c.Panel.Height + PadTop + PadBottom);
                foreach (var c in cells) c.Panel.Location = new Point(_colX[Math.Min(c.Col, _colX.Length - 1)] + PAD, y + PadTop);
                y += h;
            }
            _rowY.Add(y);
            // garis bawah baris terakhir milik bagian ini hanya untuk bagian terakhir; bagian berikutnya menggambar garis atasnya
            Height = Math.Max(1, y + (Part.Last ? 1 : 0));
            Invalidate();
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            var g = e.Graphics;
            using var pen = new Pen(_t.Bordered ? Color.FromArgb(60, 60, 60) : Color.FromArgb(200, 205, 215)) { DashStyle = _t.Bordered ? System.Drawing.Drawing2D.DashStyle.Solid : System.Drawing.Drawing2D.DashStyle.Dot };
            bool top = Part.Slice == 0, bottom = Part.Slice == Part.Slices - 1;
            for (int i = 0; i < _rows.Count && i + 1 < _rowY.Count; i++)
            {
                int ri = Part.Row0 + i;
                var next = ri + 1 < _t.Rows.Count ? _t.Rows[ri + 1] : null;
                int y0 = _rowY[i], y1 = _rowY[i + 1];
                foreach (var c in _rows[i])
                {
                    int x0 = _colX[Math.Min(c.Col, _colX.Length - 1)], x1 = _colX[Math.Min(c.Col + c.Span, _colX.Length - 1)];
                    if (c.Cell.Fill is { } f) { using var b = new SolidBrush(ParaBox.ColorOf(f, Color.White)); g.FillRectangle(b, x0, y0, x1 - x0, y1 - y0); }
                    // sel gabungan vertikal: tanpa garis atas agar tampak menyatu dengan sel di atasnya
                    if (top && !c.Cell.VCont) g.DrawLine(pen, x0, y0, x1, y0);
                    g.DrawLine(pen, x0, y0, x0, y1);
                    g.DrawLine(pen, x1, y0, x1, y1);
                    if (bottom && !ContinuesBelow(next, c.Col)) g.DrawLine(pen, x0, y1, x1, y1);
                }
            }
            // isi sel yang panelnya tanpa jendela (semua paragrafnya masih digambar tanpa kotak)
            IntPtr hdc = IntPtr.Zero;
            try
            {
                foreach (var cells in _rows)
                    foreach (var c in cells)
                    {
                        if (c.Panel.Shown || c.Panel.Controls.Count == 0 || !c.Panel.Bounds.IntersectsWith(e.ClipRectangle)) continue;
                        if (hdc == IntPtr.Zero) hdc = g.GetHdc();
                        c.Panel.PaintParas(hdc, c.Panel.Left, c.Panel.Top, e.ClipRectangle);
                    }
            }
            finally { if (hdc != IntPtr.Zero) g.ReleaseHdc(hdc); }
        }

        /// <summary>Sel yang mulai di kolom ini pada baris berikutnya adalah lanjutan sel gabungan vertikal.</summary>
        private static bool ContinuesBelow(ERow? next, int col)
        {
            if (next == null) return false;
            int c = 0;
            foreach (var cell in next.Cells)
            {
                if (c == col) return cell.VCont;
                if (c > col) return false;
                c += Math.Max(1, cell.Span);
            }
            return false;
        }
    }

    // =================================================================================================
    // Isi satu sel tabel
    // =================================================================================================
    /// <summary>
    /// Isi satu sel tabel: paragraf disusun dari atas ke bawah menurut urutannya, dan tinggi panel mengikuti isinya. Sama
    /// seperti FlowLayoutPanel, tetapi tanpa mesin tata letak WinForms yang ikut berjalan setiap kali satu kotak berubah tinggi.
    /// </summary>
    internal sealed class CellPanel : Panel
    {
        /// <param name="back">Warna sel: latar panel tidak tembus pandang, karena teks yang digambar sendiri tidak ikut
        /// tergeser saat WinForms menggambar latar induk untuk anak yang tembus pandang.</param>
        public CellPanel(Color back)
        {
            SuspendLayout();
            Margin = Padding.Empty; Padding = Padding.Empty; BackColor = back;
            Size = new Size(1, 0);
            Cursor = Cursors.IBeam;
            DoubleBuffered = true;
            Visible = false;   // jendelanya dibuat hanya bila ada anak yang butuh jendela (ShowWindow)
        }

        /// <summary>
        /// Panel punya jendela: ada kotak teks yang sudah dibuat atau label. Selama tidak, panel ini hanya mengatur letak
        /// paragrafnya dan isinya digambar tabel induknya: ratusan sel tabel tanpa satu jendela pun.
        /// </summary>
        public bool Shown { get; private set; }

        public void ShowWindow()
        {
            if (Shown) return;
            Shown = true;
            Visible = true;
        }

        /// <summary>Gambar paragraf anak yang masih tanpa kotak, dengan pojok kiri atas panel ini di (ox, oy) pada <paramref name="hdc"/>.</summary>
        public void PaintParas(IntPtr hdc, int ox, int oy, Rectangle clip)
        {
            foreach (Control c in Controls)
                if (c is ParaHost { Box: null } ph && clip.IntersectsWith(new Rectangle(ox + ph.Left, oy + ph.Top, ph.Width, ph.Height)))
                    ph.PaintText(hdc, ox + ph.Left, oy + ph.Top);
        }

        /// <summary>Paragraf anak di titik ini (koordinat panel), atau yang terdekat: di atas paragraf pertama / di bawah yang terakhir.</summary>
        public ParaHost? HostAt(Point pt)
        {
            ParaHost? last = null;
            foreach (Control c in Controls)
            {
                if (c is not ParaHost ph) continue;
                if (pt.Y < ph.Bottom) return ph;
                last = ph;
            }
            return last;
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            IntPtr hdc = IntPtr.Zero;
            try
            {
                foreach (Control c in Controls)
                {
                    if (c is not ParaHost { Box: null } ph || !e.ClipRectangle.IntersectsWith(ph.Bounds)) continue;
                    if (hdc == IntPtr.Zero) hdc = e.Graphics.GetHdc();
                    ph.PaintText(hdc, ph.Left, ph.Top);
                }
            }
            finally { if (hdc != IntPtr.Zero) e.Graphics.ReleaseHdc(hdc); }
        }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            base.OnMouseDown(e);
            // di atas paragraf yang masih digambar tanpa kotak (kotak yang sudah ada menerima kliknya sendiri)
            if (HostAt(e.Location) is { Box: null } ph) ph.TakeMouseDown(this, e);
        }

        /// <summary>Sisipkan kotak paragraf tepat di bawah <paramref name="after"/>.</summary>
        public void InsertAfter(Control c, Control after)
        {
            Controls.Add(c);
            Controls.SetChildIndex(c, Controls.GetChildIndex(after) + 1);
            Stack();
        }

        protected override void OnControlAdded(ControlEventArgs e)
        {
            base.OnControlAdded(e);
            if (e.Control is { } c)
            {
                c.SizeChanged += ChildSized;
                if (c is not ParaHost { Box: null }) ShowWindow();
            }
            Stack();
        }

        protected override void OnControlRemoved(ControlEventArgs e)
        {
            base.OnControlRemoved(e);
            if (e.Control is { } c) c.SizeChanged -= ChildSized;
            Stack();
        }

        private void ChildSized(object? sender, EventArgs e) => Stack();

        /// <summary>Susun anak-anak dari atas ke bawah sesuai urutannya, lalu sesuaikan ukuran panel.</summary>
        public void Stack()
        {
            int y = 0, w = 1;
            bool movedPainted = false;
            foreach (Control c in Controls)
            {
                y += c.Margin.Top;
                if (c.Left != c.Margin.Left || c.Top != y)
                {
                    c.Location = new Point(c.Margin.Left, y);
                    movedPainted |= c is ParaHost { Box: null };
                }
                y += c.Height + c.Margin.Bottom;
                w = Math.Max(w, c.Margin.Left + c.Width + c.Margin.Right);
            }
            if (Width != w || Height != y) Size = new Size(w, y);
            if (movedPainted && Shown) Invalidate();   // paragraf tanpa jendela tidak menggambar ulang dirinya sendiri
        }
    }
}
