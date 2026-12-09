# Depup Office Desktop v4.4.3

> **Depup Office Desktop v4.4.3 - gratis. Berkas diproses di PC ini dan tidak diunggah; internet hanya dipakai untuk “Buka dari link” dan halaman kebijakan privasi. Donasi sukarela via https://saweria.co/depupdonate (tidak membuka fitur premium, diproses di luar aplikasi)**

Hasil migrasi aplikasi Android **DepupOffice** (`cloud.depup.office`) menjadi aplikasi desktop native Windows menggunakan **C# .NET 8.0 (Windows Forms + GDI+)** untuk **Microsoft Visual Studio 2022 / 2026**.

Fitur utama versi Android dipertahankan dan berjalan di PC ini. Paket NuGet yang dipakai hanya dua paket resmi Microsoft: `Microsoft.EntityFrameworkCore.Sqlite` (riwayat berkas) dan `Microsoft.Web.WebView2` (pratinjau Word/Excel).

* **Berkas tidak diunggah**: pemrosesan dokumen, PDF, OCR (mesin OCR bawaan Windows), QR Code, TTS, dan enkripsi berjalan di PC ini. Internet hanya dipakai untuk “Buka dari link” (setelah pengguna setuju) dan memuat versi terbaru kebijakan privasi.
* **Privacy Policy Online & Offline Fallback**: Dilengkapi `PrivacyPolicyForm` berbasis Microsoft Edge WebView2 yang memuat `https://depupstudio.com/office/privacy-policy` saat online dan otomatis beralih (*fallback*) ke `Documents\DepupOffice\privacy.html` saat offline.
* **Donasi Saweria & Kontak Resmi Compliant**: Seluruh tautan donasi, email, dan repositori dibuka di browser/aplikasi eksternal bawaan OS via `Process.Start`.
* **Siap Buka & Build di Visual Studio**: Cukup buka `DepupOfficeDesktop.sln` di Microsoft Visual Studio dan tekan **F5** (`Start`).

### Tautan Resmi
* **Privacy Policy:** https://depupstudio.com/office/privacy-policy
* **Donasi:** https://saweria.co/depupdonate
* **Kontak:** depupdev@gmail.com
* **Repo:** https://github.com/MeledakCik/DepupOffice

---

## Struktur Solusi Visual Studio & Peta Migrasi (Kotlin Android → C# .NET Desktop)

| Modul Android / Fitur | Modul Visual Studio (C# .NET 8) | Deskripsi Fitur yang Dimigrasikan |
| :--- | :--- | :--- |
| `MainActivity.kt` | `Forms/MainForm*.cs` | Jendela utama dengan navigasi samping: **Beranda** (Pindai dokumen, Buka berkas, Dokumen baru, Edit PDF; alat populer untuk pengguna baru, lalu *Baru dibuka*, *Disematkan*, dan *Catatan*), **Dokumen** (Terkini, Ditandai, Hasil olahan, cari nama atau isi berkas), **Buat** (dokumen baru, templat, surat organisasi, usaha & UMKM), **Alat** (kelola PDF, konversi, gambar & foto, tanda tangan & keamanan, baca & bagikan), dan **Pengaturan**. Pintasan **Catatan** dan **Brankas** di sidebar; `Ctrl+K` cari, `Ctrl+O` buka, `Ctrl+L` buka dari link, `Ctrl +`/`Ctrl −` ukuran tampilan; seret berkas ke jendela untuk langsung memilih tindakan |
| `PrivacyPolicy` | `Forms/PrivacyPolicyForm.cs`, `Core/PrivacyManager.cs` & `privacy.html` | Jendela kebijakan privasi (Microsoft Edge WebView2) yang memuat versi online dan otomatis beralih ke salinan offline; tautan donasi, email, dan repositori dibuka di browser/aplikasi bawaan Windows |
| `DocEditorActivity.kt` | `Forms/DocEditorForm.cs` | Editor dokumen Word (`.docx`) WYSIWYG per bagian (Judul Bab, Paragraf, Catatan), Bold/Italic/Align, Templat (`Surat Lamaran Kerja`, `CV Profesional`, `Kosong`), pengaturan kertas (`A4`, `Letter`, `F4`), margin, spasi, Voice Reader, Cetak, dan ekspor `.docx` + `.pdf` |
| `SheetEditorActivity.kt` | `Forms/SheetEditorForm.cs` | Editor Spreadsheet Excel (`.xlsx` & `.csv`) dengan Formula Bar (`fx`), parser rumus rekursif (`=SUM`, `=AVERAGE`, `=MIN`, `=MAX`, `=COUNT`, `=ABS`, `=ROUND`, `=INT`, `A1:D5`), Templat (`Laporan Keuangan`, `Invoice`, `Presensi`), semua lembar kerja berkas (tab bawah: tambah, ganti nama, sembunyikan, hapus; `Ctrl+PgUp/PgDn`), Simpan (`Ctrl+S`) menimpa berkas yang sedang dibuka / Simpan Sebagai (`Ctrl+Shift+S`) ke `.xlsx` atau `.csv`. Rumus Excel yang belum dihitung editor (rujukan lembar lain, fungsi baru) disimpan kembali apa adanya; sebelum menimpa berkas berisi grafik, format angka, dan sejenisnya, editor menawarkan simpan sebagai salinan. PDF dibuat lewat **Cetak** atau **Office ke PDF** |
| `ViewerActivity.kt` | `Forms/ViewerForm.cs` | Pembaca multi-format (`.pdf`, `.docx`, `.xlsx`, `.csv`, `.txt`, gambar) dengan **4 Tema Kertas Eye-Care** (`Siang`, `Malam #0F172A`, `Sepia #FBF0D9`, `Eye-Care Hijau #E2F0D9`), Zoom `50%–250%`, Bookmark, Tanda Tangan PDF, Voice Reader, dan Cetak |
| `PdfAnnotateActivity.kt` | `Forms/PdfEditorForm.cs` | Edit teks, beri anotasi dengan pena dan stabilo, tambahkan gambar atau tanda tangan, lalu simpan salinan PDF. Halaman asli tetap utuh (teks tajam dan bisa dicari, ukuran hampir tidak bertambah); hanya halaman dengan area yang ditutup (Tutup/Hapus, Edit Teks Asli) yang disimpan sebagai gambar agar isi di bawahnya benar-benar terhapus dari berkas. |
| `CameraActivity.kt` & `ScanEditActivity.kt` | `Forms/ScanCameraForm.cs` & `Forms/ScanEditForm.cs` | Ambil foto dari webcam Windows atau impor gambar dengan **Pindai** (`Ctrl+Shift+S`). Atur urutan dan batas potong halaman, luruskan foto, tutup area sensitif, lalu ekspor PDF, Word, JPG, atau rincian struk ke Excel. |
| `VaultActivity.kt` | `Forms/VaultForm.cs` & `Core/VaultManager.cs` | Brankas Pribadi Terenkripsi **AES-256-GCM**. Kunci master dibungkus PIN/kata sandi (`PBKDF2-SHA256`, 600.000 iterasi) dan Windows DPAPI, jadi hanya terbuka dengan PIN yang benar; ada jeda yang makin lama setelah 5 kali PIN salah |
| `DocxWriter.kt` & `XlsxWriter.kt` | `Core/DocxWriter.cs` & `Core/XlsxWriter.cs` | Generator OpenXML `.docx` dan `.xlsx` murni (`System.IO.Compression.ZipArchive`) tanpa library pihak ketiga |
| `OfficeReader.kt` | `Core/OfficeReader.cs` | Pembaca dokumen `.docx`, `.xlsx` (termasuk `sharedStrings.xml`), dan `.csv` tanpa library pihak ketiga |
| `PdfWriter.kt`, `Pdf.kt`, `Export.kt` & `Ocr.kt` | `Core/PdfWriter.cs` & `Core/PdfEngine.cs` | Penulis biner **PDF 1.6** dengan stream gambar JPEG (`DCTDecode`), lapisan teks OCR, enkripsi password **AES-128 (`AESV2`)**, Gabung, Pisah, Kompres Target SSCASN/CPNS, Susun Halaman, Filter `ToDocument`, dan Ekstrak TTD Transparan |
| `ScanAi.kt` & `QrManager.kt` | `Core/ScanAi.cs` & `Core/QrManager.cs` | Deteksi tepi dokumen otomatis (`DetectCrop` & `DetectSkew`) serta Generator & Pemindai Kode QR standar **ISO/IEC 18004** (Reed-Solomon) |
| `VoiceReaderManager.kt` & `PrintHelper.kt` | `Core/VoiceReaderManager.cs` & `Core/PrintHelper.cs` | Pembaca suara dokumen offline memakai **Windows SAPI 5** (`0.75x`–`2.0x`, `id-ID` & `en-US`) dan pencetakan langsung via `PrintDialog` |
| `SignatureView.kt`, `Ui.kt` & `Util.kt` | `Controls/SignaturePadControl.cs`, `Controls/CustomControls.cs`, `Core/Theme.cs` & `Core/AppStorage.cs` | Sistem desain *Stitch Depup PDF System*, kanvas tanda tangan transparan, serta manajemen konfigurasi & folder `Documents\DepupOffice` |

---

## Fitur Khusus Windows

* **Pemulihan otomatis** (`Core/Recovery.cs`, `Forms/AutoRecover.cs` & `Forms/PdfEditRecovery.cs`): editor Word, Excel, Presentasi, dan PDF menyimpan salinan perubahan yang belum disimpan secara berkala (paling lambat 2 menit), terenkripsi DPAPI di `%LOCALAPPDATA%\DepupOfficeDesktop\Recovery`. Bila aplikasi tertutup mendadak, salinan itu ditawarkan saat aplikasi dibuka lagi. Berkas asli tidak disentuh. Di Editor PDF yang disalin adalah objek suntingannya (teks, kotak, coretan, gambar), jadi setelah dipulihkan semuanya masih bisa digeser, diubah, atau dihapus. Bisa dimatikan di **Pengaturan → Sistem**.
* **Editor di jendela sendiri** (`Forms/EditorWindows.cs`): Editor Word, Spreadsheet, Presentasi, dan PDF terbuka sebagai jendela terpisah dengan tombolnya sendiri di taskbar, seperti Office. Jendela utama tetap bisa dipakai dan beberapa dokumen bisa disunting bersamaan. Membuka lagi berkas yang sedang disunting akan memajukan editornya. Saat jendela utama ditutup, setiap editor ditutup lebih dulu dan menawarkan simpan; memilih Batal membiarkan aplikasi tetap terbuka.
* **Dokumen Word panjang** (`Forms/DocViewport.cs`): Editor Word hanya membuat kotak teks untuk paragraf di sekitar layar, sehingga dokumen ribuan paragraf tetap terbuka dalam waktu kurang dari setengah detik dan bisa disunting sampai akhir. Ctrl+Home/Ctrl+End, Page Up/Page Down, Cari, dan Urungkan bekerja di seluruh dokumen. Tabel besar ditampilkan per beberapa baris, jadi tabel 1.000 baris terbuka dalam waktu kurang dari satu detik, dan sel berisi ribuan paragraf (tabel tata letak) dipotong per kelompok paragraf. Paragraf yang sangat panjang menjadi area teks dengan bilah gulirnya sendiri, dan gambar paling tinggi setinggi area teks satu halaman, seperti di Word. Tinggi paragraf yang belum tampil dihitung dari lebar huruf yang sebenarnya, jadi bilah gulir sudah tepat sejak dokumen dibuka.
* **Buka berkas dari Explorer** (`Core/FileAssociations.cs` & `Core/SingleInstance.cs`): opsional, menambahkan Depup Office ke menu **Buka dengan** untuk `.pdf`, `.docx`, `.xlsx`, `.pptx`, dan `.csv`. Hanya berlaku untuk akun Windows ini dan tidak mengganti aplikasi bawaan. Berkas yang dibuka saat aplikasi sudah berjalan masuk ke jendela yang sama.
* **Laporan kesalahan** (`Core/AppLog.cs`): galat yang ditangani tanpa pesan (mis. satu catatan rusak dilewati, pengaturan gagal disimpan) dan galat tak terduga dicatat ke `%LOCALAPPDATA%\DepupOfficeDesktop\log.txt`, dibatasi ±512 KB. Laporan hanya ada di PC ini dan tidak pernah dikirim; lihat atau hapus di **Pengaturan → Sistem → Laporan kesalahan**, lalu lampirkan sendiri bila ingin melapor.
* **EXE ke PDF** (`Core/ExeToPdf.cs`): mengambil PDF dari berkas `.exe` hasil "PDF to EXE" tanpa menjalankannya. Mengenali PDF yang disimpan apa adanya, yang disamarkan dengan kunci VaySoft, dan yang disamarkan dengan kunci XOR lain (kunci dipulihkan dari tabel xref, PDF 1.x maupun 2.0). Pemakaian pertama meminta pernyataan bahwa Anda berhak atas berkas tersebut.

---

## Kebijakan Privasi & Kepatuhan Donasi (v4.4.3)

* **Pernyataan Resmi:** `Depup Office Desktop v4.4.3 - gratis. Berkas diproses di PC ini dan tidak diunggah; internet hanya dipakai untuk "Buka dari link" dan halaman kebijakan privasi. Donasi sukarela via https://saweria.co/depupdonate (tidak membuka fitur premium, diproses di luar aplikasi)`
* **URL Privacy Policy Resmi:** `https://depupstudio.com/office/privacy-policy`
* **Fallback Offline Otomatis:** `Documents\DepupOffice\privacy.html` (dikonfigurasi di `DepupOfficeDesktop.csproj` dengan `CopyToOutputDirectory = PreserveNewest` dan otomatis dibuat oleh `PrivacyManager.EnsurePrivacyFileExists()`).
* **Email Kontak Developer:** `depupdev@gmail.com`
* **Link Donasi Resmi:** `https://saweria.co/depupdonate`

---

## Cara Membuka & Menjalankan di Microsoft Visual Studio

### Prasyarat
* **Microsoft Visual Studio 2022** (versi 17.8+) atau **Visual Studio 2026**
* Workload: **.NET desktop development** (sudah menyertakan **.NET 8.0 SDK**)

### Langkah 1 — Buka Solusi di Visual Studio
1. Clone repo ini (atau ekstrak arsip sumbernya) ke sebuah folder.
2. Klik dua kali file **`DepupOfficeDesktop.sln`** untuk membukanya di **Microsoft Visual Studio**.
3. Tekan **`F5`** (atau klik tombol hijau **Start / DepupOfficeDesktop**) untuk kompilasi dan menjalankan aplikasi tanpa perlu internet.

### Langkah 2 — Cara Membuat File .EXE Mandiri (Standalone Single-File)

**Via Visual Studio UI:**
1. Klik kanan pada proyek **`DepupOfficeDesktop`** di *Solution Explorer* → **Publish...**
2. Pilih target **Folder** → **Next** → **Finish**.
3. Klik **Show all settings**:
   * **Configuration:** `Release | Any CPU`
   * **Target Runtime:** `win-x64`
   * **Deployment Mode:** `Self-contained`
   * Centang **Produce single file**
4. Klik **Save**, lalu **Publish**.

**Via Terminal / Developer Command Prompt:**
```bat
dotnet publish DepupOfficeDesktop\DepupOfficeDesktop.csproj -c Release -r win-x64 --self-contained true -p:PublishSingleFile=true -p:IncludeNativeLibrariesForSelfExtract=true -o ./publish
```
File siap pakai akan tersedia di `publish\DepupOffice.exe` beserta `publish\privacy.html`.

---

## Lokasi Penyimpanan Lokal di Windows

* **Folder Dokumen Utama (`OutDir`):** `C:\Users\<NamaUser>\Documents\DepupOffice`
* **File Privacy Policy Offline:** `C:\Users\<NamaUser>\Documents\DepupOffice\privacy.html`
* **Folder Gambar & QR (`PicturesDir`):** `C:\Users\<NamaUser>\Documents\DepupOffice\Gambar`
* **Folder Salinan (`DownloadsDir`):** `C:\Users\<NamaUser>\Documents\DepupOffice\Salinan`
* **Folder Brankas Terenkripsi AES-256 (`VaultDir`):** `%LocalAppData%\DepupOfficeDesktop\vault`

## Struktur repo

* `DepupOfficeDesktop/` — aplikasi Windows (WinForms, .NET 8).
* `DepupOfficeDesktop.Tests/` — uji xUnit, termasuk uji alur UI dan potret tampilan (isi variabel `DEPUP_SHOTS` untuk menyimpan potretnya).
* `mac/` — versi macOS (Avalonia), lihat `mac/README.md`.
* `docs/catatan/` — catatan migrasi dan perbaikan dari versi-versi sebelumnya.
* `tools/` — pembuat ikon.

## Lisensi
Gratis. Donasi tidak membuka fitur premium.

---
*Dikembangkan oleh MeledakCik - C# .NET 8.0 (Windows Forms)*

