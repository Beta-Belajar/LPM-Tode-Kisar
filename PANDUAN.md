# LPM Kelurahan Tode Kisar: Sistem Pengelolaan Dana PEM (versi Web Google)

Aplikasi ini menggantikan aplikasi PowerShell lama (`server.ps1` + Excel COM +
Word) dengan:

| Lapisan | Teknologi | File |
|---|---|---|
| Database & laporan | Google Sheets | dibuat otomatis oleh `setupAwal()` |
| Template & arsip dokumen | Google Docs + Google Drive (PDF) | dibuat otomatis oleh `setupAwal()` |
| Backend API | Google Apps Script Web App (`doGet` / `doPost`) | `apps-script/Code.gs`, `apps-script/DataAwal.gs`, `apps-script/appsscript.json` |
| Frontend | 1 file HTML (Tailwind CSS v4 CDN + Alpine.js + SheetJS + ExcelJS + jsPDF; palet Premium Blue & White) | `index.html` |

Semua layanan di atas gratis dengan akun Google biasa.

---

## Bagian 1: Analisis & Desain Struktur Google Sheets

### 1.1 Entitas dan rumus yang diambil dari aplikasi lama

Sumber analisis: `server.ps1` (fungsi `Read-ReportData`, `Get-AutomationInfo`,
`Handle-ApiSetoran`, `Invoke-PemutihanScript`, `Invoke-KelolaPenerima`,
`Invoke-TambahLampiran`), `web/app.js`, dan workbook
`LAPORAN DANA PEM KEL TODE KISAR DESEMBER 2026.xlsx`.

**Entitas**

| Entitas lama (Excel) | Isi | Tab baru |
|---|---|---|
| Sheet rekap `DES 2026` baris 6-16 | 11 penyaluran/pengguliran (No, nama, tanggal, jumlah penerima) | `Data_Lampiran` |
| Sheet lampiran `PENY 1`…`PENG 8` | 149 penerima: nama, RT, RW, usaha, modal, cicilan, pemutihan, KET | `Data_Kelompok_Usaha` |
| Kolom H "Cicilan bulan ini" (Tahap 5 setoran) | setoran angsuran | `Transaksi_Keuangan` (jenis `ANGSURAN`) |
| Baris N-V (bunga, admin, ATK, pajak, hadiah, setoran NN/lebih) (Tahap 3) | dana masuk/keluar bulanan | `Transaksi_Keuangan` (`DANA_MASUK` / `DANA_KELUAR`) |
| Penerima baru di lampiran terbaru (Kelola Penerima) | pencairan modal | `Transaksi_Keuangan` (`PENCAIRAN_MODAL`) + `Data_Kelompok_Usaha` |
| Pemutihan RIP (kolom K + KET "RIP") | penghapusan sisa piutang | `Transaksi_Keuangan` (`PEMUTIHAN`) |
| Baris "SALDO BUKU BANK SEBENARNYA" (Tahap 5 saldo) | saldo rekening bank per bulan | `Rekap_Bulanan.Saldo_Buku_Bank` |
| Surat pengantar `.doc`, cover `.docx` | dokumen bulanan | template Google Docs + `Log_Surat` |
| `auth.json` (admin, ketua) | akun & peran | `Pengaturan` kolom E-J |
| Riwayat proses | catatan aktivitas | `Log_Aktivitas` |

**Rumus (sama persis dengan Excel lama)**

Per penerima (sheet lampiran):

```
I  Cicilan s.d. bulan ini = G (cicilan s.d. bulan lalu) + H (cicilan bulan ini)
J  Sisa cicilan           = F (modal) - I
Status                    = LUNAS bila sisa <= 0, PEMUTIHAN bila ada pemutihan, selain itu BELUM LUNAS
```

Rekap (sheet bulan):

```
H = F + G                 (cicilan s.d. bulan ini)
I = E - H - J             (sisa cicilan, J = pemutihan)
K  DANA PEM               = 750.000.000
L  TOTAL SISA CICILAN     = I + J
M  SISA DANA PEM DI BANK  = K - L
N  bunga bank s.d. bulan lalu, O admin s.d. bulan ini, P ATK s.d. bulan ini,
Q  bunga bank bulan ini, R pajak s.d. bulan ini
S  SALDO BUNGA            = N - O - P + Q - R
T  Hadiah KCU, U Setoran NN, V Setoran lebih
W  SALDO BANK             = M + S + T + U + V
   SELISIH                = W - saldo buku bank sebenarnya
```

Di versi web, nilai "s.d. bulan lalu" dan "bulan ini" **dihitung otomatis dari
tanggal transaksi**, sehingga Tahap 1 (siapkan bulan), Tahap 2 (roll-over) dan
Tahap 4 (roll-over lampiran) tidak diperlukan lagi.

Cek hasil migrasi: dengan data Desember 2026, aplikasi menghasilkan
**W = Rp 291.648.637**, sama dengan file Excel.

**Dashboard**

```
Total Dana Masuk       = K + Σ cicilan (termasuk cicilan sebelum migrasi) + bunga + T + U + V
Total Dana Tersalurkan = Σ modal seluruh lampiran (E)
Total Biaya            = O + P + R (+ biaya lain)
Sisa Saldo Kas         = Total Dana Masuk - Tersalurkan - Biaya  (= W)
```

### 1.2 Struktur tab (baris 1 = header)

Format: **Tanggal** `dd/mm/yyyy`, **Rupiah** `"Rp "#,##0` (tampil `Rp 1.000.000`
karena lokal spreadsheet diset `Indonesia`), **Waktu** `dd/mm/yyyy hh:mm:ss`.

#### `Pengaturan`
Kolom A-C (kunci-nilai):

| Kunci | Contoh nilai | Format |
|---|---|---|
| NAMA_LEMBAGA, KELURAHAN, KECAMATAN, KOTA, ALAMAT_SEKRETARIAT, TELEPON, TEMPAT_SURAT | kop surat | teks |
| NAMA_KETUA, NAMA_BENDAHARA, NAMA_SEKRETARIS, NAMA_LURAH, JABATAN_LURAH, NIP_LURAH | penanda tangan | teks |
| TUJUAN_SURAT_PENGANTAR | `Walikota Kupang;Dinas Koperasi, UKM Kota Kupang;Camat Kota Lama;Lurah Tode Kisar` | teks, pisah `;` |
| FORMAT_NOMOR_SURAT | `{no}/LPM/Tode Kisar/{romawi}/{tahun}` | teks |
| FORMAT_NOMOR_KUITANSI | `{no}/KW/LPM-TK/{romawi}/{tahun}` | teks |
| NOMOR_SURAT_TERAKHIR_2026 | `13` (otomatis naik) | angka |
| DANA_PEM | `750000000` | Rupiah |
| TANGGAL_MIGRASI | `01/12/2026` | Tanggal |
| SALDO_AWAL_BUNGA / ADMIN / ATK / PAJAK / BIAYA_LAIN / HADIAH / SETORAN_NN / SETORAN_LEBIH / LAIN_MASUK | posisi Excel Desember 2026 | Rupiah |

Kolom E-J (akun): `Username | Password | Role | Nama_Lengkap | Status | Login_Terakhir`
- `Password`: ketik sandi/PIN biasa; setelah login pertama otomatis diganti hash `sha256$…`.
- `Role`: hanya `ADMIN` yang boleh menulis/mengubah data. `BENDAHARA`, `KETUA`, `LURAH`, `VIEWER` hanya lihat, cari, dan unduh (lihat bagian *Hak akses (v1.3.1)*).
- `Status`: `AKTIF` / `NONAKTIF`.

#### `Dashboard_Ringkasan`
`Indikator | Nilai | Keterangan | Diperbarui` diisi ulang otomatis setiap ada
transaksi (Nilai Rupiah, Diperbarui = waktu).

#### `Transaksi_Keuangan`
| Kolom | Format / isi |
|---|---|
| ID_Transaksi | UUID |
| No_Bukti | `TRX-2026-00001` (berurutan per tahun, aman dari tabrakan karena LockService) |
| Tanggal | Tanggal |
| Periode | teks `YYYY-MM` |
| Jenis | `DANA_MASUK`, `DANA_KELUAR`, `PENCAIRAN_MODAL`, `ANGSURAN`, `PEMUTIHAN` |
| Kategori | `DANA_PEM`, `BUNGA_BANK`, `HADIAH_KCU`, `SETORAN_NN`, `SETORAN_LEBIH`, `LAIN_MASUK`, `ADMIN_BANK`, `ATK`, `PAJAK`, `BIAYA_LAIN`, `MODAL_USAHA`, `ANGSURAN`, `PEMUTIHAN` |
| Arus | `MASUK` / `KELUAR` / `NON_KAS` |
| Nominal | Rupiah |
| ID_Penerima, Nama_Penerima, ID_Lampiran | relasi |
| Uraian | teks |
| Nomor_Surat | nomor surat/kuitansi |
| Link_PDF | URL PDF Drive |
| Status | `AKTIF` / `BATAL` |
| Dicatat_Oleh, Dicatat_Pada, Diubah_Oleh, Diubah_Pada | audit |

#### `Data_Kelompok_Usaha`
`ID_Penerima | ID_Lampiran | No_Urut | Nama_Penerima | RT | RW | Jenis_Usaha | No_HP | Tanggal_Cair (Tanggal) | Modal (Rp) | Cicilan_Awal (Rp) | Pemutihan_Awal (Rp) | Total_Cicilan (Rp) | Total_Pemutihan (Rp) | Sisa_Cicilan (Rp) | Status | Keterangan | Status_Data | Dibuat_Pada | Diubah_Pada`

- `Cicilan_Awal` / `Pemutihan_Awal` = posisi sebelum aplikasi dipakai (hasil migrasi).
- `Total_Cicilan`, `Total_Pemutihan`, `Sisa_Cicilan`, `Status` ditulis ulang otomatis oleh script, **jangan diketik manual**.
- `Status`: `BELUM LUNAS` / `LUNAS` / `PEMUTIHAN`; `Status_Data`: `AKTIF` / `NONAKTIF`.

#### `Data_Lampiran`
`ID_Lampiran | No | Jenis (PENYALURAN/PENGGULIRAN) | Nama_Tahap | Kode | Tanggal_Salur (Tanggal) | Status (AKTIF/DITUTUP) | Keterangan | Dibuat_Pada`

Aturan lama tetap berlaku: pencairan baru hanya ke lampiran **AKTIF**; membuat
pengguliran baru otomatis menutup yang lama.

#### `Rekap_Bulanan`
`Periode | Bulan | Tahun | Tanggal_Laporan | Dana_PEM | Total_Modal | Cicilan_SD_Bulan_Lalu | Cicilan_Bulan_Ini | Total_Cicilan | Sisa_Cicilan | Pemutihan | Saldo_Bank_Hitung | Saldo_Buku_Bank | Selisih | Nomor_Surat | Link_PDF_Surat | Link_PDF_Laporan | Diperbarui_Oleh | Diperbarui_Pada`
(semua nominal Rupiah). Diisi saat saldo buku disimpan atau dokumen bulanan dibuat.

#### `Log_Surat`
`ID_Surat | Nomor_Surat | Tanggal_Surat | Jenis_Dokumen | Ref_ID | Perihal | Nama_Tujuan | Nominal (Rp) | Nama_File | Link_PDF | ID_File | Dibuat_Oleh | Dibuat_Pada`

#### `Log_Aktivitas`
`Waktu | Username | Role | Aksi | Detail | Status` (pengganti "Riwayat Proses").

#### `Catatan_Penerima` (baru di versi 1.1)
`ID_Catatan | ID_Penerima | Tanggal | Catatan | Dicatat_Oleh | Dicatat_Pada | Status`
Catatan bebas per penerima (kunjungan, kendala usaha, janji bayar). Dihapus = `Status` jadi `HAPUS`, barisnya tetap ada.

#### `Riwayat_Setoran` (baru di versi 1.1)
`Periode | ID_Penerima | Nama_Penerima | ID_Lampiran | Cicilan_Bulan_Ini | Cicilan_SD_Bulan_Ini | Pemutihan | Sumber_File | Diimpor_Oleh | Diimpor_Pada`
Hasil impor file Excel laporan bulanan lama. Dipakai untuk riwayat setoran per
penerima dan grafik tren dashboard. Bulan sebelum migrasi juga mengisi
`Rekap_Bulanan` (ringkasan bulan) untuk grafik tren. Dua tab ini dibuat
otomatis saat pertama kali dipakai, jadi instalasi lama tidak perlu menjalankan
`setupAwal()` lagi.

---

## Bagian 2: Template Google Docs & Google Drive

### 2.1 Folder Drive (dibuat otomatis oleh `setupAwal()`)

```
LPM Tode Kisar - Dana PEM/            <- FOLDER_ROOT_ID (spreadsheet ikut dipindah ke sini)
├── 01 Template Dokumen/              <- FOLDER_TEMPLATE_ID (6 template Google Docs)
├── 02 Arsip PDF/                     <- FOLDER_ARSIP_ID
│   └── 2026/12 - Desember/Transaksi/ ...   (dibuat otomatis per tahun/bulan)
│   └── 2026/12 - Desember/Laporan/   ...
└── 03 Temp (boleh dikosongkan)/      <- FOLDER_TEMP_ID (salinan Docs sementara)
```

ID otomatis tersimpan di **Project Settings → Script Properties**. Bila ingin
memakai folder/template buatan sendiri, salin ID dari URL
(`https://drive.google.com/drive/folders/<ID>` atau
`https://docs.google.com/document/d/<ID>/edit`) ke objek `CONFIG` di atas
`Code.gs`:

| Kunci CONFIG | Isi |
|---|---|
| `SPREADSHEET_ID` | ID Google Sheets (kosongkan bila script dibuat dari menu Extensions di spreadsheet itu) |
| `FOLDER_ARSIP_ID`, `FOLDER_TEMP_ID`, `FOLDER_TEMPLATE_ID`, `FOLDER_ROOT_ID` | ID folder |
| `TEMPLATE.PENCAIRAN`, `ANGSURAN`, `BUKTI_KAS`, `PEMUTIHAN`, `SURAT_PENGANTAR`, `LAPORAN_BULANAN` | ID dokumen template |
| `LOGO_LPM_FILE_ID` | (opsional) ID file `logo-lpm.png` yang diunggah ke Drive, agar kop template memuat logo. Isi **sebelum** menjalankan `setupAwal()` |

### 2.2 Template yang dibuat otomatis

| Kunci | Dokumen | Dipakai untuk |
|---|---|---|
| `PENCAIRAN` | Berita Acara Penyerahan + Kuitansi (2 halaman) | Pencairan Modal |
| `ANGSURAN` | Kuitansi Setoran Angsuran | Angsuran |
| `BUKTI_KAS` | Bukti Kas Masuk/Keluar | Dana Masuk / Dana Keluar |
| `PEMUTIHAN` | Berita Acara Pemutihan | Pemutihan |
| `SURAT_PENGANTAR` | Surat Pengantar (1 halaman per tujuan) | Laporan Bulanan |
| `LAPORAN_BULANAN` | Cover + rekap + saldo bank + lampiran (A4 landscape) | Laporan Bulanan |

Template boleh diubah bebas di Google Docs (font, tata letak, logo, kop di
**header**). Yang penting placeholder di bawah tetap ditulis persis, termasuk
kurung kurawal ganda.

### 2.3 Daftar placeholder

**Umum (semua template):**
`{{nama_lembaga}}` `{{kelurahan}}` `{{kecamatan}}` `{{kota}}` `{{alamat_sekretariat}}`
`{{telepon}}` `{{tempat_surat}}` `{{nama_ketua}}` `{{nama_bendahara}}` `{{nama_sekretaris}}`
`{{nama_lurah}}` `{{jabatan_lurah}}` `{{nip_lurah}}` `{{tanggal_cetak}}` `{{waktu_cetak}}`

**Transaksi (PENCAIRAN, ANGSURAN, BUKTI_KAS, PEMUTIHAN):**

| Placeholder | Contoh isi |
|---|---|
| `{{nomor_surat}}` | `14/LPM/Tode Kisar/XII/2026` atau `001/KW/LPM-TK/XII/2026` |
| `{{no_bukti}}` | `TRX-2026-00001` |
| `{{tanggal}}`, `{{tanggal_cair}}` | `21/12/2026` |
| `{{tanggal_panjang}}`, `{{tanggal_surat}}` | `21 Desember 2026` |
| `{{tempat_tanggal}}` | `Kupang, 21 Desember 2026` |
| `{{hari}}` | `Senin` |
| `{{bulan_tahun}}` | `Desember 2026` |
| `{{nama_penerima}}`, `{{nama_kelompok}}` | nama penerima/kelompok |
| `{{rt}}` `{{rw}}` `{{jenis_usaha}}` `{{no_hp}}` | data penerima |
| `{{nama_lampiran}}`, `{{tanggal_salur}}` | `Pengguliran IX`, `21 Desember 2026` |
| `{{nominal}}`, `{{nominal_bantuan}}` | `Rp 5.000.000` |
| `{{nominal_angka}}` | `5.000.000` |
| `{{terbilang}}` | `Lima juta rupiah` |
| `{{modal}}` | `Rp 5.000.000` |
| `{{cicilan_sebelum}}`, `{{cicilan_total}}` | cicilan sebelum / sesudah transaksi |
| `{{sisa_sebelum}}`, `{{sisa_cicilan}}` | sisa sebelum / sesudah transaksi |
| `{{angsuran_ke}}` | `3` |
| `{{pemutihan}}`, `{{status_pinjaman}}`, `{{keterangan}}` | `LUNAS` / `BELUM LUNAS` / `RIP` |
| `{{jenis_transaksi}}`, `{{kategori}}`, `{{arus}}`, `{{judul_bukti}}`, `{{uraian}}`, `{{dicatat_oleh}}` | untuk bukti kas |

**Surat pengantar:** `{{nomor_surat}}` `{{tanggal_surat}}` `{{tempat_tanggal}}`
`{{tujuan}}` (diganti per halaman) `{{bulan_laporan}}` `{{BULAN_LAPORAN}}`
`{{perihal}}` `{{jumlah_lampiran}}`.

**Laporan bulanan:** `{{judul_laporan}}` `{{bulan_laporan}}` `{{BULAN_LAPORAN}}`
`{{tanggal_laporan}}` `{{tempat_tanggal}}` `{{nomor_surat}}` `{{saldo_bank}}`
`{{saldo_buku}}` `{{selisih}}` `{{total_modal}}` `{{total_sisa}}` `{{jumlah_penerima}}`
serta tiga placeholder tabel yang **harus berdiri sendiri dalam satu paragraf**:
`{{tabel_rekap}}` (rekap A-K), `{{tabel_saldo}}` (K-W + saldo buku + selisih),
`{{tabel_lampiran}}` (satu tabel per lampiran + tanda tangan, dipisah page break).

---

## Bagian 3 & 4: Kode

- `apps-script/Code.gs`: backend lengkap (API, login, LockService, rumus, PDF, setup).
- `apps-script/DataAwal.gs`: 11 lampiran + 149 penerima dari Excel Desember 2026.
- `apps-script/Aset.gs`: logo LPM resolusi tinggi dan latar sampul laporan (dari file sampul Word lama) untuk PDF laporan lengkap.
- `apps-script/appsscript.json`: manifest (zona waktu `Asia/Makassar`, izin, web app).
- `index.html`: frontend. Konstanta `GAS_WEB_APP_URL` ada di baris pertama blok `<script>` terakhir.

**Daftar aksi API** (POST body `{"action": "...", "token": "...", "data": {...}}`):

| Aksi | Peran | Keterangan |
|---|---|---|
| `login` | publik | `{username, password}` → token sesi 6 jam |
| `me`, `logout`, `gantiPassword` | semua | |
| `referensi`, `dashboard`, `dashboardV4`, `listTransaksi`, `listPenerima`, `detailPenerima`, `listLampiran`, `laporanBulanan`, `listSurat`, `listPeriode`, `aset`, `statusImpor`, `dataLaporanLengkap` | semua (juga lewat GET) | baca |
| `simpanDana`, `pencairanModal`, `simpanAngsuran`, `ubahTransaksi`, `simpanPenerima`, `simpanLampiran`, `generatePdf`, `simpanSaldoBuku`, `generateSuratPengantar`, `generateLaporanBulanan`, `siapkanLaporanLengkap`, `simpanLaporanLengkap`, `simpanCatatan`, `hapusCatatan` | Admin | tulis (pakai LockService) |
| `pemutihan`, `batalTransaksi`, `hapusPenerima`, `imporRiwayat`, tambah penerima lama, ubah modal | Admin | |

Respons selalu `{"status": "success" | "error", "message": "...", "data": ...}`.

**CORS:** Apps Script tidak bisa menjawab preflight `OPTIONS`, jadi frontend
mengirim `POST` dengan `Content-Type: text/plain`. Itu termasuk "simple request"
sehingga browser tidak mengirim preflight, dan respons `ContentService`
otomatis membawa `Access-Control-Allow-Origin: *`. Jangan ganti header itu
menjadi `application/json`.

---

## Langkah Deploy (urut, agar tidak terkena error izin)

1. **Buat spreadsheet**: buka <https://sheets.new>, beri nama
   `Database LPM Tode Kisar - Dana PEM`.
2. **Buka Apps Script**: menu **Extensions → Apps Script**.
3. **Tempel kode**:
   - Hapus isi `Code.gs`, tempel isi `apps-script/Code.gs`.
   - Klik **+ → Script**, beri nama `DataAwal`, tempel isi `apps-script/DataAwal.gs`.
   - Klik **+ → Script**, beri nama `Aset`, tempel isi `apps-script/Aset.gs` (file panjang berisi gambar, tempel semuanya).
   - **Project Settings (ikon gerigi) → centang "Show appsscript.json manifest file in editor"**,
     lalu kembali ke Editor, buka `appsscript.json`, ganti seluruh isinya dengan
     `apps-script/appsscript.json`. Di Project Settings pastikan **Time zone** = `(GMT+08:00) Makassar`.
   - Tekan **Ctrl+S**.
4. *(Opsional)* Unggah `logo-lpm.png` ke Drive, salin ID-nya ke `CONFIG.LOGO_LPM_FILE_ID`.
5. **Jalankan setup & beri izin**: pilih fungsi `setupAwal` di toolbar → **Run**.
   - Muncul "Authorization required" → **Review permissions** → pilih akun Google LPM.
   - Muncul "Google hasn't verified this app" → klik **Advanced** →
     **Go to … (unsafe)** → **Allow**. (Ini normal untuk script milik sendiri.)
   - Tunggu ±1 menit. Buka **Execution log**: catat ID folder, ID template,
     dan **username + sandi awal** (admin, bendahara, ketua, lurah).
6. **Periksa hasil**: di spreadsheet harus ada 10 tab; di Drive ada folder
   `LPM Tode Kisar - Dana PEM` berisi 3 subfolder dan 6 template. Tab
   `Pengaturan` → periksa nama pengurus, tujuan surat, `TANGGAL_MIGRASI` dan
   saldo awal.
7. **Deploy web app**: **Deploy → New deployment** → ikon gerigi → **Web app**.
   - Description: `LPM v1`
   - **Execute as: Me**
   - **Who has access: Anyone** (wajib, agar halaman di GitHub/Cloudflare bisa memanggil API; keamanan tetap dijaga login aplikasi)
   - **Deploy** → salin **Web app URL** (`https://script.google.com/macros/s/…/exec`).
8. **Uji API**: buka URL tersebut di browser. Harus tampil
   `{"status":"success","message":"API aktif",…}`.
9. **Atur frontend**: buka `index.html`, ganti
   `const GAS_WEB_APP_URL = "MASUKKAN_URL_APPS_SCRIPT_DISINI";` dengan URL tadi.
10. **Hosting gratis**:
    - **GitHub Pages**: buat repository, unggah `index.html`, **Settings → Pages →
      Deploy from branch → main / root**. Alamat: `https://<user>.github.io/<repo>/`.
    - **Cloudflare Pages**: **Workers & Pages → Create → Pages → Upload assets**,
      unggah folder berisi `index.html`. Alamat: `https://<nama>.pages.dev`.
11. **Login** dengan akun admin, lalu segera ganti sandi di menu **Akun**.

**Setiap kali `Code.gs` diubah**: **Deploy → Manage deployments → pensil (Edit) →
Version: New version → Deploy**. URL tetap sama. Bila memakai "New deployment",
URL berubah dan `index.html` harus diperbarui.

**Bila muncul error izin setelah menambah fitur**: jalankan sembarang fungsi
(misalnya `hitungUlangSemua`) dari editor sekali untuk memberi izin baru, lalu
buat versi deployment baru.

---

## Alur kerja bulanan (pengganti Tahap 1-5)

| Aplikasi lama | Versi web |
|---|---|
| Tahap 1 Siapkan bulan baru | tidak perlu: periode baru otomatis. Transaksi bertanggal setelah hari ini tetap boleh (form memberi peringatan dan minta konfirmasi), dan bulannya langsung muncul di daftar Laporan dengan label "(bulan depan)" |
| Tahap 2 / 4 Roll-over cicilan & bunga | tidak perlu: dihitung dari tanggal transaksi |
| Tahap 3 Input biaya (admin, ATK, bunga, pajak) | Input Transaksi → Dana Masuk (bunga) / Dana Keluar (admin, ATK, pajak) |
| Tahap 5 Setoran (5 baris) | Input Transaksi → Angsuran (maks 5 baris sekali simpan) |
| Tahap 5 Saldo buku | Laporan Bulanan → Saldo buku bank |
| Pemutihan RIP | Input Transaksi → Pemutihan (Admin) |
| Kelola penerima / Tambah pengguliran | Kelompok Usaha → Ubah / + Pengguliran baru; Input → Pencairan Modal |
| Audit & PDF gabungan | Laporan Bulanan → **Export PDF Laporan Lengkap** (sampul + surat pengantar per tujuan + laporan + semua lampiran, satu file F4) |
| Riwayat setoran / Lampiran | Kelompok Usaha → tab Kelompok Usaha & tab Penerima, klik nama untuk rincian |
| Backup & Restore | Google Sheets **File → Version history** |

**Catatan migrasi Desember 2026:** saldo awal (bunga s.d. November, admin, ATK,
pajak s.d. Desember) dan cicilan per penerima diambil dari file Excel
Desember 2026. Untuk bulan Desember 2026, catat di aplikasi **hanya transaksi
yang belum masuk file Excel** (misalnya bunga bank Desember dan setoran
Desember), agar tidak tercatat dua kali.

**Fitur lama yang tidak ikut dipindah:** Asisten AI (Ollama lokal), bot
Telegram, dan Simulasi Cicilan. Riwayat setoran dari workbook lama bisa dibawa
masuk lewat **Akun → Impor Riwayat dari Excel Laporan Bulanan Lama**.

---

## Versi 1.1: yang berubah

**Dashboard** memakai tampilan dashboard v4 aplikasi lama: pilihan bulan,
baris info laporan, 4 kartu utama dengan grafik kecil dan perbandingan dengan
bulan sebelumnya, 4 kartu kecil, Capaian Pelunasan, Sisa Cicilan per Lampiran,
Komposisi Dana, Tren Bulanan 12 bulan, Cicilan Masuk per Bulan, Sebaran Sisa
per RT, Rincian Saldo Bank, Sisa Cicilan Terbesar, Perlu Perhatian, dan
Penyetor Teratas. Perbaikan kecil dari versi lama: baris K kini menampilkan
Dana PEM (versi lama keliru menampilkan modal) dan baris L = I + J; warna dua
garis tren dibedakan; bila saldo buku belum diisi, kartu Selisih Buku menulis
"belum diisi" (bukan Rp 0).

**Kelompok Usaha** punya dua tab:
- *Kelompok Usaha*: rekap per penyaluran/pengguliran dan rekap per jenis usaha. Export PDF (F4 lanskap) dan Excel.
- *Penerima*: filter pengguliran, jenis usaha, RT, RW, status, dan pencarian. Export PDF daftar sesuai filter, Excel, CSV.

**Rincian penerima** (klik nama di mana saja): ringkasan pinjaman, grafik dan
tabel setoran per bulan (pilih tahun), semua transaksi beserta keterangannya,
catatan bebas, dan **Export PDF** kartu riwayat penerima (F4 potret).
PDF kelompok usaha, daftar penerima, dan kartu penerima langsung diunduh dan
tidak disimpan ke arsip Drive.

**Laporan Bulanan → Export PDF Laporan Lengkap**: satu file berisi sampul dan
surat pengantar (F4 potret, satu halaman per tujuan yang dicentang), lalu
halaman rekap + saldo bank + tanda tangan Plt. Lurah & Ketua LPM, dan satu
halaman per lampiran dengan tanda tangan Ketua & Bendahara (F4 lanskap).
Ukuran huruf tabel otomatis dikecilkan sampai pas satu halaman; lampiran yang
sangat panjang baru dipecah ke halaman berikutnya dengan judul kolom diulang.
PDF disusun di browser lalu otomatis disimpan ke arsip Drive dan tercatat di
Arsip Surat (jenis `LAPORAN_LENGKAP`). Nomor surat bulan itu dipakai ulang.
Nama ketua di halaman laporan diambil dari `NAMA_KETUA_SINGKAT` di tab
Pengaturan (bila kosong memakai `NAMA_KETUA`); tambahkan baris
`NAMA_KETUA_SINGKAT | DODDY R. TOEBE` bila instalasi Anda dibuat dengan versi 1.0.

**Impor riwayat Excel lama** (Admin, menu Akun): pilih banyak file `.xlsx`
sekaligus. Bulan dibaca dari judul (`... BULAN DESEMBER 2026`) atau nama file.
Lampiran dicocokkan dengan nama sheet (`PENY 1`, `PENG 8`, ...) lalu urutan;
penerima dicocokkan dengan nama, lalu nomor urut + modal. Nama yang tidak
cocok ditampilkan agar bisa diperiksa. Impor ulang bulan yang sama mengganti
data bulan itu. Bulan setelah migrasi ditolak (dicatat lewat aplikasi).
Untuk bulan migrasi (Desember 2026), setoran Desember dari Excel ikut dihitung
sebagai "cicilan bulan ini" di laporan dan dashboard.

**Cara memperbarui dari versi 1.0:** ganti isi `Code.gs`, tambah file
`Aset.gs`, simpan, lalu **Deploy → Manage deployments → Edit → New version**.
Ganti `index.html` di hosting. Tidak perlu izin baru dan tidak perlu menjalankan
`setupAwal()` lagi. Tombol lama Generate Surat Pengantar/Laporan (Google Docs)
diganti tombol Export PDF Laporan Lengkap; fungsi lamanya tetap ada di server.

## Versi 1.2: Excel laporan & format impor

**Laporan Bulanan → Ekspor Excel** kini menghasilkan file
`LAPORAN DANA PEM KEL TODE KISAR <BULAN> <TAHUN>.xlsx` dengan tata letak yang
sama dengan file Excel lama:

- Sheet rekap (mis. `DES 2026`): judul, tabel kolom A..K dengan baris kode
  A..J dan F+G / E-H-J, baris TOTAL, blok saldo K..W di kolom E..I (format
  `Rp`), Saldo Buku Bank Sebenarnya, Selisih, lalu tanda tangan: tanggal di
  tengah, **Plt. Lurah** di kiri (nama bergaris bawah + NIP) dan **Ketua LPM**
  di kanan.
- Satu sheet per lampiran (`PENY 1`, `PENG 1`, ...): judul 2 baris, kepala
  kolom bertingkat (ALAMAT RT/RW, JENIS USAHA, MODAL (Rp)), baris nomor 1..12,
  data penerima, baris T O T A L, lalu **PENGELOLA DANA PEM** dengan KETUA dan
  BENDAHARA.
- Rumus seperti file lama (H = F+G, I = E-H-J, saldo L, M, S, W, total
  lampiran dirujuk dari sheet rekap), font Tahoma 11, kertas landscape,
  diatur *fit to 1 page* dan rata tengah. Kertas memakai ukuran yang sama
  dengan file lama (Legal); di Excel pilih F4 saat mencetak bila printer
  punya ukuran itu.

**PDF Laporan Lengkap** memakai penempatan tanda tangan yang sama: blok
saldo di bawah tabel sejajar kolom E..I, tanggal di tengah, Plt. Lurah di
bawah kolom E, Ketua LPM di bawah kolom I. Tanda tangan lampiran sejajar
kolom seperti Excel (PENGELOLA di tengah kolom F..K, KETUA di kolom G,
BENDAHARA di kolom J).

**Format impor.** File hasil Ekspor Excel sama dengan format yang dibaca
menu **Akun → Impor Riwayat**. Tombol **Unduh Format Impor (.xlsx)** di menu
itu membuat file contoh yang sudah berisi semua penerima, ditambah sheet
`PETUNJUK IMPOR`. Contoh siap pakai juga ada di
`format-impor/FORMAT IMPOR - LAPORAN DANA PEM KEL TODE KISAR DESEMBER 2026.xlsx`.
Aturan pembacaan:

| Bagian | Yang dibaca |
|---|---|
| Sheet pertama | rekap bulanan; bulan dari judul `... BULAN <NAMA BULAN> <TAHUN>` (cadangan: nama file) |
| Baris berisi sel `TOTAL` | 7 angka sesudahnya: penerima, dana disalurkan, cicilan s.d. bulan lalu, cicilan bulan ini, cicilan s.d. bulan ini, sisa, pemutihan |
| Baris `DANA PEM`, `SALDO BANK SD ...`, `SALDO BUKU BANK SEBENARNYA` | angka paling kanan di baris itu |
| Sel `Kupang, <tgl> <Bulan> <tahun>` | tanggal laporan |
| Sheet berikutnya | satu per lampiran; nama sheet = Kode lampiran (`PENY 1`...), bila beda dipakai urutan |
| Baris judul kolom lampiran | harus memuat `NAMA PENERIMA`; kolom NO, NAMA PENERIMA, MODAL, CICILAN SD BULAN LALU, CICILAN BULAN INI, CICILAN SD CICILAN BULAN INI, PEMUTIHAN dicari dari judulnya |
| Baris penerima | NO berupa angka dan nama berisi huruf; berhenti di `T O T A L` |
| Sheet bernama `PETUNJUK...` | diabaikan |

Simpan file dari Excel sebelum diimpor supaya hasil rumus ikut tersimpan.

**Cara memperbarui dari versi 1.1:** ganti isi `Code.gs` (Aset.gs dan
DataAwal.gs tidak berubah), simpan, **Deploy → Manage deployments → Edit →
New version**, lalu ganti `index.html` di hosting.

## Tampilan: palet Premium Blue & White + animasi

Seluruh aplikasi memakai palet resmi v2 (Premium Blue & White):
- kanvas biru muda `#EAF2FF` dengan orb cyan/biru dan grid halus;
- kartu kaca putih;
- sidebar navy `#0B1F4B` / `#081430` dengan teks `#A9BAD6`;
- tombol utama bergradien `#1D4ED8` ke `#38BDF8`, tombol lembut `#F4F9FF` ke `#DBEAFE`;
- warna status Lunas, Belum Lunas, Pemutihan, Gagal dan Info sesuai palet;
- seri grafik cyan `#38BDF8` dan biru tua `#1D4ED8`.

Animasi:
- kartu muncul bertahap (fade + naik);
- angka KPI berhitung naik;
- batang grafik tumbuh;
- grafik garis dan donat terbuka dari kiri;
- cincin capaian berputar;
- modal dan notifikasi muncul halus;
- kartu dan baris terangkat saat disorot.

Bila perangkat mengaktifkan "kurangi gerakan", semua animasi dimatikan
otomatis. Perubahan ini hanya ada di `index.html`; Code.gs tidak berubah.

## Versi 1.3: laporan untuk bulan hasil impor Excel

Bulan sebelum migrasi yang sudah diimpor kini muncul di pilihan bulan
**Laporan Bulanan** dengan label "(impor Excel)". Untuk bulan itu tersedia
Ekspor Excel dan Export PDF Laporan Lengkap, dengan format yang sama seperti
bulan biasa. Datanya diambil apa adanya dari file Excel bulan itu, sehingga
transaksi aplikasi tidak ikut dihitung.

- **Rincian penerima** (nomor, nama, RT/RW, jenis usaha, modal, cicilan, pemutihan, KET) disimpan di tab
  `Riwayat_Setoran`, di 7 kolom baru: `No_Urut … Ket`. Nama yang tidak cocok dengan data penerima tetap
  disimpan (ID kosong), jadi laporan bulan itu tetap lengkap.
- **Blok saldo K–W** (Dana PEM, bunga, admin, ATK, pajak, hadiah, setoran NN/lebih, saldo bank) disimpan
  sebagai JSON di kolom baru `Rincian_Saldo` tab `Rekap_Bulanan`.
- **Kolom baru ditambahkan otomatis** di sebelah kanan tab yang sudah ada. Data lama tidak berubah.
- **Impor ulang file lama** yang diimpor dengan versi 1.1/1.2, supaya rincian saldo dan RT/RW/KET ikut
  tersimpan. Sebelum diimpor ulang, laporan bulan itu hanya menampilkan baris K, L, M dan W.
- **Nomor surat.** Untuk bulan impor, aplikasi tidak mengambil nomor surat dari penomoran tahun berjalan.
  Isi nomor surat bulan itu secara manual di kotak "Nomor surat bulan itu". Bila dikosongkan, surat
  memakai `....../LPM/Tode Kisar/<romawi>/<tahun>`.
- **Saldo buku.** Di bulan impor, menyimpan saldo buku hanya mengubah saldo buku dan selisih. Angka
  rekap lain tetap mengikuti Excel.

**Dashboard per bulan:** semua isi dashboard mengikuti bulan yang dipilih di
pojok kanan atas. Itu termasuk kartu KPI dan perbandingannya dengan bulan
sebelumnya, capaian, sisa per lampiran, komposisi, tren 12 bulan yang berakhir
di bulan itu, sebaran RT, rincian saldo, sisa terbesar, perlu perhatian, dan
penyetor teratas. Bulan hasil impor Excel juga bisa dipilih, dan angkanya
diambil dari file bulan itu. Klik nama penerima tetap membuka rincian penerima
lengkap, termasuk riwayat setoran semua bulan.

**Cara memperbarui dari versi 1.2:** ganti isi `Code.gs` dan `index.html`,
lalu buat versi deployment baru. Setelah itu impor ulang file Excel lama
di menu Akun.

## Keamanan

- Sandi disimpan sebagai hash SHA-256 bersalt; 5 kali salah dalam 10 menit → akun dikunci 5 menit.
- Sesi berlaku 6 jam (diperpanjang setiap aktivitas) dan frontend otomatis keluar setelah 30 menit tidak aktif.
- `CONFIG.PDF_PUBLIK = true` membuat PDF bisa dibuka siapa saja yang memegang link
  (agar akun Lurah/Ketua tanpa akses Drive tetap bisa membuka). Ubah ke `false`
  bila PDF hanya boleh dibuka akun Google yang diberi akses ke folder arsip.
- Lupa sandi: di editor jalankan `resetPassword` (ubah argumen di kode atau
  ketik sandi baru langsung di kolom F tab Pengaturan).
- Kolom input tanggal memakai kalender bawaan browser; di HP/laptop berbahasa
  Indonesia formatnya tampil `dd/mm/yyyy`. Semua tabel, dokumen, dan ekspor
  memakai `DD/MM/YYYY`.

## Hak akses (v1.3.1)

Diatur di `apps-script/Code.gs` baris `const ROLE_TULIS = ['ADMIN'];`.

| Peran | Boleh |
|---|---|
| **ADMIN** | semua: input transaksi, pencairan, angsuran, pemutihan, ubah/batal transaksi, data penerima & pengguliran, catatan, saldo buku, impor Excel, nomor surat, arsip PDF |
| **BENDAHARA, KETUA, LURAH, VIEWER** | lihat semua halaman, cari/filter, dan unduh PDF/Excel/CSV, termasuk **PDF Laporan Lengkap** |

- Untuk peran lihat-saja, tombol *Export PDF Laporan Lengkap* memanggil aksi baca
  `dataLaporanLengkap`: PDF hanya diunduh ke perangkat, **tidak** disimpan ke arsip
  Drive dan **tidak** mengambil nomor surat baru (memakai nomor yang sudah
  ditetapkan Admin, atau titik-titik bila belum ada).
- Menu Input Transaksi, tombol Ubah/Batal, form catatan, saldo buku, dan impor
  Excel disembunyikan; server juga menolak aksi tulis dengan pesan
  "Akun Anda (...) hanya dapat melihat data."
- Setelah memperbarui `Code.gs` dan `index.html`: **Deploy > Manage deployments >
  Edit > New version**, lalu semua pengguna keluar dan masuk lagi.
- Ingin Bendahara bisa menulis lagi? Ubah menjadi `['ADMIN', 'BENDAHARA']`.
