/**
 * =============================================================================
 *  LPM KELURAHAN TODE KISAR
 *  Sistem Pengelolaan Dana Pemberdayaan Ekonomi Masyarakat (Dana PEM)
 *  Backend Google Apps Script  -  Code.gs
 * =============================================================================
 *
 *  Pengganti server.ps1 (PowerShell + Excel COM). Data disimpan di Google
 *  Sheets, dokumen dibuat dari template Google Docs lalu disimpan sebagai PDF
 *  di Google Drive.
 *
 *  File proyek Apps Script:
 *    - Code.gs          : file ini (API, logika, PDF)
 *    - DataAwal.gs      : data migrasi dari laporan Desember 2026 (opsional)
 *    - appsscript.json  : manifest (zona waktu Asia/Makassar + izin akses)
 *
 *  Langkah pertama setelah menempel kode: jalankan fungsi  setupAwal()  dari
 *  editor Apps Script (pilih fungsi > Run). Fungsi ini membuat semua tab,
 *  folder Drive, template dokumen, dan akun awal. Lihat PANDUAN.md.
 * =============================================================================
 */

/* ---------------------------------------------------------------------------
 * KONFIGURASI
 * Kosongkan nilai ('') agar dipakai otomatis dari Script Properties yang
 * diisi oleh setupAwal(). Isi manual hanya bila Anda memakai folder/template
 * buatan sendiri.
 * ------------------------------------------------------------------------- */
const CONFIG = {
  SPREADSHEET_ID: '',            // ID Google Sheets database (kosong = spreadsheet tempat script ini terikat)
  FOLDER_ROOT_ID: '',            // Folder utama "LPM Tode Kisar - Dana PEM"
  FOLDER_ARSIP_ID: '',           // Folder arsip PDF (subfolder tahun/bulan dibuat otomatis)
  FOLDER_TEMPLATE_ID: '',        // Folder template Google Docs
  FOLDER_TEMP_ID: '',            // Folder kerja sementara (salinan Docs sebelum jadi PDF)
  LOGO_LPM_FILE_ID: '',          // (opsional) ID file gambar logo LPM di Drive, dipakai saat membuat template
  TEMPLATE: {
    PENCAIRAN: '',               // Berita Acara + Kuitansi Pencairan Modal
    ANGSURAN: '',                // Kuitansi Setoran Angsuran
    BUKTI_KAS: '',               // Bukti Kas Masuk / Keluar
    PEMUTIHAN: '',               // Berita Acara Pemutihan
    SURAT_PENGANTAR: '',         // Surat Pengantar Laporan Bulanan
    LAPORAN_BULANAN: ''          // Laporan Bulanan Dana PEM (rekap + saldo + lampiran)
  },
  PDF_PUBLIK: true,              // true = PDF bisa dibuka siapa saja yang punya link (perlu untuk akun View-Only tanpa akses Drive)
  SIMPAN_DOC_HASIL: false,       // true = salinan Google Docs hasil isi tetap disimpan (selain PDF)
  SESSION_DETIK: 21600,          // masa berlaku sesi login (maks 6 jam, batas CacheService)
  MAKS_GAGAL_LOGIN: 5,           // salah 5x dalam 10 menit -> dikunci 5 menit
  TZ: 'Asia/Makassar'            // WITA (Kupang)
};

const APP_VERSION = '1.6.2';

/* Nama tab Google Sheets */
const SH = {
  PENGATURAN: 'Pengaturan',
  DASHBOARD: 'Dashboard_Ringkasan',
  TRANSAKSI: 'Transaksi_Keuangan',
  PENERIMA: 'Data_Kelompok_Usaha',
  LAMPIRAN: 'Data_Lampiran',
  REKAP: 'Rekap_Bulanan',
  SURAT: 'Log_Surat',
  LOG: 'Log_Aktivitas',
  CATATAN: 'Catatan_Penerima',
  RIWAYAT: 'Riwayat_Setoran'
};

/* Header baris 1 untuk tiap tab (urutan kolom = urutan di sheet) */
const HEADERS = {
  Data_Lampiran: ['ID_Lampiran', 'No', 'Jenis', 'Nama_Tahap', 'Kode', 'Tanggal_Salur', 'Status', 'Keterangan', 'Dibuat_Pada'],
  Data_Kelompok_Usaha: ['ID_Penerima', 'ID_Lampiran', 'No_Urut', 'Nama_Penerima', 'RT', 'RW', 'Jenis_Usaha', 'No_HP',
    'Tanggal_Cair', 'Modal', 'Cicilan_Awal', 'Pemutihan_Awal', 'Total_Cicilan', 'Total_Pemutihan', 'Sisa_Cicilan',
    'Status', 'Keterangan', 'Status_Data', 'Dibuat_Pada', 'Diubah_Pada'],
  Transaksi_Keuangan: ['ID_Transaksi', 'No_Bukti', 'Tanggal', 'Periode', 'Jenis', 'Kategori', 'Arus', 'Nominal',
    'ID_Penerima', 'Nama_Penerima', 'ID_Lampiran', 'Uraian', 'Nomor_Surat', 'Link_PDF', 'Status',
    'Dicatat_Oleh', 'Dicatat_Pada', 'Diubah_Oleh', 'Diubah_Pada'],
  Log_Surat: ['ID_Surat', 'Nomor_Surat', 'Tanggal_Surat', 'Jenis_Dokumen', 'Ref_ID', 'Perihal', 'Nama_Tujuan',
    'Nominal', 'Nama_File', 'Link_PDF', 'ID_File', 'Dibuat_Oleh', 'Dibuat_Pada'],
  Rekap_Bulanan: ['Periode', 'Bulan', 'Tahun', 'Tanggal_Laporan', 'Dana_PEM', 'Total_Modal', 'Cicilan_SD_Bulan_Lalu',
    'Cicilan_Bulan_Ini', 'Total_Cicilan', 'Sisa_Cicilan', 'Pemutihan', 'Saldo_Bank_Hitung', 'Saldo_Buku_Bank',
    'Selisih', 'Nomor_Surat', 'Link_PDF_Surat', 'Link_PDF_Laporan', 'Diperbarui_Oleh', 'Diperbarui_Pada',
    'Rincian_Saldo'],
  Log_Aktivitas: ['Waktu', 'Username', 'Role', 'Aksi', 'Detail', 'Status'],
  Dashboard_Ringkasan: ['Indikator', 'Nilai', 'Keterangan', 'Diperbarui'],
  Catatan_Penerima: ['ID_Catatan', 'ID_Penerima', 'Tanggal', 'Catatan', 'Dicatat_Oleh', 'Dicatat_Pada', 'Status'],
  Riwayat_Setoran: ['Periode', 'ID_Penerima', 'Nama_Penerima', 'ID_Lampiran', 'Cicilan_Bulan_Ini', 'Cicilan_SD_Bulan_Ini', 'Pemutihan',
    'Sumber_File', 'Diimpor_Oleh', 'Diimpor_Pada',
    // v1.3: rincian baris lampiran dari file Excel (untuk membuat ulang laporan bulan impor)
    'No_Urut', 'Modal', 'Cicilan_SD_Bulan_Lalu', 'RT', 'RW', 'Jenis_Usaha', 'Ket']
};

/* Format angka/tanggal per kolom */
const FMT_RP = '"Rp "#,##0';
const FMT_TGL = 'dd/mm/yyyy';
const FMT_WAKTU = 'dd/mm/yyyy hh:mm:ss';
const COL_FORMATS = {
  Data_Lampiran: { Tanggal_Salur: FMT_TGL, Dibuat_Pada: FMT_WAKTU },
  Data_Kelompok_Usaha: { Tanggal_Cair: FMT_TGL, Modal: FMT_RP, Cicilan_Awal: FMT_RP, Pemutihan_Awal: FMT_RP, Total_Cicilan: FMT_RP,
    Total_Pemutihan: FMT_RP, Sisa_Cicilan: FMT_RP, Dibuat_Pada: FMT_WAKTU, Diubah_Pada: FMT_WAKTU, RT: '@', RW: '@', No_HP: '@' },
  Transaksi_Keuangan: { Tanggal: FMT_TGL, Periode: '@', Nominal: FMT_RP, Dicatat_Pada: FMT_WAKTU, Diubah_Pada: FMT_WAKTU },
  Log_Surat: { Tanggal_Surat: FMT_TGL, Nominal: FMT_RP, Dibuat_Pada: FMT_WAKTU },
  Rekap_Bulanan: { Periode: '@', Tanggal_Laporan: FMT_TGL, Dana_PEM: FMT_RP, Total_Modal: FMT_RP, Cicilan_SD_Bulan_Lalu: FMT_RP,
    Cicilan_Bulan_Ini: FMT_RP, Total_Cicilan: FMT_RP, Sisa_Cicilan: FMT_RP, Pemutihan: FMT_RP, Saldo_Bank_Hitung: FMT_RP,
    Saldo_Buku_Bank: FMT_RP, Selisih: FMT_RP, Diperbarui_Pada: FMT_WAKTU },
  Log_Aktivitas: { Waktu: FMT_WAKTU },
  Catatan_Penerima: { Tanggal: FMT_TGL, Dicatat_Pada: FMT_WAKTU },
  Riwayat_Setoran: { Periode: '@', Cicilan_Bulan_Ini: FMT_RP, Cicilan_SD_Bulan_Ini: FMT_RP, Pemutihan: FMT_RP, Diimpor_Pada: FMT_WAKTU,
    Modal: FMT_RP, Cicilan_SD_Bulan_Lalu: FMT_RP, RT: '@', RW: '@' }
};

/* Jenis transaksi & kategori (kode baris laporan lama K..W ada di komentar) */
const JENIS = {
  DANA_MASUK: { label: 'Dana Masuk', arus: 'MASUK' },
  DANA_KELUAR: { label: 'Dana Keluar', arus: 'KELUAR' },
  PENCAIRAN_MODAL: { label: 'Pencairan Modal', arus: 'KELUAR' },
  ANGSURAN: { label: 'Angsuran / Pengembalian', arus: 'MASUK' },
  PEMUTIHAN: { label: 'Pemutihan', arus: 'NON_KAS' }
};
const KATEGORI_MASUK = {
  DANA_PEM: 'Dana PEM (tambahan modal)',        // K
  BUNGA_BANK: 'Bunga Bank',                     // N / Q
  HADIAH_KCU: 'Hadiah KCU',                     // T
  SETORAN_NN: 'Setoran NN',                     // U
  SETORAN_LEBIH: 'Setoran Lebih',               // V
  LAIN_MASUK: 'Penerimaan Lain-lain'
};
const KATEGORI_KELUAR = {
  ADMIN_BANK: 'Biaya Admin Bank',               // O
  ATK: 'ATK',                                   // P
  PAJAK: 'Pajak Bunga (Tax)',                   // R
  BIAYA_LAIN: 'Biaya Lain-lain'
};

const ROLE_TULIS = ['ADMIN']; // hanya Admin yang boleh mengubah data; peran lain: lihat, cari, unduh
const BULAN_ID = ['Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'];
const BULAN_SINGKAT = ['JAN', 'FEB', 'MAR', 'APR', 'MEI', 'JUN', 'JUL', 'AGS', 'SEP', 'OKT', 'NOV', 'DES'];
const HARI_ID = ['Minggu', 'Senin', 'Selasa', 'Rabu', 'Kamis', 'Jumat', 'Sabtu'];

/* Aksi yang mengubah data (wajib lewat doPost + LockService) */
const AKSI_TULIS = {
  simpanDana: true, pencairanModal: true, simpanAngsuran: true, pemutihan: true, ubahTransaksi: true, batalTransaksi: true,
  simpanPenerima: true, hapusPenerima: true, simpanLampiran: true, generatePdf: true, simpanSaldoBuku: true,
  generateSuratPengantar: true, generateLaporanBulanan: true,
  simpanCatatan: true, hapusCatatan: true, imporRiwayat: true, siapkanLaporanLengkap: true, simpanLaporanLengkap: true,
  batalPemutihan: true, aktifkanPenerima: true
};

/* =============================================================================
 *  ENTRY POINT WEB APP
 * ========================================================================== */

/**
 * GET: hanya untuk aksi baca. Contoh:
 *   ?action=ping
 *   ?action=dashboard&token=xxxx
 */
function doGet(e) {
  const p = (e && e.parameter) ? e.parameter : {};
  if (!p.action) {
    return jsonOut_(ok_({ app: 'LPM Tode Kisar - Dana PEM API', versi: APP_VERSION, waktu: fmtWaktu_(new Date()) }, 'API aktif'));
  }
  if (AKSI_TULIS[p.action]) {
    return jsonOut_(err_('Aksi "' + p.action + '" harus dikirim lewat POST.'));
  }
  return jsonOut_(handle_(p.action, p, p.token));
}

/**
 * POST: body berupa JSON string { action, token, data:{...} }.
 * Frontend mengirim Content-Type "text/plain" agar browser TIDAK mengirim
 * preflight OPTIONS (Apps Script tidak bisa menjawab OPTIONS). Respons
 * ContentService otomatis memuat header Access-Control-Allow-Origin: *.
 */
function doPost(e) {
  let req = {};
  try {
    req = JSON.parse((e && e.postData && e.postData.contents) ? e.postData.contents : '{}');
  } catch (ex) {
    return jsonOut_(err_('Format permintaan tidak valid (bukan JSON).'));
  }
  const action = String(req.action || '');
  const data = req.data || {};
  if (!AKSI_TULIS[action]) {
    return jsonOut_(handle_(action, data, req.token));
  }
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) {
    return jsonOut_(err_('Server sedang memproses transaksi lain. Coba lagi beberapa detik lagi.'));
  }
  try {
    return jsonOut_(handle_(action, data, req.token));
  } finally {
    SpreadsheetApp.flush();
    lock.releaseLock();
  }
}

function handle_(action, data, token) {
  try {
    if (action === 'ping') return ok_({ versi: APP_VERSION, waktu: fmtWaktu_(new Date()) }, 'pong');
    if (action === 'login') return apiLogin_(data);

    const sess = getSession_(token);
    if (!sess) return err_('Sesi berakhir atau belum login. Silakan login ulang.', 'AUTH');

    if (AKSI_TULIS[action] && ROLE_TULIS.indexOf(sess.role) < 0) {
      return err_('Akun Anda (' + sess.role + ') hanya dapat melihat data.', 'FORBIDDEN');
    }

    switch (action) {
      case 'me': return ok_(sess);
      case 'logout': return apiLogout_(token);
      case 'gantiPassword': return apiGantiPassword_(sess, data);
      case 'referensi': return ok_(apiReferensi_());
      case 'dashboard': return ok_(apiDashboard_());
      case 'listTransaksi': return ok_(apiListTransaksi_(data));
      case 'listPenerima': return ok_(apiListPenerima_(data));
      case 'detailPenerima': return ok_(apiDetailPenerima_(data));
      case 'listLampiran': return ok_(apiListLampiran_());
      case 'laporanBulanan': return ok_(apiLaporanBulanan_(data));
      case 'listSurat': return ok_(apiListSurat_(data));
      case 'listPeriode': return ok_(listPeriode_(loadModel_()));
      case 'dashboardV4': return ok_(apiDashboardV4_(data));
      case 'aset': return ok_(apiAset_());
      case 'statusImpor': return ok_(apiStatusImpor_());
      case 'riwayatSetoran': return ok_(apiRiwayatSetoran_(data));
      case 'dataLaporanLengkap': return apiSiapkanLaporanLengkap_(sess, data, true); // hanya baca (unduh PDF tanpa arsip)

      case 'simpanDana': return apiSimpanDana_(sess, data);
      case 'pencairanModal': return apiPencairanModal_(sess, data);
      case 'simpanAngsuran': return apiSimpanAngsuran_(sess, data);
      case 'pemutihan': return apiPemutihan_(sess, data);
      case 'ubahTransaksi': return apiUbahTransaksi_(sess, data);
      case 'batalTransaksi': return apiBatalTransaksi_(sess, data);
      case 'simpanPenerima': return apiSimpanPenerima_(sess, data);
      case 'hapusPenerima': return apiHapusPenerima_(sess, data);
      case 'batalPemutihan': return apiBatalPemutihan_(sess, data);
      case 'aktifkanPenerima': return apiAktifkanPenerima_(sess, data);
      case 'simpanLampiran': return apiSimpanLampiran_(sess, data);
      case 'generatePdf': return apiGeneratePdf_(sess, data);
      case 'simpanSaldoBuku': return apiSimpanSaldoBuku_(sess, data);
      case 'generateSuratPengantar': return apiGenerateSuratPengantar_(sess, data);
      case 'generateLaporanBulanan': return apiGenerateLaporanBulanan_(sess, data);
      case 'simpanCatatan': return apiSimpanCatatan_(sess, data);
      case 'hapusCatatan': return apiHapusCatatan_(sess, data);
      case 'imporRiwayat': return apiImporRiwayat_(sess, data);
      case 'siapkanLaporanLengkap': return apiSiapkanLaporanLengkap_(sess, data);
      case 'simpanLaporanLengkap': return apiSimpanLaporanLengkap_(sess, data);
      default: return err_('Aksi tidak dikenal: ' + action);
    }
  } catch (ex) {
    console.error(action, ex && ex.stack ? ex.stack : ex);
    return err_(ex && ex.message ? ex.message : String(ex));
  }
}

/* --------------------------- respons JSON --------------------------------- */
function ok_(data, message) {
  return { status: 'success', message: message || 'OK', data: data === undefined ? null : data };
}
function err_(message, code) {
  return { status: 'error', message: message, code: code || 'ERROR', data: null };
}
function jsonOut_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

/* =============================================================================
 *  KONFIGURASI & AKSES SPREADSHEET
 * ========================================================================== */

function prop_(key) {
  return PropertiesService.getScriptProperties().getProperty(key) || '';
}
function conf_(key) {
  if (key.indexOf('TEMPLATE_') === 0) {
    const k = key.substring(9);
    return (CONFIG.TEMPLATE[k] || prop_(key));
  }
  return CONFIG[key] || prop_(key);
}

let SS_CACHE_ = null;
function ss_() {
  if (SS_CACHE_) return SS_CACHE_;
  const id = conf_('SPREADSHEET_ID');
  SS_CACHE_ = id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActiveSpreadsheet();
  if (!SS_CACHE_) throw new Error('Spreadsheet tidak ditemukan. Isi CONFIG.SPREADSHEET_ID atau jalankan setupAwal() dari script yang terikat ke Google Sheets.');
  return SS_CACHE_;
}
const _kolomDicek = {};
function sheet_(name) {
  const sh = ss_().getSheetByName(name);
  if (sh) {
    if ((name === SH.RIWAYAT || name === SH.REKAP) && !_kolomDicek[name]) { _kolomDicek[name] = true; pastikanKolom_(sh, name); }
    return sh;
  }
  // Tab baru di versi 1.1 dibuat otomatis agar instalasi lama tidak perlu setup ulang.
  if (name === SH.CATATAN || name === SH.RIWAYAT) return buatTab_(ss_(), name);
  throw new Error('Tab "' + name + '" tidak ditemukan. Jalankan setupAwal() terlebih dahulu.');
}

/** Membaca tab berheader menjadi array objek { kolom: nilai, _row: nomorBaris } */
function readTable_(name) {
  const sh = sheet_(name);
  const lastRow = sh.getLastRow();
  const headers = HEADERS[name];
  if (lastRow < 2) return [];
  const values = sh.getRange(2, 1, lastRow - 1, headers.length).getValues();
  const out = [];
  for (let i = 0; i < values.length; i++) {
    const row = values[i];
    if (row.join('') === '') continue;
    const o = { _row: i + 2 };
    for (let c = 0; c < headers.length; c++) o[headers[c]] = row[c];
    out.push(o);
  }
  return out;
}
function objToRow_(name, obj) {
  return HEADERS[name].map(function (h) { return obj[h] === undefined || obj[h] === null ? '' : obj[h]; });
}
function appendObj_(name, obj) {
  const sh = sheet_(name);
  const row = objToRow_(name, obj);
  const r = sh.getLastRow() + 1;
  sh.getRange(r, 1, 1, row.length).setValues([row]);
  obj._row = r;
  return obj;
}
function updateObj_(name, rowNum, obj) {
  const sh = sheet_(name);
  const headers = HEADERS[name];
  const current = sh.getRange(rowNum, 1, 1, headers.length).getValues()[0];
  const row = headers.map(function (h, i) { return obj.hasOwnProperty(h) ? (obj[h] === null ? '' : obj[h]) : current[i]; });
  sh.getRange(rowNum, 1, 1, row.length).setValues([row]);
}

/* ---------------------- tab Pengaturan (kunci-nilai) ---------------------- */
function readSettings_() {
  const sh = sheet_(SH.PENGATURAN);
  const last = sh.getLastRow();
  const map = {};
  if (last < 2) return map;
  sh.getRange(2, 1, last - 1, 2).getValues().forEach(function (r) {
    if (String(r[0]).trim() !== '') map[String(r[0]).trim()] = r[1];
  });
  return map;
}
function setSetting_(key, value, keterangan) {
  const sh = sheet_(SH.PENGATURAN);
  const last = Math.max(sh.getLastRow(), 1);
  const keys = last >= 2 ? sh.getRange(2, 1, last - 1, 1).getValues() : [];
  for (let i = 0; i < keys.length; i++) {
    if (String(keys[i][0]).trim() === key) {
      sh.getRange(i + 2, 2).setValue(value);
      return;
    }
  }
  // cari baris kosong pertama di kolom A
  let r = 2;
  while (r <= last && String(sh.getRange(r, 1).getValue()).trim() !== '') r++;
  sh.getRange(r, 1, 1, 3).setValues([[key, value, keterangan || '']]);
}
function num_(v) {
  if (typeof v === 'number') return isNaN(v) ? 0 : v;
  if (v === null || v === undefined || v === '') return 0;
  const s = String(v).replace(/[^0-9,.\-]/g, '').replace(/\./g, '').replace(',', '.');
  const n = parseFloat(s);
  return isNaN(n) ? 0 : n;
}
function str_(v) { return v === null || v === undefined ? '' : String(v).trim(); }

/* ---------------------- tab Pengaturan (akun pengguna) -------------------- */
/* Kolom E..J: Username | Password | Role | Nama_Lengkap | Status | Login_Terakhir */
const USER_COL = 5;
const USER_HEADERS = ['Username', 'Password', 'Role', 'Nama_Lengkap', 'Status', 'Login_Terakhir'];
function readUsers_() {
  const sh = sheet_(SH.PENGATURAN);
  const last = sh.getLastRow();
  if (last < 2) return [];
  const vals = sh.getRange(2, USER_COL, last - 1, USER_HEADERS.length).getValues();
  const out = [];
  vals.forEach(function (r, i) {
    if (str_(r[0]) === '') return;
    out.push({ _row: i + 2, username: str_(r[0]), password: str_(r[1]), role: str_(r[2]).toUpperCase(), nama: str_(r[3]), status: str_(r[4]).toUpperCase() || 'AKTIF' });
  });
  return out;
}

/* =============================================================================
 *  LOGIN & SESI
 * ========================================================================== */

function hashPassword_(password, salt, iter) {
  let bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + ':' + password, Utilities.Charset.UTF_8);
  for (let i = 1; i < iter; i++) {
    bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, bytes.concat(Utilities.newBlob(salt).getBytes()));
  }
  return bytes.map(function (b) { return ('0' + (b & 0xff).toString(16)).slice(-2); }).join('');
}
function makePasswordRecord_(password) {
  const salt = Utilities.getUuid().replace(/-/g, '').substring(0, 16);
  const iter = 300;
  return 'sha256$' + iter + '$' + salt + '$' + hashPassword_(password, salt, iter);
}
function verifyPassword_(stored, password) {
  if (stored.indexOf('sha256$') === 0) {
    const parts = stored.split('$');
    const iter = parseInt(parts[1], 10) || 300;
    return hashPassword_(password, parts[2], iter) === parts[3];
  }
  // Belum di-hash (sandi awal yang diketik manual di sheet): bandingkan teks biasa.
  return stored !== '' && stored === password;
}

function apiLogin_(data) {
  const username = str_(data.username);
  const password = String(data.password || '');
  if (!username || !password) return err_('Username dan password/PIN wajib diisi.');

  const cache = CacheService.getScriptCache();
  const key = username.toLowerCase();
  if (cache.get('lock_' + key)) return err_('Terlalu banyak percobaan salah. Akun dikunci 5 menit.', 'LOCKED');

  const users = readUsers_();
  const u = users.filter(function (x) { return x.username.toLowerCase() === key; })[0];
  if (!u || u.status !== 'AKTIF' || !verifyPassword_(u.password, password)) {
    const n = parseInt(cache.get('fail_' + key) || '0', 10) + 1;
    cache.put('fail_' + key, String(n), 600);
    if (n >= CONFIG.MAKS_GAGAL_LOGIN) {
      cache.put('lock_' + key, '1', 300);
      cache.remove('fail_' + key);
    }
    logAktivitas_({ username: username, role: '-' }, 'LOGIN', 'Login gagal', 'GAGAL');
    return err_('Username atau password/PIN salah.');
  }
  cache.remove('fail_' + key);

  const sh = sheet_(SH.PENGATURAN);
  // Sandi teks biasa otomatis diubah menjadi hash setelah login pertama berhasil.
  if (u.password.indexOf('sha256$') !== 0) sh.getRange(u._row, USER_COL + 1).setValue(makePasswordRecord_(password));
  sh.getRange(u._row, USER_COL + 5).setValue(new Date()).setNumberFormat(FMT_WAKTU);

  const token = Utilities.getUuid() + Utilities.getUuid().substring(0, 8);
  const sess = { username: u.username, nama: u.nama || u.username, role: u.role, bisaTulis: ROLE_TULIS.indexOf(u.role) >= 0 };
  cache.put('sess_' + token, JSON.stringify(sess), CONFIG.SESSION_DETIK);
  logAktivitas_(sess, 'LOGIN', 'Login berhasil', 'OK');
  return ok_({ token: token, user: sess, expiresIn: CONFIG.SESSION_DETIK }, 'Login berhasil');
}

function getSession_(token) {
  if (!token) return null;
  const cache = CacheService.getScriptCache();
  const raw = cache.get('sess_' + token);
  if (!raw) return null;
  cache.put('sess_' + token, raw, CONFIG.SESSION_DETIK); // perpanjang sesi (sliding)
  return JSON.parse(raw);
}
function apiLogout_(token) {
  CacheService.getScriptCache().remove('sess_' + token);
  return ok_(null, 'Berhasil keluar');
}
function apiGantiPassword_(sess, data) {
  const lama = String(data.passwordLama || '');
  const baru = String(data.passwordBaru || '');
  if (baru.length < 6) return err_('Password/PIN baru minimal 6 karakter.');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const u = readUsers_().filter(function (x) { return x.username === sess.username; })[0];
    if (!u || !verifyPassword_(u.password, lama)) return err_('Password lama salah.');
    sheet_(SH.PENGATURAN).getRange(u._row, USER_COL + 1).setValue(makePasswordRecord_(baru));
    logAktivitas_(sess, 'GANTI_PASSWORD', 'Password diganti', 'OK');
    return ok_(null, 'Password berhasil diganti.');
  } finally {
    lock.releaseLock();
  }
}

function logAktivitas_(sess, aksi, detail, status) {
  try {
    appendObj_(SH.LOG, { Waktu: new Date(), Username: sess.username, Role: sess.role, Aksi: aksi, Detail: detail, Status: status || 'OK' });
  } catch (ex) {
    console.warn('Log gagal: ' + ex);
  }
}

/* =============================================================================
 *  UTILITAS TANGGAL, RUPIAH, TERBILANG
 * ========================================================================== */

function fmtTgl_(d) { return d instanceof Date ? Utilities.formatDate(d, CONFIG.TZ, 'dd/MM/yyyy') : str_(d); }
function fmtISO_(d) { return d instanceof Date ? Utilities.formatDate(d, CONFIG.TZ, 'yyyy-MM-dd') : ''; }
function fmtWaktu_(d) { return d instanceof Date ? Utilities.formatDate(d, CONFIG.TZ, 'dd/MM/yyyy HH:mm:ss') : str_(d); }
function periodeOf_(d) { return Utilities.formatDate(d, CONFIG.TZ, 'yyyy-MM'); }
function tglPanjang_(d) {
  if (!(d instanceof Date)) return str_(d);
  const p = Utilities.formatDate(d, CONFIG.TZ, 'd-M-yyyy').split('-');
  return p[0] + ' ' + BULAN_ID[parseInt(p[1], 10) - 1] + ' ' + p[2];
}
function hariOf_(d) {
  return HARI_ID[parseInt(Utilities.formatDate(d, CONFIG.TZ, 'u'), 10) % 7];
}
/** Menerima "yyyy-mm-dd", "dd/mm/yyyy", atau Date. Hasil: Date pukul 12:00 WITA. */
function parseTgl_(v) {
  if (v instanceof Date && !isNaN(v)) return v;
  const s = str_(v);
  let y, m, d;
  let mt = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (mt) { y = +mt[1]; m = +mt[2]; d = +mt[3]; }
  else {
    mt = s.match(/^(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{4})$/);
    if (mt) { d = +mt[1]; m = +mt[2]; y = +mt[3]; }
  }
  if (!y) throw new Error('Format tanggal tidak valid: "' + s + '". Gunakan DD/MM/YYYY.');
  const dt = Utilities.parseDate(y + '-' + ('0' + m).slice(-2) + '-' + ('0' + d).slice(-2) + ' 12:00:00', CONFIG.TZ, 'yyyy-MM-dd HH:mm:ss');
  if (isNaN(dt) || +Utilities.formatDate(dt, CONFIG.TZ, 'd') !== d) throw new Error('Tanggal tidak valid: ' + s);
  return dt;
}
function periodeRange_(periode) {
  const mt = String(periode).match(/^(\d{4})-(\d{2})$/);
  if (!mt) throw new Error('Periode harus berformat YYYY-MM.');
  const y = +mt[1], m = +mt[2];
  const start = Utilities.parseDate(mt[1] + '-' + mt[2] + '-01 00:00:00', CONFIG.TZ, 'yyyy-MM-dd HH:mm:ss');
  const ny = m === 12 ? y + 1 : y, nm = m === 12 ? 1 : m + 1;
  const end = Utilities.parseDate(ny + '-' + ('0' + nm).slice(-2) + '-01 00:00:00', CONFIG.TZ, 'yyyy-MM-dd HH:mm:ss');
  return { start: start, end: end, tahun: y, bulan: m, label: BULAN_ID[m - 1] + ' ' + y };
}
function periodeTambah_(periode, n) {
  const p = periode.split('-');
  let y = +p[0], m = +p[1] + n;
  while (m > 12) { m -= 12; y++; }
  while (m < 1) { m += 12; y--; }
  return y + '-' + ('0' + m).slice(-2);
}
function rupiah_(n) {
  const v = Math.round(num_(n));
  const s = String(Math.abs(v)).replace(/\B(?=(\d{3})+(?!\d))/g, '.');
  return (v < 0 ? '-Rp ' : 'Rp ') + s;
}
function angka_(n) {
  const v = Math.round(num_(n));
  return (v < 0 ? '-' : '') + String(Math.abs(v)).replace(/\B(?=(\d{3})+(?!\d))/g, '.');
}
function romawi_(n) {
  const map = [[1000, 'M'], [900, 'CM'], [500, 'D'], [400, 'CD'], [100, 'C'], [90, 'XC'], [50, 'L'], [40, 'XL'], [10, 'X'], [9, 'IX'], [5, 'V'], [4, 'IV'], [1, 'I']];
  let out = '';
  map.forEach(function (p) { while (n >= p[0]) { out += p[1]; n -= p[0]; } });
  return out;
}
function terbilang_(n) {
  n = Math.floor(Math.abs(num_(n)));
  const s = ['', 'satu', 'dua', 'tiga', 'empat', 'lima', 'enam', 'tujuh', 'delapan', 'sembilan', 'sepuluh', 'sebelas'];
  function t(x) {
    if (x < 12) return s[x];
    if (x < 20) return t(x - 10) + ' belas';
    if (x < 100) return t(Math.floor(x / 10)) + ' puluh' + (x % 10 ? ' ' + t(x % 10) : '');
    if (x < 200) return 'seratus' + (x - 100 ? ' ' + t(x - 100) : '');
    if (x < 1000) return t(Math.floor(x / 100)) + ' ratus' + (x % 100 ? ' ' + t(x % 100) : '');
    if (x < 2000) return 'seribu' + (x - 1000 ? ' ' + t(x - 1000) : '');
    if (x < 1e6) return t(Math.floor(x / 1000)) + ' ribu' + (x % 1000 ? ' ' + t(x % 1000) : '');
    if (x < 1e9) return t(Math.floor(x / 1e6)) + ' juta' + (x % 1e6 ? ' ' + t(x % 1e6) : '');
    if (x < 1e12) return t(Math.floor(x / 1e9)) + ' miliar' + (x % 1e9 ? ' ' + t(x % 1e9) : '');
    return t(Math.floor(x / 1e12)) + ' triliun' + (x % 1e12 ? ' ' + t(x % 1e12) : '');
  }
  if (n === 0) return 'nol rupiah';
  const r = t(n).replace(/\s+/g, ' ').trim();
  return r.charAt(0).toUpperCase() + r.slice(1) + ' rupiah';
}

/* =============================================================================
 *  MODEL DATA & RUMUS (pengganti Read-ReportData di server.ps1)
 * ========================================================================== */

/** Memuat seluruh data yang dibutuhkan perhitungan dalam satu kali baca. */
function loadModel_() {
  const st = readSettings_();
  const lampiran = readTable_(SH.LAMPIRAN).sort(function (a, b) { return num_(a.No) - num_(b.No); });
  const penerima = readTable_(SH.PENERIMA);
  const trxAll = readTable_(SH.TRANSAKSI);
  const trx = trxAll.filter(function (t) { return str_(t.Status) !== 'BATAL' && t.Tanggal instanceof Date; });
  let migrasi = st.TANGGAL_MIGRASI instanceof Date ? st.TANGGAL_MIGRASI : (str_(st.TANGGAL_MIGRASI) ? parseTgl_(st.TANGGAL_MIGRASI) : null);
  const rekap = readTable_(SH.REKAP);
  return { st: st, lampiran: lampiran, penerima: penerima, trxAll: trxAll, trx: trx, migrasi: migrasi, rekap: rekap };
}

/**
 * Rumus per penerima (sama dengan lampiran Excel lama):
 *   Total_Cicilan   = Cicilan_Awal + Σ angsuran aktif
 *   Total_Pemutihan = Pemutihan_Awal + Σ pemutihan aktif
 *   Sisa_Cicilan    = Modal - Total_Cicilan - Total_Pemutihan        (kolom I rekap: E - H - J)
 *   Status          = PEMUTIHAN bila ada pemutihan, LUNAS bila sisa <= 0, selain itu BELUM LUNAS
 */
function hitungPenerima_(p, trx, batas) {
  let ang = 0, pem = 0, angSebelum = 0, angBulanIni = 0, jmlAngsuran = 0;
  const id = p.ID_Penerima;
  for (let i = 0; i < trx.length; i++) {
    const t = trx[i];
    if (t.ID_Penerima !== id) continue;
    if (batas && batas.end && t.Tanggal >= batas.end) continue;
    if (t.Jenis === 'ANGSURAN') {
      const n = num_(t.Nominal);
      ang += n; jmlAngsuran++;
      if (batas && batas.start && t.Tanggal < batas.start) angSebelum += n;
      else angBulanIni += n;
    } else if (t.Jenis === 'PEMUTIHAN') {
      pem += num_(t.Nominal);
    }
  }
  const modal = num_(p.Modal);
  const totalCicilan = num_(p.Cicilan_Awal) + ang;
  const totalPem = num_(p.Pemutihan_Awal) + pem;
  const sisa = modal - totalCicilan - totalPem;
  let status = 'BELUM LUNAS';
  if (totalPem > 0.5) status = 'PEMUTIHAN';
  else if (sisa <= 0.5) status = 'LUNAS';
  return {
    modal: modal, totalCicilan: totalCicilan, totalPemutihan: totalPem, sisa: sisa, status: status,
    cicilanSdBulanLalu: num_(p.Cicilan_Awal) + angSebelum, cicilanBulanIni: angBulanIni, jumlahAngsuran: jmlAngsuran
  };
}

/** Menulis ulang kolom hitungan di Data_Kelompok_Usaha agar sheet tetap informatif. */
function recomputePenerima_(model) {
  model = model || loadModel_();
  const sh = sheet_(SH.PENERIMA);
  const headers = HEADERS[SH.PENERIMA];
  const n = sh.getLastRow() - 1;
  if (n < 1) return;
  const cols = ['Total_Cicilan', 'Total_Pemutihan', 'Sisa_Cicilan', 'Status'];
  const idxFirst = headers.indexOf(cols[0]);
  const byRow = {};
  model.penerima.forEach(function (p) { byRow[p._row] = p; });
  const out = [];
  for (let r = 2; r <= n + 1; r++) {
    const p = byRow[r];
    if (!p) { out.push(['', '', '', '']); continue; }
    const h = hitungPenerima_(p, model.trx, null);
    const status = str_(p.Status_Data) === 'NONAKTIF' ? 'NONAKTIF' : h.status;
    out.push([h.totalCicilan, h.totalPemutihan, h.sisa, status]);
    p.Total_Cicilan = h.totalCicilan; p.Total_Pemutihan = h.totalPemutihan; p.Sisa_Cicilan = h.sisa; p.Status = status;
  }
  sh.getRange(2, idxFirst + 1, n, cols.length).setValues(out);
}

function penerimaAktifPada_(p, batasEnd) {
  if (str_(p.Status_Data) === 'NONAKTIF') return false;
  if (batasEnd && p.Tanggal_Cair instanceof Date && p.Tanggal_Cair >= batasEnd) return false;
  return true;
}

/** Jumlah transaksi kategori tertentu dalam rentang [dari, sampai). */
function sumKategori_(trx, jenis, kategori, dari, sampai) {
  let s = 0;
  for (let i = 0; i < trx.length; i++) {
    const t = trx[i];
    if (t.Jenis !== jenis || t.Kategori !== kategori) continue;
    if (dari && t.Tanggal < dari) continue;
    if (sampai && t.Tanggal >= sampai) continue;
    s += num_(t.Nominal);
  }
  return s;
}

/**
 * Laporan bulanan lengkap - meniru sheet rekap "DES 2026" + 11 lampiran.
 * Rumus saldo bank (baris K..W):
 *   K Dana PEM                 = DANA_PEM + Σ dana masuk kategori DANA_PEM s.d. akhir bulan
 *   L Total sisa cicilan       = Σ sisa (I) + Σ pemutihan (J)           = E - H
 *   M Sisa dana PEM di bank    = K - L
 *   N Bunga bank s.d. bln lalu = SALDO_AWAL_BUNGA + Σ bunga sebelum bulan ini
 *   O Admin s.d. bulan ini, P ATK s.d. bulan ini, R Pajak s.d. bulan ini (saldo awal + Σ)
 *   Q Bunga bank bulan ini
 *   S Saldo bunga              = N - O - P + Q - R - biaya lain
 *   T Hadiah KCU, U Setoran NN, V Setoran lebih (+ penerimaan lain)   s.d. bulan ini
 *   W Saldo bank s.d. bulan ini = M + S + T + U + V
 *   Selisih                     = W - saldo buku bank sebenarnya
 */
function hitungLaporan_(model, periode) {
  const rg = periodeRange_(periode);
  const st = model.st;
  const trx = model.trx;
  const batas = { start: rg.start, end: rg.end };

  const rekap = [];
  const lampiranDetail = [];
  // Bulan migrasi: setoran bulan itu yang sudah tercatat di Excel (hasil impor riwayat) ikut
  // tampil sebagai "cicilan bulan ini", bukan "s.d. bulan lalu", agar sama dengan laporan Excel.
  const migPer = model.migrasi ? periodeOf_(model.migrasi) : '';
  const geserMigrasi = periode === migPer ? riwayatPeriode_(model, periode) : null;
  const tot = { penerima: 0, modal: 0, cicilanLalu: 0, cicilanIni: 0, cicilanTotal: 0, sisa: 0, pemutihan: 0, lunas: 0, belum: 0, jmlPemutihan: 0 };

  model.lampiran.forEach(function (l) {
    if (l.Tanggal_Salur instanceof Date && l.Tanggal_Salur >= rg.end) return;
    const rows = [];
    const r = { id: l.ID_Lampiran, no: num_(l.No), nama: str_(l.Nama_Tahap), kode: str_(l.Kode), tanggal: fmtTgl_(l.Tanggal_Salur),
      tanggalPanjang: tglPanjang_(l.Tanggal_Salur), penerima: 0, modal: 0, cicilanLalu: 0, cicilanIni: 0, cicilanTotal: 0, sisa: 0, pemutihan: 0 };
    model.penerima
      .filter(function (p) { return p.ID_Lampiran === l.ID_Lampiran && penerimaAktifPada_(p, rg.end); })
      .sort(function (a, b) { return num_(a.No_Urut) - num_(b.No_Urut); })
      .forEach(function (p) {
        const h = hitungPenerima_(p, trx, batas);
        if (geserMigrasi && geserMigrasi[p.ID_Penerima]) {
          const g = Math.min(geserMigrasi[p.ID_Penerima], h.cicilanSdBulanLalu);
          h.cicilanSdBulanLalu -= g; h.cicilanBulanIni += g;
        }
        r.penerima++;
        r.modal += h.modal; r.cicilanLalu += h.cicilanSdBulanLalu; r.cicilanIni += h.cicilanBulanIni;
        r.cicilanTotal += h.totalCicilan; r.pemutihan += h.totalPemutihan; r.sisa += h.sisa;
        if (h.status === 'LUNAS') tot.lunas++; else if (h.status === 'PEMUTIHAN') tot.jmlPemutihan++; else tot.belum++;
        rows.push({ id: p.ID_Penerima, no: num_(p.No_Urut), nama: str_(p.Nama_Penerima), rt: str_(p.RT), rw: str_(p.RW), usaha: str_(p.Jenis_Usaha),
          modal: h.modal, cicilanLalu: h.cicilanSdBulanLalu, cicilanIni: h.cicilanBulanIni, cicilanTotal: h.totalCicilan,
          sisa: h.modal - h.totalCicilan, pemutihan: h.totalPemutihan, sisaBersih: h.sisa,
          ket: h.status === 'LUNAS' ? 'LUNAS' : (h.status === 'PEMUTIHAN' ? (str_(p.Keterangan) || 'PEMUTIHAN') : str_(p.Keterangan)), status: h.status });
      });
    ['penerima', 'modal', 'cicilanLalu', 'cicilanIni', 'cicilanTotal', 'sisa', 'pemutihan'].forEach(function (k) { tot[k] += r[k]; });
    rekap.push(r);
    lampiranDetail.push({ id: l.ID_Lampiran, no: r.no, nama: r.nama, kode: r.kode, tanggalPanjang: r.tanggalPanjang, jenis: str_(l.Jenis), rows: rows, total: r });
  });

  const awal = function (k) { return num_(st[k]); };
  const K = num_(st.DANA_PEM) + sumKategori_(trx, 'DANA_MASUK', 'DANA_PEM', null, rg.end);
  const L = tot.sisa + tot.pemutihan;
  const M = K - L;
  const N = awal('SALDO_AWAL_BUNGA') + sumKategori_(trx, 'DANA_MASUK', 'BUNGA_BANK', null, rg.start);
  const Q = sumKategori_(trx, 'DANA_MASUK', 'BUNGA_BANK', rg.start, rg.end);
  const O = awal('SALDO_AWAL_ADMIN') + sumKategori_(trx, 'DANA_KELUAR', 'ADMIN_BANK', null, rg.end);
  const P = awal('SALDO_AWAL_ATK') + sumKategori_(trx, 'DANA_KELUAR', 'ATK', null, rg.end);
  const R = awal('SALDO_AWAL_PAJAK') + sumKategori_(trx, 'DANA_KELUAR', 'PAJAK', null, rg.end);
  const BL = awal('SALDO_AWAL_BIAYA_LAIN') + sumKategori_(trx, 'DANA_KELUAR', 'BIAYA_LAIN', null, rg.end);
  const S = N - O - P + Q - R - BL;
  const T = awal('SALDO_AWAL_HADIAH') + sumKategori_(trx, 'DANA_MASUK', 'HADIAH_KCU', null, rg.end);
  const U = awal('SALDO_AWAL_SETORAN_NN') + sumKategori_(trx, 'DANA_MASUK', 'SETORAN_NN', null, rg.end);
  const V = awal('SALDO_AWAL_SETORAN_LEBIH') + sumKategori_(trx, 'DANA_MASUK', 'SETORAN_LEBIH', null, rg.end);
  const LM = awal('SALDO_AWAL_LAIN_MASUK') + sumKategori_(trx, 'DANA_MASUK', 'LAIN_MASUK', null, rg.end);
  const W = M + S + T + U + V + LM;

  const bulanLalu = periodeRange_(periodeTambah_(periode, -1)).label.toUpperCase();
  const bulanIni = rg.label.toUpperCase();
  const saldo = [
    { kode: 'K', uraian: 'DANA PEM', rumus: '', nilai: K },
    { kode: 'L', uraian: 'TOTAL SISA CICILAN', rumus: '( I + J )', nilai: L },
    { kode: 'M', uraian: 'SISA DANA PEM DI BANK', rumus: '( K - L )', nilai: M },
    { kode: 'N', uraian: 'BUNGA BANK SD ' + bulanLalu, rumus: '', nilai: N },
    { kode: 'O', uraian: 'ADMIN SD. ' + bulanIni, rumus: '', nilai: O },
    { kode: 'P', uraian: 'ATK SD ' + bulanIni, rumus: '', nilai: P },
    { kode: 'Q', uraian: 'BUNGA BANK ' + bulanIni, rumus: '', nilai: Q },
    { kode: 'R', uraian: 'PAJAK (TAX) SD. ' + bulanIni, rumus: '', nilai: R }
  ];
  if (BL) saldo.push({ kode: 'R2', uraian: 'BIAYA LAIN-LAIN SD. ' + bulanIni, rumus: '', nilai: BL });
  saldo.push({ kode: 'S', uraian: 'SALDO BUNGA BANK ' + bulanIni, rumus: '(N-O-P+Q-R)', nilai: S });
  saldo.push({ kode: 'T', uraian: 'Hadiah KCU', rumus: '', nilai: T });
  saldo.push({ kode: 'U', uraian: 'Setoran NN', rumus: '', nilai: U });
  saldo.push({ kode: 'V', uraian: 'Setoran lebih', rumus: '', nilai: V });
  if (LM) saldo.push({ kode: 'V2', uraian: 'Penerimaan lain-lain', rumus: '', nilai: LM });
  saldo.push({ kode: 'W', uraian: 'SALDO BANK SD ' + bulanIni, rumus: 'M+S+T+U+V', nilai: W });

  const rek = (model.rekap || readTable_(SH.REKAP)).filter(function (x) { return str_(x.Periode) === periode; })[0] || null;
  const saldoBuku = rek && rek.Saldo_Buku_Bank !== '' ? num_(rek.Saldo_Buku_Bank) : null;

  return {
    periode: periode, label: rg.label, judul: 'LAPORAN DANA PEM KELURAHAN TODE KISAR BULAN ' + bulanIni,
    rekap: rekap, total: tot, saldo: saldo, lampiran: lampiranDetail,
    bank: { K: K, L: L, M: M, N: N, O: O, P: P, Q: Q, R: R, biayaLain: BL, S: S, T: T, U: U, V: V, lainMasuk: LM, W: W },
    saldoBuku: saldoBuku, selisih: saldoBuku === null ? null : W - saldoBuku,
    nomorSurat: rek ? str_(rek.Nomor_Surat) : '', linkSurat: rek ? str_(rek.Link_PDF_Surat) : '', linkLaporan: rek ? str_(rek.Link_PDF_Laporan) : '',
    tanggalLaporan: rek && rek.Tanggal_Laporan instanceof Date ? fmtISO_(rek.Tanggal_Laporan) : ''
  };
}

/**
 * Laporan bulan SEBELUM migrasi, disusun dari data impor Excel:
 * baris lampiran dari Riwayat_Setoran, blok saldo K..W dari Rekap_Bulanan.Rincian_Saldo.
 * Bentuk hasilnya sama dengan hitungLaporan_ agar PDF & Excel memakai kode yang sama.
 */
function laporanImpor_(model, periode) {
  const rows = bacaRiwayat_(model).filter(function (r) { return perStr_(r.Periode) === periode; });
  if (!rows.length) return null;
  const rg = periodeRange_(periode);
  const pen = {};
  model.penerima.forEach(function (p) { pen[p.ID_Penerima] = p; });
  const kosong = function (v) { return v === '' || v === null || v === undefined; };
  const rekap = [];
  const lampiranDetail = [];
  const tot = { penerima: 0, modal: 0, cicilanLalu: 0, cicilanIni: 0, cicilanTotal: 0, sisa: 0, pemutihan: 0, lunas: 0, belum: 0, jmlPemutihan: 0 };
  model.lampiran.forEach(function (l) {
    const milik = rows.filter(function (r) { return r.ID_Lampiran === l.ID_Lampiran; });
    if (!milik.length) return;
    const r = { id: l.ID_Lampiran, no: num_(l.No), nama: str_(l.Nama_Tahap), kode: str_(l.Kode), tanggal: fmtTgl_(l.Tanggal_Salur),
      tanggalPanjang: tglPanjang_(l.Tanggal_Salur), penerima: 0, modal: 0, cicilanLalu: 0, cicilanIni: 0, cicilanTotal: 0, sisa: 0, pemutihan: 0 };
    const detail = milik.map(function (x) {
      const p = pen[x.ID_Penerima] || {};
      const modal = kosong(x.Modal) ? num_(p.Modal) : num_(x.Modal);
      const ini = num_(x.Cicilan_Bulan_Ini), sd = num_(x.Cicilan_SD_Bulan_Ini);
      const lalu = kosong(x.Cicilan_SD_Bulan_Lalu) ? sd - ini : num_(x.Cicilan_SD_Bulan_Lalu);
      const pem = num_(x.Pemutihan);
      const bersih = Math.max(0, modal - sd - pem);
      const status = bersih <= 0.5 ? (pem > 0 ? 'PEMUTIHAN' : 'LUNAS') : 'BELUM LUNAS';
      return { id: str_(x.ID_Penerima), no: kosong(x.No_Urut) ? num_(p.No_Urut) : num_(x.No_Urut), nama: str_(x.Nama_Penerima) || str_(p.Nama_Penerima),
        rt: kosong(x.RT) ? str_(p.RT) : str_(x.RT), rw: kosong(x.RW) ? str_(p.RW) : str_(x.RW), usaha: str_(x.Jenis_Usaha) || str_(p.Jenis_Usaha),
        modal: modal, cicilanLalu: lalu, cicilanIni: ini, cicilanTotal: sd, sisa: modal - sd, pemutihan: pem, sisaBersih: bersih,
        ket: kosong(x.Ket) ? (status === 'LUNAS' ? 'LUNAS' : '') : str_(x.Ket), status: status };
    }).sort(function (a, b) { return a.no - b.no; });
    detail.forEach(function (d) {
      r.penerima++; r.modal += d.modal; r.cicilanLalu += d.cicilanLalu; r.cicilanIni += d.cicilanIni; r.cicilanTotal += d.cicilanTotal;
      r.pemutihan += d.pemutihan; r.sisa += d.modal - d.cicilanTotal - d.pemutihan;
      if (d.status === 'LUNAS') tot.lunas++; else if (d.status === 'PEMUTIHAN') tot.jmlPemutihan++; else tot.belum++;
    });
    ['penerima', 'modal', 'cicilanLalu', 'cicilanIni', 'cicilanTotal', 'sisa', 'pemutihan'].forEach(function (k) { tot[k] += r[k]; });
    rekap.push(r);
    lampiranDetail.push({ id: l.ID_Lampiran, no: r.no, nama: r.nama, kode: r.kode, tanggalPanjang: r.tanggalPanjang, jenis: str_(l.Jenis), rows: detail, total: r });
  });

  const rek = readRekapRow_(periode);
  let rinci = null;
  try { rinci = rek && str_(rek.Rincian_Saldo) ? JSON.parse(str_(rek.Rincian_Saldo)) : null; } catch (e) { rinci = null; }
  const bulanIni = rg.label.toUpperCase();
  let saldo;
  if (rinci && Array.isArray(rinci.saldo) && rinci.saldo.length) {
    saldo = rinci.saldo.map(function (x) { return { kode: str_(x.kode), uraian: str_(x.uraian), rumus: str_(x.rumus), nilai: num_(x.nilai) }; });
  } else {
    // impor lama (sebelum v1.3) belum menyimpan rincian: tampilkan baris yang diketahui saja
    const K0 = rek ? num_(rek.Dana_PEM) : 0, L0 = tot.sisa + tot.pemutihan;
    saldo = [{ kode: 'K', uraian: 'DANA PEM', rumus: '', nilai: K0 }, { kode: 'L', uraian: 'TOTAL SISA CICILAN', rumus: '( I + J )', nilai: L0 },
      { kode: 'M', uraian: 'SISA DANA PEM DI BANK', rumus: '( K - L )', nilai: K0 - L0 }];
    if (rek && str_(rek.Saldo_Bank_Hitung) !== '') saldo.push({ kode: 'W', uraian: 'SALDO BANK SD ' + bulanIni, rumus: 'M+S+T+U+V', nilai: num_(rek.Saldo_Bank_Hitung) });
  }
  const nilai = {};
  saldo.forEach(function (x) { nilai[x.kode] = x.nilai; });
  const bank = { K: nilai.K || 0, L: nilai.L || 0, M: nilai.M || 0, N: nilai.N || 0, O: nilai.O || 0, P: nilai.P || 0, Q: nilai.Q || 0, R: nilai.R || 0,
    biayaLain: 0, S: nilai.S || 0, T: nilai.T || 0, U: nilai.U || 0, V: nilai.V || 0, lainMasuk: 0, W: nilai.W !== undefined ? nilai.W : (rek ? num_(rek.Saldo_Bank_Hitung) : 0) };
  const saldoBuku = rek && str_(rek.Saldo_Buku_Bank) !== '' ? num_(rek.Saldo_Buku_Bank) : null;
  return {
    periode: periode, label: rg.label, judul: 'LAPORAN DANA PEM KELURAHAN TODE KISAR BULAN ' + bulanIni,
    rekap: rekap, total: tot, saldo: saldo, lampiran: lampiranDetail, bank: bank,
    saldoBuku: saldoBuku, selisih: saldoBuku === null ? null : bank.W - saldoBuku,
    nomorSurat: rek ? str_(rek.Nomor_Surat) : '', linkSurat: rek ? str_(rek.Link_PDF_Surat) : '', linkLaporan: rek ? str_(rek.Link_PDF_Laporan) : '',
    tanggalLaporan: rek && rek.Tanggal_Laporan instanceof Date ? fmtISO_(rek.Tanggal_Laporan) : '',
    sumber: 'IMPOR', saldoLengkap: !!(rinci && rinci.saldo && rinci.saldo.length),
    sumberFile: str_(rows[0].Sumber_File), tidakCocok: rows.filter(function (r) { return !str_(r.ID_Penerima); }).length
  };
}

function readRekapRow_(periode) {
  const rows = readTable_(SH.REKAP).filter(function (r) { return str_(r.Periode) === periode; });
  return rows[0] || null;
}
function upsertRekap_(periode, patch, sess) {
  const row = readRekapRow_(periode);
  const rg = periodeRange_(periode);
  patch.Periode = periode;
  patch.Bulan = BULAN_ID[rg.bulan - 1];
  patch.Tahun = rg.tahun;
  patch.Diperbarui_Oleh = sess.username;
  patch.Diperbarui_Pada = new Date();
  if (row) updateObj_(SH.REKAP, row._row, patch);
  else appendObj_(SH.REKAP, patch);
}
function snapshotRekap_(lap) {
  return {
    Dana_PEM: lap.bank.K, Total_Modal: lap.total.modal, Cicilan_SD_Bulan_Lalu: lap.total.cicilanLalu, Cicilan_Bulan_Ini: lap.total.cicilanIni,
    Total_Cicilan: lap.total.cicilanTotal, Sisa_Cicilan: lap.total.sisa, Pemutihan: lap.total.pemutihan, Saldo_Bank_Hitung: lap.bank.W,
    Saldo_Buku_Bank: lap.saldoBuku === null ? '' : lap.saldoBuku, Selisih: lap.selisih === null ? '' : lap.selisih
  };
}

function listPeriode_(model) {
  const now = periodeOf_(new Date());
  let mulai = model.migrasi ? periodeOf_(model.migrasi) : now;
  model.trx.forEach(function (t) { const p = periodeOf_(t.Tanggal); if (p < mulai) mulai = p; });
  // Bulan setelah bulan berjalan ikut tampil bila sudah ada transaksi bertanggal di bulan tersebut.
  let akhir = now;
  model.trx.forEach(function (t) { const p = periodeOf_(t.Tanggal); if (p > akhir) akhir = p; });
  const out = [];
  let p = akhir;
  while (p >= mulai && out.length < 240) { out.push({ periode: p, label: periodeRange_(p).label + (p > now ? ' (bulan depan)' : ''), mendatang: p > now }); p = periodeTambah_(p, -1); }
  // Bulan sebelum migrasi yang sudah diimpor dari Excel ikut tampil (laporannya dibuat dari data impor).
  const ada = {};
  out.forEach(function (o) { ada[o.periode] = true; });
  const impor = {};
  try { bacaRiwayat_(model).forEach(function (r) { const q = perStr_(r.Periode); if (q && !ada[q]) impor[q] = true; }); } catch (e) { /* tab belum ada */ }
  Object.keys(impor).sort().reverse().forEach(function (q) { out.push({ periode: q, label: periodeRange_(q).label + ' (impor Excel)', mendatang: false, impor: true }); });
  return out;
}

/* =============================================================================
 *  API BACA
 * ========================================================================== */

function apiReferensi_() {
  const st = readSettings_();
  return {
    jenis: Object.keys(JENIS).map(function (k) { return { kode: k, label: JENIS[k].label, arus: JENIS[k].arus }; }),
    kategoriMasuk: Object.keys(KATEGORI_MASUK).map(function (k) { return { kode: k, label: KATEGORI_MASUK[k] }; }),
    kategoriKeluar: Object.keys(KATEGORI_KELUAR).map(function (k) { return { kode: k, label: KATEGORI_KELUAR[k] }; }),
    lembaga: {
      nama: str_(st.NAMA_LEMBAGA), kelurahan: str_(st.KELURAHAN), ketua: str_(st.NAMA_KETUA), bendahara: str_(st.NAMA_BENDAHARA),
      lurah: str_(st.NAMA_LURAH), tujuanSurat: str_(st.TUJUAN_SURAT_PENGANTAR).split(';').map(str_).filter(String)
    },
    tanggalMigrasi: st.TANGGAL_MIGRASI instanceof Date ? fmtISO_(st.TANGGAL_MIGRASI) : str_(st.TANGGAL_MIGRASI),
    versi: APP_VERSION
  };
}

function apiDashboard_() {
  const model = loadModel_();
  const now = periodeOf_(new Date());
  const lap = hitungLaporan_(model, now);
  const b = lap.bank;
  const totalCicilanMasuk = lap.total.cicilanTotal;
  const danaMasuk = b.K + totalCicilanMasuk + b.N + b.Q + b.T + b.U + b.V + b.lainMasuk;
  const biaya = b.O + b.P + b.R + b.biayaLain;

  // Grafik arus kas 12 bulan terakhir (hanya transaksi kas yang tercatat di aplikasi)
  const periodeList = [];
  let p = periodeTambah_(now, -11);
  for (let i = 0; i < 12; i++) { periodeList.push(p); p = periodeTambah_(p, 1); }
  const arus = periodeList.map(function (per) {
    let masuk = 0, keluar = 0;
    model.trx.forEach(function (t) {
      if (periodeOf_(t.Tanggal) !== per) return;
      if (t.Arus === 'MASUK') masuk += num_(t.Nominal);
      else if (t.Arus === 'KELUAR') keluar += num_(t.Nominal);
    });
    let saldo = null;
    if (!model.migrasi || per >= periodeOf_(model.migrasi)) saldo = hitungLaporan_(model, per).bank.W;
    const rg = periodeRange_(per);
    return { periode: per, label: BULAN_SINGKAT[rg.bulan - 1] + ' ' + String(rg.tahun).slice(-2), masuk: masuk, keluar: keluar, saldo: saldo };
  });

  const terbaru = model.trxAll.slice().sort(function (a, b2) { return (b2.Dicatat_Pada || 0) - (a.Dicatat_Pada || 0); }).slice(0, 8).map(trxOut_);

  const penerimaAktif = model.penerima.filter(function (x) { return str_(x.Status_Data) !== 'NONAKTIF'; });
  return {
    periode: now, label: lap.label,
    kpi: {
      totalDanaMasuk: danaMasuk, totalTersalurkan: lap.total.modal, totalBiaya: biaya, saldoKas: b.W,
      jumlahPenerima: penerimaAktif.length, jumlahLampiran: lap.rekap.length,
      lunas: lap.total.lunas, belumLunas: lap.total.belum, pemutihan: lap.total.jmlPemutihan,
      sisaCicilan: lap.total.sisa, totalPemutihan: lap.total.pemutihan, cicilanBulanIni: lap.total.cicilanIni,
      totalCicilan: totalCicilanMasuk, danaPem: b.K, saldoBunga: b.S,
      saldoBuku: lap.saldoBuku, selisih: lap.selisih,
      persenLunas: lap.total.modal ? (lap.total.cicilanTotal + lap.total.pemutihan) / lap.total.modal : 0
    },
    arusKas: arus,
    rekapLampiran: lap.rekap,
    transaksiTerbaru: terbaru
  };
}

function trxOut_(t) {
  return {
    id: t.ID_Transaksi, noBukti: str_(t.No_Bukti), tanggal: fmtTgl_(t.Tanggal), tanggalISO: fmtISO_(t.Tanggal), periode: str_(t.Periode),
    jenis: str_(t.Jenis), jenisLabel: JENIS[t.Jenis] ? JENIS[t.Jenis].label : str_(t.Jenis),
    kategori: str_(t.Kategori), kategoriLabel: KATEGORI_MASUK[t.Kategori] || KATEGORI_KELUAR[t.Kategori] || str_(t.Kategori),
    arus: str_(t.Arus), nominal: num_(t.Nominal), idPenerima: str_(t.ID_Penerima), namaPenerima: str_(t.Nama_Penerima),
    idLampiran: str_(t.ID_Lampiran), uraian: str_(t.Uraian), nomorSurat: str_(t.Nomor_Surat), linkPdf: str_(t.Link_PDF),
    status: str_(t.Status) || 'AKTIF', dicatatOleh: str_(t.Dicatat_Oleh), dicatatPada: fmtWaktu_(t.Dicatat_Pada)
  };
}

function apiListTransaksi_(f) {
  f = f || {};
  const q = str_(f.q).toLowerCase();
  const bulan = num_(f.bulan), tahun = num_(f.tahun);
  let rows = readTable_(SH.TRANSAKSI).map(trxOut_);
  rows = rows.filter(function (r) {
    if (f.jenis && r.jenis !== f.jenis) return false;
    if (f.status && r.status !== f.status) return false;
    if (f.idPenerima && r.idPenerima !== f.idPenerima) return false;
    if (tahun && r.periode.substring(0, 4) !== String(tahun)) return false;
    if (bulan && +r.periode.substring(5, 7) !== bulan) return false;
    if (q) {
      const hay = [r.noBukti, r.namaPenerima, r.uraian, r.jenisLabel, r.kategoriLabel, r.nomorSurat, r.tanggal].join(' ').toLowerCase();
      if (hay.indexOf(q) < 0) return false;
    }
    return true;
  });
  rows.sort(function (a, b) { return a.tanggalISO === b.tanggalISO ? (b.noBukti > a.noBukti ? 1 : -1) : (b.tanggalISO > a.tanggalISO ? 1 : -1); });
  let masuk = 0, keluar = 0;
  rows.forEach(function (r) { if (r.status === 'BATAL') return; if (r.arus === 'MASUK') masuk += r.nominal; else if (r.arus === 'KELUAR') keluar += r.nominal; });
  return { rows: rows, total: { jumlah: rows.length, masuk: masuk, keluar: keluar, bersih: masuk - keluar } };
}

function penerimaOut_(p, l) {
  return {
    id: p.ID_Penerima, idLampiran: str_(p.ID_Lampiran), lampiran: l ? str_(l.Nama_Tahap) : '', lampiranNo: l ? num_(l.No) : 0,
    no: num_(p.No_Urut), nama: str_(p.Nama_Penerima), rt: str_(p.RT), rw: str_(p.RW), usaha: str_(p.Jenis_Usaha), hp: str_(p.No_HP),
    tanggalCair: fmtTgl_(p.Tanggal_Cair), tanggalCairISO: fmtISO_(p.Tanggal_Cair),
    modal: num_(p.Modal), cicilanAwal: num_(p.Cicilan_Awal), pemutihanAwal: num_(p.Pemutihan_Awal),
    totalCicilan: num_(p.Total_Cicilan), totalPemutihan: num_(p.Total_Pemutihan), sisa: num_(p.Sisa_Cicilan),
    status: str_(p.Status), ket: str_(p.Keterangan), statusData: str_(p.Status_Data) || 'AKTIF'
  };
}

function apiListPenerima_(f) {
  f = f || {};
  const model = loadModel_();
  const lmap = {};
  model.lampiran.forEach(function (l) { lmap[l.ID_Lampiran] = l; });
  const q = str_(f.q).toLowerCase();
  const bulanIni = periodeRange_(periodeOf_(new Date()));
  let rows = model.penerima.map(function (p) {
    const h = hitungPenerima_(p, model.trx, { start: bulanIni.start, end: null });
    const o = penerimaOut_(p, lmap[p.ID_Lampiran]);
    o.totalCicilan = h.totalCicilan; o.totalPemutihan = h.totalPemutihan; o.sisa = h.sisa;
    o.status = o.statusData === 'NONAKTIF' ? 'NONAKTIF' : h.status;
    o.cicilanBulanIni = h.cicilanBulanIni; o.jumlahAngsuran = h.jumlahAngsuran;
    return o;
  });
  rows = rows.filter(function (r) {
    if (!f.semua && r.statusData === 'NONAKTIF') return false;
    if (f.idLampiran && r.idLampiran !== f.idLampiran) return false;
    if (f.status && r.status !== f.status) return false;
    if (q && (r.nama + ' ' + r.usaha + ' RT ' + r.rt + ' ' + r.lampiran).toLowerCase().indexOf(q) < 0) return false;
    return true;
  });
  rows.sort(function (a, b) { return a.lampiranNo - b.lampiranNo || a.no - b.no; });
  const tot = { jumlah: rows.length, modal: 0, totalCicilan: 0, sisa: 0, pemutihan: 0 };
  rows.forEach(function (r) { tot.modal += r.modal; tot.totalCicilan += r.totalCicilan; tot.sisa += r.sisa; tot.pemutihan += r.totalPemutihan; });
  return { rows: rows, total: tot };
}

function apiDetailPenerima_(data) {
  const model = loadModel_();
  const p = model.penerima.filter(function (x) { return x.ID_Penerima === data.id; })[0];
  if (!p) throw new Error('Penerima tidak ditemukan.');
  const l = model.lampiran.filter(function (x) { return x.ID_Lampiran === p.ID_Lampiran; })[0];
  const h = hitungPenerima_(p, model.trx, null);
  const o = penerimaOut_(p, l);
  o.totalCicilan = h.totalCicilan; o.totalPemutihan = h.totalPemutihan; o.sisa = h.sisa; o.status = h.status;
  o.transaksi = model.trxAll.filter(function (t) { return t.ID_Penerima === p.ID_Penerima; })
    .sort(function (a, b) { return a.Tanggal - b.Tanggal; }).map(trxOut_);
  o.riwayatBulanan = riwayatBulananPenerima_(model, p);
  o.catatan = catatanPenerima_(p.ID_Penerima);
  o.lampiranKode = l ? str_(l.Kode) : '';
  o.lampiranTanggal = l ? fmtTgl_(l.Tanggal_Salur) : '';
  o.tanggalMigrasi = model.migrasi ? fmtTgl_(model.migrasi) : '';
  o.persenKembali = o.modal ? (o.totalCicilan + o.totalPemutihan) / o.modal : 0;
  return o;
}

function apiListLampiran_() {
  const model = loadModel_();
  const lap = hitungLaporan_(model, periodeOf_(new Date()));
  const rmap = {};
  lap.rekap.forEach(function (r) { rmap[r.id] = r; });
  return model.lampiran.map(function (l) {
    const r = rmap[l.ID_Lampiran] || {};
    return {
      id: l.ID_Lampiran, no: num_(l.No), jenis: str_(l.Jenis), nama: str_(l.Nama_Tahap), kode: str_(l.Kode),
      tanggal: fmtTgl_(l.Tanggal_Salur), tanggalISO: fmtISO_(l.Tanggal_Salur), status: str_(l.Status) || 'AKTIF', ket: str_(l.Keterangan),
      penerima: r.penerima || 0, modal: r.modal || 0, cicilanTotal: r.cicilanTotal || 0, sisa: r.sisa || 0, pemutihan: r.pemutihan || 0
    };
  });
}

function apiLaporanBulanan_(data) {
  const model = loadModel_();
  const periode = str_(data.periode) || periodeOf_(new Date());
  let lap;
  if (model.migrasi && periode < periodeOf_(model.migrasi)) {
    lap = laporanImpor_(model, periode);
    if (!lap) throw new Error('Periode sebelum tanggal migrasi (' + fmtTgl_(model.migrasi) + ') belum diimpor. Impor file Excel bulan itu di menu Akun > Impor Riwayat.');
  } else {
    lap = hitungLaporan_(model, periode);
  }
  lap.periodeList = listPeriode_(model);
  lap.lembaga = infoLembaga_(model.st);
  const rek = readRekapRow_(periode);
  const tgl = rek && rek.Tanggal_Laporan instanceof Date ? rek.Tanggal_Laporan : new Date();
  lap.tanggalLaporanPanjang = tglPanjang_(tgl);
  lap.sheetRekap = BULAN_SINGKAT[periodeRange_(periode).bulan - 1] + ' ' + periodeRange_(periode).tahun;
  return lap;
}

/** Data lembaga & pejabat penanda tangan (dipakai PDF & Excel laporan). */
function infoLembaga_(st) {
  const ph = placeholderUmum_();
  return {
    nama: ph.nama_lembaga, kelurahan: ph.kelurahan, kecamatan: ph.kecamatan, kota: ph.kota, alamat: ph.alamat_sekretariat, telepon: ph.telepon,
    tempat: ph.tempat_surat, ketua: ph.nama_ketua, bendahara: ph.nama_bendahara, lurah: ph.nama_lurah, jabatanLurah: ph.jabatan_lurah,
    nipLurah: ph.nip_lurah, ketuaSingkat: str_(st.NAMA_KETUA_SINGKAT), jumlahBerkas: str_(st.JUMLAH_BERKAS_SURAT) || '1 (satu) berkas'
  };
}

function apiListSurat_(f) {
  f = f || {};
  const q = str_(f.q).toLowerCase();
  return readTable_(SH.SURAT).map(function (s) {
    return {
      id: str_(s.ID_Surat), nomor: str_(s.Nomor_Surat), tanggal: fmtTgl_(s.Tanggal_Surat), tanggalISO: fmtISO_(s.Tanggal_Surat),
      jenis: str_(s.Jenis_Dokumen), ref: str_(s.Ref_ID), perihal: str_(s.Perihal), tujuan: str_(s.Nama_Tujuan),
      nominal: num_(s.Nominal), file: str_(s.Nama_File), link: str_(s.Link_PDF), oleh: str_(s.Dibuat_Oleh), pada: fmtWaktu_(s.Dibuat_Pada)
    };
  }).filter(function (s) {
    if (f.jenis && s.jenis !== f.jenis) return false;
    if (q && [s.nomor, s.perihal, s.tujuan, s.jenis, s.ref, s.tanggal].join(' ').toLowerCase().indexOf(q) < 0) return false;
    return true;
  }).sort(function (a, b) { return b.pada > a.pada ? 1 : -1; });
}

/* =============================================================================
 *  API TULIS - TRANSAKSI
 * ========================================================================== */

function nextNoBukti_(tanggal) {
  const tahun = Utilities.formatDate(tanggal, CONFIG.TZ, 'yyyy');
  const prefix = 'TRX-' + tahun + '-';
  let max = 0;
  const sh = sheet_(SH.TRANSAKSI);
  const last = sh.getLastRow();
  if (last >= 2) {
    sh.getRange(2, 2, last - 1, 1).getValues().forEach(function (r) {
      const s = String(r[0]);
      if (s.indexOf(prefix) === 0) max = Math.max(max, parseInt(s.substring(prefix.length), 10) || 0);
    });
  }
  return prefix + ('0000' + (max + 1)).slice(-5);
}

function buatTransaksi_(sess, o) {
  const tgl = parseTgl_(o.tanggal);
  const now = new Date();
  const t = {
    ID_Transaksi: Utilities.getUuid(),
    No_Bukti: nextNoBukti_(tgl),
    Tanggal: tgl,
    Periode: periodeOf_(tgl),
    Jenis: o.jenis,
    Kategori: o.kategori || '',
    Arus: JENIS[o.jenis].arus,
    Nominal: Math.round(num_(o.nominal)),
    ID_Penerima: o.idPenerima || '',
    Nama_Penerima: o.namaPenerima || '',
    ID_Lampiran: o.idLampiran || '',
    Uraian: str_(o.uraian),
    Nomor_Surat: '',
    Link_PDF: '',
    Status: 'AKTIF',
    Dicatat_Oleh: sess.username,
    Dicatat_Pada: now,
    Diubah_Oleh: '',
    Diubah_Pada: ''
  };
  appendObj_(SH.TRANSAKSI, t);
  return t;
}

function cekTanggalMigrasi_(tgl) {
  const st = readSettings_();
  const mig = st.TANGGAL_MIGRASI instanceof Date ? st.TANGGAL_MIGRASI : (str_(st.TANGGAL_MIGRASI) ? parseTgl_(st.TANGGAL_MIGRASI) : null);
  if (mig && periodeOf_(parseTgl_(tgl)) < periodeOf_(mig)) {
    throw new Error('Tanggal transaksi tidak boleh sebelum bulan migrasi (' + fmtTgl_(mig) + '). Data sebelum itu sudah termasuk di saldo awal.');
  }
}

function selesaiTulis_(sess, aksi, detail, t, data) {
  const model = loadModel_();
  recomputePenerima_(model);
  refreshDashboardSheet_(model);
  logAktivitas_(sess, aksi, detail, 'OK');
  let pdf = null;
  if (t && data && data.generatePdf) {
    try { pdf = generateDokumenTransaksi_(sess, t.ID_Transaksi); }
    catch (ex) { pdf = { error: 'Transaksi tersimpan, tetapi PDF gagal dibuat: ' + ex.message }; }
  }
  return pdf;
}

/** Dana masuk / dana keluar umum (bunga, admin bank, ATK, pajak, hadiah, dll.) */
function apiSimpanDana_(sess, d) {
  const jenis = d.jenis === 'DANA_KELUAR' ? 'DANA_KELUAR' : 'DANA_MASUK';
  const katList = jenis === 'DANA_MASUK' ? KATEGORI_MASUK : KATEGORI_KELUAR;
  if (!katList[d.kategori]) return err_('Kategori tidak valid untuk ' + JENIS[jenis].label + '.');
  const nominal = Math.round(num_(d.nominal));
  if (nominal <= 0) return err_('Nominal harus lebih dari 0.');
  cekTanggalMigrasi_(d.tanggal);
  const t = buatTransaksi_(sess, { jenis: jenis, kategori: d.kategori, nominal: nominal, tanggal: d.tanggal, uraian: d.uraian || katList[d.kategori] });
  const pdf = selesaiTulis_(sess, jenis, t.No_Bukti + ' ' + katList[d.kategori] + ' ' + rupiah_(nominal), t, d);
  return ok_({ transaksi: trxOut_(t), pdf: pdf }, JENIS[jenis].label + ' ' + rupiah_(nominal) + ' tersimpan (' + t.No_Bukti + ').');
}

/** Pencairan modal ke kelompok usaha/penerima baru pada lampiran (pengguliran/penyaluran) yang masih AKTIF. */
function apiPencairanModal_(sess, d) {
  const nama = str_(d.nama);
  const modal = Math.round(num_(d.modal));
  if (!nama) return err_('Nama penerima/kelompok wajib diisi.');
  if (modal <= 0) return err_('Nominal modal harus lebih dari 0.');
  cekTanggalMigrasi_(d.tanggal);

  const lampiranList = readTable_(SH.LAMPIRAN);
  const l = lampiranList.filter(function (x) { return x.ID_Lampiran === d.idLampiran; })[0];
  if (!l) return err_('Lampiran/pengguliran tidak ditemukan.');
  if (str_(l.Status) !== 'AKTIF') return err_('Lampiran ' + l.Nama_Tahap + ' sudah DITUTUP. Pencairan baru hanya untuk pengguliran yang masih AKTIF (buat pengguliran baru bila perlu).');

  const penerima = readTable_(SH.PENERIMA);
  const dup = penerima.filter(function (p) { return p.ID_Lampiran === l.ID_Lampiran && str_(p.Status_Data) !== 'NONAKTIF' && str_(p.Nama_Penerima).toUpperCase() === nama.toUpperCase(); });
  if (dup.length && !d.paksa) return err_('Nama "' + nama + '" sudah ada di ' + l.Nama_Tahap + '. Centang "Tetap simpan" bila memang penerima berbeda.');

  const noUrut = penerima.filter(function (p) { return p.ID_Lampiran === l.ID_Lampiran; }).reduce(function (m, p) { return Math.max(m, num_(p.No_Urut)); }, 0) + 1;
  const tgl = parseTgl_(d.tanggal);
  const now = new Date();
  const p = {
    ID_Penerima: nextIdPenerima_(penerima), ID_Lampiran: l.ID_Lampiran, No_Urut: noUrut, Nama_Penerima: nama,
    RT: str_(d.rt), RW: str_(d.rw), Jenis_Usaha: str_(d.usaha), No_HP: str_(d.hp), Tanggal_Cair: tgl, Modal: modal,
    Cicilan_Awal: 0, Pemutihan_Awal: 0, Total_Cicilan: 0, Total_Pemutihan: 0, Sisa_Cicilan: modal, Status: 'BELUM LUNAS',
    Keterangan: str_(d.ket), Status_Data: 'AKTIF', Dibuat_Pada: now, Diubah_Pada: now
  };
  appendObj_(SH.PENERIMA, p);
  const t = buatTransaksi_(sess, {
    jenis: 'PENCAIRAN_MODAL', kategori: 'MODAL_USAHA', nominal: modal, tanggal: d.tanggal, idPenerima: p.ID_Penerima,
    namaPenerima: nama, idLampiran: l.ID_Lampiran, uraian: d.uraian || ('Pencairan modal usaha ' + (p.Jenis_Usaha || '') + ' - ' + l.Nama_Tahap).replace(/\s+/g, ' ')
  });
  const pdf = selesaiTulis_(sess, 'PENCAIRAN_MODAL', t.No_Bukti + ' ' + nama + ' ' + rupiah_(modal), t, d);
  return ok_({ transaksi: trxOut_(t), penerima: penerimaOut_(p, l), pdf: pdf }, 'Pencairan modal ' + rupiah_(modal) + ' untuk ' + nama + ' tersimpan.');
}

function nextIdPenerima_(penerima) {
  const max = penerima.reduce(function (m, p) { return Math.max(m, parseInt(String(p.ID_Penerima).replace(/\D/g, ''), 10) || 0); }, 0);
  return 'P-' + ('000' + (max + 1)).slice(-4);
}

/**
 * Setoran angsuran / pengembalian. Menerima beberapa baris sekaligus
 * (seperti form 5 baris setoran di aplikasi lama): data.items = [{idPenerima, nominal}], data.tanggal.
 */
function apiSimpanAngsuran_(sess, d) {
  let items = Array.isArray(d.items) ? d.items : [{ idPenerima: d.idPenerima, nominal: d.nominal, uraian: d.uraian }];
  items = items.filter(function (it) { return it && it.idPenerima && num_(it.nominal) > 0; });
  if (!items.length) return err_('Isi minimal satu penerima dengan nominal setoran.');
  if (items.length > 10) return err_('Maksimal 10 setoran sekali simpan.');
  cekTanggalMigrasi_(d.tanggal);

  const model = loadModel_();
  const pmap = {};
  model.penerima.forEach(function (p) { pmap[p.ID_Penerima] = p; });
  const lampMap = {};
  model.lampiran.forEach(function (l) { lampMap[l.ID_Lampiran] = l; });
  const pakai = {};

  // validasi semua baris dulu (all-or-nothing)
  for (let i = 0; i < items.length; i++) {
    const it = items[i];
    const p = pmap[it.idPenerima];
    if (!p || str_(p.Status_Data) === 'NONAKTIF') return err_('Baris ' + (i + 1) + ': penerima tidak ditemukan/nonaktif.');
    const h = hitungPenerima_(p, model.trx, null);
    const sudah = pakai[it.idPenerima] || 0;
    const n = Math.round(num_(it.nominal));
    if (n > h.sisa - sudah + 0.5) {
      return err_('Baris ' + (i + 1) + ': setoran ' + rupiah_(n) + ' melebihi sisa cicilan ' + p.Nama_Penerima + ' (' + rupiah_(h.sisa - sudah) +
        '). Catat kelebihannya sebagai Dana Masuk kategori "Setoran Lebih".');
    }
    pakai[it.idPenerima] = sudah + n;
  }

  const hasil = [];
  items.forEach(function (it) {
    const p = pmap[it.idPenerima];
    const l = lampMap[p.ID_Lampiran];
    const t = buatTransaksi_(sess, {
      jenis: 'ANGSURAN', kategori: 'ANGSURAN', nominal: it.nominal, tanggal: d.tanggal, idPenerima: p.ID_Penerima,
      namaPenerima: p.Nama_Penerima, idLampiran: p.ID_Lampiran, uraian: it.uraian || d.uraian || ('Setoran angsuran ' + (l ? l.Nama_Tahap : ''))
    });
    hasil.push(t);
  });
  const model2 = loadModel_();
  recomputePenerima_(model2);
  refreshDashboardSheet_(model2);
  logAktivitas_(sess, 'ANGSURAN', hasil.map(function (t) { return t.No_Bukti + ' ' + t.Nama_Penerima + ' ' + rupiah_(t.Nominal); }).join('; '), 'OK');

  const pdfs = [];
  if (d.generatePdf) {
    hasil.forEach(function (t) {
      try { pdfs.push(generateDokumenTransaksi_(sess, t.ID_Transaksi)); }
      catch (ex) { pdfs.push({ error: t.No_Bukti + ': ' + ex.message }); }
    });
  }
  const total = hasil.reduce(function (s, t) { return s + num_(t.Nominal); }, 0);
  return ok_({ transaksi: hasil.map(trxOut_), pdf: pdfs.length === 1 ? pdfs[0] : null, pdfs: pdfs },
    hasil.length + ' setoran angsuran tersimpan, total ' + rupiah_(total) + '.');
}

/** Pemutihan (RIP / penghapusan sisa piutang) - nominal = sisa cicilan saat ini. */
function apiPemutihan_(sess, d) {
  if (sess.role !== 'ADMIN') return err_('Pemutihan hanya dapat ditetapkan oleh Admin.', 'FORBIDDEN');
  cekTanggalMigrasi_(d.tanggal);
  const model = loadModel_();
  const p = model.penerima.filter(function (x) { return x.ID_Penerima === d.idPenerima; })[0];
  if (!p || str_(p.Status_Data) === 'NONAKTIF') return err_('Penerima tidak ditemukan.');
  const h = hitungPenerima_(p, model.trx, null);
  if (h.sisa <= 0.5) return err_(p.Nama_Penerima + ' sudah tidak memiliki sisa cicilan.');
  const ket = str_(d.ket) || 'RIP';
  const t = buatTransaksi_(sess, {
    jenis: 'PEMUTIHAN', kategori: 'PEMUTIHAN', nominal: h.sisa, tanggal: d.tanggal, idPenerima: p.ID_Penerima,
    namaPenerima: p.Nama_Penerima, idLampiran: p.ID_Lampiran, uraian: d.uraian || ('Pemutihan sisa cicilan (' + ket + ')')
  });
  updateObj_(SH.PENERIMA, p._row, { Keterangan: ket, Diubah_Pada: new Date() });
  const pdf = selesaiTulis_(sess, 'PEMUTIHAN', t.No_Bukti + ' ' + p.Nama_Penerima + ' ' + rupiah_(h.sisa), t, d);
  return ok_({ transaksi: trxOut_(t), pdf: pdf }, 'Pemutihan ' + rupiah_(h.sisa) + ' untuk ' + p.Nama_Penerima + ' ditetapkan.');
}

/** Ubah transaksi: tanggal, uraian, nominal, kategori (hanya transaksi AKTIF). */
function apiUbahTransaksi_(sess, d) {
  const rows = readTable_(SH.TRANSAKSI);
  const t = rows.filter(function (x) { return x.ID_Transaksi === d.id; })[0];
  if (!t) return err_('Transaksi tidak ditemukan.');
  if (str_(t.Status) === 'BATAL') return err_('Transaksi yang sudah dibatalkan tidak dapat diubah.');
  if (sess.role !== 'ADMIN' && t.Dicatat_Oleh !== sess.username) return err_('Bendahara hanya dapat mengubah transaksi yang ia catat sendiri.', 'FORBIDDEN');
  if (t.Jenis === 'PEMUTIHAN') return err_('Pemutihan tidak dapat diubah. Batalkan lalu tetapkan ulang.');

  const patch = { Diubah_Oleh: sess.username, Diubah_Pada: new Date() };
  if (d.tanggal) { cekTanggalMigrasi_(d.tanggal); patch.Tanggal = parseTgl_(d.tanggal); patch.Periode = periodeOf_(patch.Tanggal); }
  if (d.uraian !== undefined) patch.Uraian = str_(d.uraian);
  if (d.kategori && (t.Jenis === 'DANA_MASUK' || t.Jenis === 'DANA_KELUAR')) {
    const katList = t.Jenis === 'DANA_MASUK' ? KATEGORI_MASUK : KATEGORI_KELUAR;
    if (!katList[d.kategori]) return err_('Kategori tidak valid.');
    patch.Kategori = d.kategori;
  }
  if (d.nominal !== undefined && d.nominal !== '') {
    const n = Math.round(num_(d.nominal));
    if (n <= 0) return err_('Nominal harus lebih dari 0.');
    if (t.Jenis === 'ANGSURAN') {
      const model = loadModel_();
      const p = model.penerima.filter(function (x) { return x.ID_Penerima === t.ID_Penerima; })[0];
      const h = hitungPenerima_(p, model.trx, null);
      if (n > h.sisa + num_(t.Nominal) + 0.5) return err_('Nominal melebihi sisa cicilan (' + rupiah_(h.sisa + num_(t.Nominal)) + ').');
    }
    if (t.Jenis === 'PENCAIRAN_MODAL') {
      const pr = readTable_(SH.PENERIMA).filter(function (x) { return x.ID_Penerima === t.ID_Penerima; })[0];
      if (pr) updateObj_(SH.PENERIMA, pr._row, { Modal: n, Diubah_Pada: new Date() });
    }
    patch.Nominal = n;
  }
  updateObj_(SH.TRANSAKSI, t._row, patch);
  selesaiTulis_(sess, 'UBAH_TRANSAKSI', t.No_Bukti, null, null);
  const baru = readTable_(SH.TRANSAKSI).filter(function (x) { return x.ID_Transaksi === d.id; })[0];
  return ok_({ transaksi: trxOut_(baru) }, 'Transaksi ' + t.No_Bukti + ' diperbarui. Generate ulang PDF bila isi dokumen berubah.');
}

/** Pembatalan (soft delete) transaksi. Pencairan yang dibatalkan ikut menonaktifkan penerimanya. */
function apiBatalTransaksi_(sess, d) {
  if (sess.role !== 'ADMIN') return err_('Pembatalan transaksi hanya oleh Admin.', 'FORBIDDEN');
  const rows = readTable_(SH.TRANSAKSI);
  const t = rows.filter(function (x) { return x.ID_Transaksi === d.id; })[0];
  if (!t) return err_('Transaksi tidak ditemukan.');
  if (str_(t.Status) === 'BATAL') return err_('Transaksi sudah dibatalkan.');
  if (t.Jenis === 'PENCAIRAN_MODAL') {
    const lain = rows.filter(function (x) { return x.ID_Penerima === t.ID_Penerima && x.ID_Transaksi !== t.ID_Transaksi && str_(x.Status) !== 'BATAL'; });
    if (lain.length) return err_('Penerima ini sudah memiliki ' + lain.length + ' transaksi lain (angsuran/pemutihan). Batalkan transaksi tersebut dulu.');
    const p = readTable_(SH.PENERIMA).filter(function (x) { return x.ID_Penerima === t.ID_Penerima; })[0];
    if (p) updateObj_(SH.PENERIMA, p._row, { Status_Data: 'NONAKTIF', Diubah_Pada: new Date() });
  }
  updateObj_(SH.TRANSAKSI, t._row, {
    Status: 'BATAL', Diubah_Oleh: sess.username, Diubah_Pada: new Date(),
    Uraian: str_(t.Uraian) + (d.alasan ? ' [BATAL: ' + str_(d.alasan) + ']' : ' [BATAL]')
  });
  if (t.Jenis === 'PEMUTIHAN') {
    const p = readTable_(SH.PENERIMA).filter(function (x) { return x.ID_Penerima === t.ID_Penerima; })[0];
    if (p) updateObj_(SH.PENERIMA, p._row, { Keterangan: '', Diubah_Pada: new Date() });
  }
  selesaiTulis_(sess, 'BATAL_TRANSAKSI', t.No_Bukti + (d.alasan ? ' - ' + d.alasan : ''), null, null);
  return ok_(null, 'Transaksi ' + t.No_Bukti + ' dibatalkan.');
}

/* =============================================================================
 *  API TULIS - PENERIMA & LAMPIRAN
 * ========================================================================== */

/**
 * Tambah/ubah data penerima.
 * - Ubah: nama, RT, RW, usaha, HP, keterangan, nomor urut (Admin & Bendahara);
 *         modal, cicilan awal, pemutihan awal (Admin saja).
 * - Tambah (tanpa transaksi pencairan) hanya Admin: untuk memasukkan data lama/hasil migrasi.
 */
function apiSimpanPenerima_(sess, d) {
  const penerima = readTable_(SH.PENERIMA);
  const now = new Date();
  if (d.id) {
    const p = penerima.filter(function (x) { return x.ID_Penerima === d.id; })[0];
    if (!p) return err_('Penerima tidak ditemukan.');
    const patch = { Diubah_Pada: now };
    if (d.nama !== undefined) { if (!str_(d.nama)) return err_('Nama wajib diisi.'); patch.Nama_Penerima = str_(d.nama); }
    ['rt:RT', 'rw:RW', 'usaha:Jenis_Usaha', 'hp:No_HP', 'ket:Keterangan'].forEach(function (m) {
      const a = m.split(':'); if (d[a[0]] !== undefined) patch[a[1]] = str_(d[a[0]]);
    });
    if (d.no !== undefined && num_(d.no) > 0) patch.No_Urut = num_(d.no);
    if (sess.role === 'ADMIN') {
      if (d.modal !== undefined && d.modal !== '') patch.Modal = Math.round(num_(d.modal));
      if (d.cicilanAwal !== undefined && d.cicilanAwal !== '') patch.Cicilan_Awal = Math.round(num_(d.cicilanAwal));
      if (d.pemutihanAwal !== undefined && d.pemutihanAwal !== '') patch.Pemutihan_Awal = Math.round(num_(d.pemutihanAwal));
      if (d.tanggalCair) patch.Tanggal_Cair = parseTgl_(d.tanggalCair);
      if (d.idLampiran) patch.ID_Lampiran = d.idLampiran;
    }
    updateObj_(SH.PENERIMA, p._row, patch);
    if (patch.Modal !== undefined) {
      const tx = readTable_(SH.TRANSAKSI).filter(function (t) { return t.ID_Penerima === p.ID_Penerima && t.Jenis === 'PENCAIRAN_MODAL' && str_(t.Status) !== 'BATAL'; })[0];
      if (tx) updateObj_(SH.TRANSAKSI, tx._row, { Nominal: patch.Modal, Diubah_Oleh: sess.username, Diubah_Pada: now });
    }
    selesaiTulis_(sess, 'UBAH_PENERIMA', p.ID_Penerima + ' ' + (patch.Nama_Penerima || p.Nama_Penerima), null, null);
    return ok_({ id: p.ID_Penerima }, 'Data penerima diperbarui.');
  }

  if (sess.role !== 'ADMIN') return err_('Penerima baru dicatat lewat menu Pencairan Modal. Input data lama hanya oleh Admin.', 'FORBIDDEN');
  if (!str_(d.nama)) return err_('Nama wajib diisi.');
  const l = readTable_(SH.LAMPIRAN).filter(function (x) { return x.ID_Lampiran === d.idLampiran; })[0];
  if (!l) return err_('Lampiran tidak ditemukan.');
  const noUrut = num_(d.no) || (penerima.filter(function (p) { return p.ID_Lampiran === l.ID_Lampiran; }).reduce(function (m, p) { return Math.max(m, num_(p.No_Urut)); }, 0) + 1);
  const p = {
    ID_Penerima: nextIdPenerima_(penerima), ID_Lampiran: l.ID_Lampiran, No_Urut: noUrut, Nama_Penerima: str_(d.nama),
    RT: str_(d.rt), RW: str_(d.rw), Jenis_Usaha: str_(d.usaha), No_HP: str_(d.hp),
    Tanggal_Cair: d.tanggalCair ? parseTgl_(d.tanggalCair) : (l.Tanggal_Salur instanceof Date ? l.Tanggal_Salur : ''),
    Modal: Math.round(num_(d.modal)), Cicilan_Awal: Math.round(num_(d.cicilanAwal)), Pemutihan_Awal: Math.round(num_(d.pemutihanAwal)),
    Total_Cicilan: 0, Total_Pemutihan: 0, Sisa_Cicilan: 0, Status: '', Keterangan: str_(d.ket), Status_Data: 'AKTIF', Dibuat_Pada: now, Diubah_Pada: now
  };
  appendObj_(SH.PENERIMA, p);
  selesaiTulis_(sess, 'TAMBAH_PENERIMA', p.ID_Penerima + ' ' + p.Nama_Penerima + ' (data lama)', null, null);
  return ok_({ id: p.ID_Penerima }, 'Penerima ' + p.Nama_Penerima + ' ditambahkan.');
}

function apiHapusPenerima_(sess, d) {
  if (sess.role !== 'ADMIN') return err_('Hanya Admin yang dapat menonaktifkan penerima.', 'FORBIDDEN');
  const p = readTable_(SH.PENERIMA).filter(function (x) { return x.ID_Penerima === d.id; })[0];
  if (!p) return err_('Penerima tidak ditemukan.');
  const tx = readTable_(SH.TRANSAKSI).filter(function (t) { return t.ID_Penerima === d.id && str_(t.Status) !== 'BATAL'; });
  if (tx.length) return err_('Penerima masih memiliki ' + tx.length + ' transaksi aktif. Batalkan transaksinya dulu (pencairan/angsuran).');
  updateObj_(SH.PENERIMA, p._row, { Status_Data: 'NONAKTIF', Diubah_Pada: new Date() });
  selesaiTulis_(sess, 'NONAKTIF_PENERIMA', p.ID_Penerima + ' ' + p.Nama_Penerima, null, null);
  return ok_(null, p.Nama_Penerima + ' dinonaktifkan (data tetap tersimpan di sheet).');
}

/**
 * Batalkan pemutihan satu penerima (salah tekan / keliru).
 * - Pemutihan yang dicatat di aplikasi: transaksi PEMUTIHAN ditandai BATAL (tidak dihapus).
 * - Pemutihan dari data awal/migrasi (Pemutihan_Awal) hanya dikosongkan bila d.termasukAwal = true;
 *   nilai lama dicatat di log & keterangan agar bisa ditelusuri.
 */
function apiBatalPemutihan_(sess, d) {
  if (sess.role !== 'ADMIN') return err_('Pembatalan pemutihan hanya oleh Admin.', 'FORBIDDEN');
  const alasan = str_(d.alasan);
  if (!alasan) return err_('Isi alasan pembatalan pemutihan.');
  const p = readTable_(SH.PENERIMA).filter(function (x) { return x.ID_Penerima === d.idPenerima; })[0];
  if (!p) return err_('Penerima tidak ditemukan.');
  const trx = readTable_(SH.TRANSAKSI).filter(function (t) { return t.ID_Penerima === p.ID_Penerima && t.Jenis === 'PEMUTIHAN' && str_(t.Status) !== 'BATAL'; });
  const awal = num_(p.Pemutihan_Awal);
  if (!trx.length && !(awal > 0)) return err_(p.Nama_Penerima + ' tidak memiliki pemutihan yang bisa dibatalkan.');
  if (!trx.length && awal > 0 && !d.termasukAwal) return err_('Pemutihan penerima ini berasal dari data awal (migrasi Excel). Centang opsi "termasuk pemutihan data awal" untuk membatalkannya.');
  const now = new Date();
  let total = 0; const bukti = [];
  trx.forEach(function (t) {
    updateObj_(SH.TRANSAKSI, t._row, { Status: 'BATAL', Diubah_Oleh: sess.username, Diubah_Pada: now, Uraian: str_(t.Uraian) + ' [BATAL: ' + alasan + ']' });
    total += num_(t.Nominal); bukti.push(str_(t.No_Bukti));
  });
  const patch = { Keterangan: '', Diubah_Pada: now };
  if (d.termasukAwal && awal > 0) { patch.Pemutihan_Awal = 0; total += awal; bukti.push('pemutihan awal ' + rupiah_(awal)); patch.Keterangan = 'Pemutihan awal ' + rupiah_(awal) + ' dibatalkan: ' + alasan; }
  updateObj_(SH.PENERIMA, p._row, patch);
  selesaiTulis_(sess, 'BATAL_PEMUTIHAN', p.ID_Penerima + ' ' + p.Nama_Penerima + ' ' + rupiah_(total) + ' (' + bukti.join(', ') + ') - ' + alasan, null, null);
  return ok_({ total: total }, 'Pemutihan ' + rupiah_(total) + ' untuk ' + p.Nama_Penerima + ' dibatalkan. Sisa cicilan kembali tercatat.');
}

/**
 * Aktifkan kembali penerima berstatus NONAKTIF. Bila dinonaktifkan karena pembatalan pencairan,
 * transaksi pencairan terakhirnya ikut diaktifkan lagi agar kas & modal tetap konsisten.
 */
function apiAktifkanPenerima_(sess, d) {
  if (sess.role !== 'ADMIN') return err_('Hanya Admin yang dapat mengaktifkan kembali penerima.', 'FORBIDDEN');
  const p = readTable_(SH.PENERIMA).filter(function (x) { return x.ID_Penerima === d.id; })[0];
  if (!p) return err_('Penerima tidak ditemukan.');
  if (str_(p.Status_Data) !== 'NONAKTIF') return err_(p.Nama_Penerima + ' sudah aktif.');
  const now = new Date();
  const cair = readTable_(SH.TRANSAKSI).filter(function (t) { return t.ID_Penerima === p.ID_Penerima && t.Jenis === 'PENCAIRAN_MODAL'; });
  let info = '';
  if (cair.length && !cair.some(function (t) { return str_(t.Status) !== 'BATAL'; })) {
    const t = cair.sort(function (a, b) { return (b.Diubah_Pada || 0) - (a.Diubah_Pada || 0); })[0];
    updateObj_(SH.TRANSAKSI, t._row, { Status: 'AKTIF', Diubah_Oleh: sess.username, Diubah_Pada: now, Uraian: str_(t.Uraian).replace(/\s*\[BATAL[^\]]*\]\s*$/, '') + ' [DIAKTIFKAN KEMBALI]' });
    info = ' Transaksi pencairan ' + t.No_Bukti + ' (' + rupiah_(t.Nominal) + ') ikut diaktifkan kembali.';
  }
  updateObj_(SH.PENERIMA, p._row, { Status_Data: 'AKTIF', Diubah_Pada: now });
  selesaiTulis_(sess, 'AKTIFKAN_PENERIMA', p.ID_Penerima + ' ' + p.Nama_Penerima + (d.alasan ? ' - ' + str_(d.alasan) : '') + info, null, null);
  return ok_(null, p.Nama_Penerima + ' diaktifkan kembali.' + info);
}

/** Tambah pengguliran/penyaluran baru, atau ubah status/keterangan lampiran. */
function apiSimpanLampiran_(sess, d) {
  const list = readTable_(SH.LAMPIRAN);
  if (d.id) {
    const l = list.filter(function (x) { return x.ID_Lampiran === d.id; })[0];
    if (!l) return err_('Lampiran tidak ditemukan.');
    if (sess.role !== 'ADMIN') return err_('Hanya Admin yang dapat mengubah lampiran.', 'FORBIDDEN');
    const patch = {};
    if (d.nama) patch.Nama_Tahap = str_(d.nama);
    if (d.tanggal) patch.Tanggal_Salur = parseTgl_(d.tanggal);
    if (d.status) patch.Status = d.status === 'DITUTUP' ? 'DITUTUP' : 'AKTIF';
    if (d.ket !== undefined) patch.Keterangan = str_(d.ket);
    updateObj_(SH.LAMPIRAN, l._row, patch);
    selesaiTulis_(sess, 'UBAH_LAMPIRAN', l.ID_Lampiran + ' ' + JSON.stringify(patch), null, null);
    return ok_({ id: l.ID_Lampiran }, 'Lampiran diperbarui.');
  }
  const jenis = d.jenis === 'PENYALURAN' ? 'PENYALURAN' : 'PENGGULIRAN';
  const no = list.reduce(function (m, l) { return Math.max(m, num_(l.No)); }, 0) + 1;
  const urutJenis = list.filter(function (l) { return str_(l.Jenis) === jenis; }).length + 1;
  const namaDefault = (jenis === 'PENYALURAN' ? 'Penyaluran ' : 'Pengguliran ') + romawi_(urutJenis);
  const kode = (jenis === 'PENYALURAN' ? 'PENY ' : 'PENG ') + urutJenis;
  // Aturan aplikasi lama: setiap pengguliran sekali jalan, jadi lampiran AKTIF sebelumnya ditutup.
  list.forEach(function (l) { if (str_(l.Status) === 'AKTIF') updateObj_(SH.LAMPIRAN, l._row, { Status: 'DITUTUP' }); });
  const l = {
    ID_Lampiran: 'L' + ('0' + no).slice(-2), No: no, Jenis: jenis, Nama_Tahap: str_(d.nama) || namaDefault, Kode: kode,
    Tanggal_Salur: parseTgl_(d.tanggal), Status: 'AKTIF', Keterangan: str_(d.ket), Dibuat_Pada: new Date()
  };
  appendObj_(SH.LAMPIRAN, l);
  selesaiTulis_(sess, 'TAMBAH_LAMPIRAN', l.ID_Lampiran + ' ' + l.Nama_Tahap, null, null);
  return ok_({ id: l.ID_Lampiran, nama: l.Nama_Tahap }, l.Nama_Tahap + ' dibuat dan siap menerima pencairan.');
}

function apiSimpanSaldoBuku_(sess, d) {
  const periode = str_(d.periode);
  periodeRange_(periode);
  const model = loadModel_();
  const bulanImpor = !!(model.migrasi && periode < periodeOf_(model.migrasi));
  const lap = bulanImpor ? laporanImpor_(model, periode) : hitungLaporan_(model, periode);
  if (!lap) return err_('Bulan ' + periodeRange_(periode).label + ' belum diimpor dari Excel.');
  const saldo = Math.round(num_(d.saldoBuku));
  lap.saldoBuku = saldo;
  lap.selisih = lap.bank.W - saldo;
  // bulan impor: angka rekap tetap dari Excel, hanya saldo buku & selisih yang diperbarui
  const patch = bulanImpor ? { Saldo_Buku_Bank: saldo, Selisih: lap.selisih } : snapshotRekap_(lap);
  if (d.tanggalLaporan) patch.Tanggal_Laporan = parseTgl_(d.tanggalLaporan);
  upsertRekap_(periode, patch, sess);
  refreshDashboardSheet_(model);
  logAktivitas_(sess, 'SALDO_BUKU', periode + ' saldo buku ' + rupiah_(saldo) + ', selisih ' + rupiah_(lap.selisih), 'OK');
  return ok_({ saldoBuku: saldo, selisih: lap.selisih, saldoHitung: lap.bank.W },
    lap.selisih === 0 ? 'Saldo buku cocok dengan perhitungan (selisih Rp 0).' : 'Saldo buku tersimpan. Selisih ' + rupiah_(lap.selisih) + '.');
}

/* =============================================================================
 *  DOKUMEN PDF (Google Docs -> PDF)
 * ========================================================================== */

/** Nomor surat berurutan per tahun. seri: 'SURAT' atau 'KUITANSI'. Dipanggil di dalam lock. */
function nextNomorSurat_(seri, tanggal) {
  const st = readSettings_();
  const tahun = Utilities.formatDate(tanggal, CONFIG.TZ, 'yyyy');
  const bulan = +Utilities.formatDate(tanggal, CONFIG.TZ, 'M');
  const key = 'NOMOR_' + seri + '_TERAKHIR_' + tahun;
  const no = num_(st[key]) + 1;
  setSetting_(key, no, 'Penomoran otomatis ' + seri.toLowerCase() + ' tahun ' + tahun);
  const fmt = str_(st['FORMAT_NOMOR_' + seri]) || (seri === 'SURAT' ? '{no}/LPM/Tode Kisar/{romawi}/{tahun}' : '{no}/KW/LPM-TK/{romawi}/{tahun}');
  return fmt.replace('{no}', seri === 'SURAT' ? String(no) : ('000' + no).slice(-3))
    .replace('{romawi}', romawi_(bulan)).replace('{bulan}', ('0' + bulan).slice(-2)).replace('{tahun}', tahun);
}

function folderArsip_(tanggal, sub) {
  const rootId = conf_('FOLDER_ARSIP_ID');
  if (!rootId) throw new Error('FOLDER_ARSIP_ID belum diisi. Jalankan setupAwal() atau isi CONFIG.');
  const root = DriveApp.getFolderById(rootId);
  const tahun = Utilities.formatDate(tanggal, CONFIG.TZ, 'yyyy');
  const bln = +Utilities.formatDate(tanggal, CONFIG.TZ, 'M');
  const f1 = subFolder_(root, tahun);
  const f2 = subFolder_(f1, ('0' + bln).slice(-2) + ' - ' + BULAN_ID[bln - 1]);
  return sub ? subFolder_(f2, sub) : f2;
}
function subFolder_(parent, name) {
  const it = parent.getFoldersByName(name);
  return it.hasNext() ? it.next() : parent.createFolder(name);
}

function placeholderUmum_() {
  const st = readSettings_();
  const now = new Date();
  return {
    nama_lembaga: str_(st.NAMA_LEMBAGA), kelurahan: str_(st.KELURAHAN), kecamatan: str_(st.KECAMATAN), kota: str_(st.KOTA),
    alamat_sekretariat: str_(st.ALAMAT_SEKRETARIAT), telepon: str_(st.TELEPON),
    nama_ketua: str_(st.NAMA_KETUA), nama_bendahara: str_(st.NAMA_BENDAHARA), nama_sekretaris: str_(st.NAMA_SEKRETARIS),
    nama_lurah: str_(st.NAMA_LURAH), jabatan_lurah: str_(st.JABATAN_LURAH) || 'Lurah', nip_lurah: str_(st.NIP_LURAH),
    tempat_surat: str_(st.TEMPAT_SURAT) || 'Kupang', tanggal_cetak: fmtTgl_(now), waktu_cetak: fmtWaktu_(now)
  };
}

/** Salin template -> ganti placeholder -> PDF -> simpan di arsip -> kembalikan {url,id,nama}. */
function buatPdfDariTemplate_(templateKey, nama, ph, tanggal, sub, afterReplace) {
  const tplId = conf_('TEMPLATE_' + templateKey);
  if (!tplId) throw new Error('Template ' + templateKey + ' belum diatur. Jalankan setupAwal() atau isi CONFIG.TEMPLATE.' + templateKey + '.');
  const tempId = conf_('FOLDER_TEMP_ID');
  const tempFolder = tempId ? DriveApp.getFolderById(tempId) : DriveApp.getRootFolder();
  const copy = DriveApp.getFileById(tplId).makeCopy(nama, tempFolder);
  try {
    const doc = DocumentApp.openById(copy.getId());
    if (afterReplace) afterReplace(doc, ph); // sisip tabel dinamis dulu (memakai placeholder khusus)
    gantiPlaceholder_(doc, ph);
    doc.saveAndClose();
    const blob = copy.getAs(MimeType.PDF).setName(nama + '.pdf');
    const folder = folderArsip_(tanggal, sub);
    const pdf = folder.createFile(blob);
    if (CONFIG.PDF_PUBLIK) {
      try { pdf.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); }
      catch (ex) { console.warn('Gagal set sharing PDF: ' + ex); }
    }
    if (CONFIG.SIMPAN_DOC_HASIL) folder.addFile(copy);
    return { url: pdf.getUrl(), id: pdf.getId(), nama: pdf.getName() };
  } finally {
    if (!CONFIG.SIMPAN_DOC_HASIL) {
      try { copy.setTrashed(true); } catch (ex) { console.warn(ex); }
    }
  }
}

function escRegex_(s) { return s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'); }
function gantiPlaceholder_(doc, ph) {
  const parts = [doc.getBody(), doc.getHeader(), doc.getFooter()];
  try {
    // header/footer halaman pertama yang berbeda
    const fp = doc.getBody().getParent();
    for (let i = 0; i < fp.getNumChildren(); i++) {
      const c = fp.getChild(i);
      const t = c.getType();
      if ((t === DocumentApp.ElementType.HEADER_SECTION || t === DocumentApp.ElementType.FOOTER_SECTION) && parts.indexOf(c) < 0) parts.push(c);
    }
  } catch (ex) { /* abaikan */ }
  parts.forEach(function (sec) {
    if (!sec) return;
    Object.keys(ph).forEach(function (k) {
      const val = String(ph[k] === null || ph[k] === undefined ? '' : ph[k]);
      sec.replaceText('\\{\\{\\s*' + escRegex_(k) + '\\s*\\}\\}', val);
    });
  });
}

/** Data placeholder untuk satu transaksi. */
function placeholderTransaksi_(model, t) {
  const ph = placeholderUmum_();
  const p = model.penerima.filter(function (x) { return x.ID_Penerima === t.ID_Penerima; })[0];
  const l = model.lampiran.filter(function (x) { return x.ID_Lampiran === (t.ID_Lampiran || (p && p.ID_Lampiran)); })[0];
  const nominal = num_(t.Nominal);
  ph.nomor_surat = str_(t.Nomor_Surat);
  ph.no_bukti = str_(t.No_Bukti);
  ph.tanggal = fmtTgl_(t.Tanggal);
  ph.tanggal_panjang = tglPanjang_(t.Tanggal);
  ph.tanggal_cair = fmtTgl_(t.Tanggal);
  ph.tanggal_surat = tglPanjang_(t.Tanggal);
  ph.tempat_tanggal = ph.tempat_surat + ', ' + tglPanjang_(t.Tanggal);
  ph.hari = hariOf_(t.Tanggal);
  ph.bulan_tahun = periodeRange_(periodeOf_(t.Tanggal)).label;
  ph.jenis_transaksi = JENIS[t.Jenis] ? JENIS[t.Jenis].label : str_(t.Jenis);
  ph.kategori = KATEGORI_MASUK[t.Kategori] || KATEGORI_KELUAR[t.Kategori] || str_(t.Kategori);
  ph.arus = t.Arus === 'MASUK' ? 'MASUK' : (t.Arus === 'KELUAR' ? 'KELUAR' : 'NON KAS');
  ph.judul_bukti = t.Arus === 'MASUK' ? 'BUKTI KAS MASUK' : 'BUKTI KAS KELUAR';
  ph.uraian = str_(t.Uraian);
  ph.nominal = rupiah_(nominal);
  ph.nominal_bantuan = rupiah_(nominal);
  ph.nominal_angka = angka_(nominal);
  ph.terbilang = terbilang_(nominal);
  ph.dicatat_oleh = str_(t.Dicatat_Oleh);
  ph.nama_penerima = p ? str_(p.Nama_Penerima) : str_(t.Nama_Penerima);
  ph.nama_kelompok = ph.nama_penerima;
  ph.rt = p ? str_(p.RT) : ''; ph.rw = p ? str_(p.RW) : '';
  ph.jenis_usaha = p ? str_(p.Jenis_Usaha) : ''; ph.no_hp = p ? str_(p.No_HP) : '';
  ph.nama_lampiran = l ? str_(l.Nama_Tahap) : ''; ph.tanggal_salur = l ? tglPanjang_(l.Tanggal_Salur) : '';
  ph.modal = p ? rupiah_(p.Modal) : '';
  ph.keterangan = p ? str_(p.Keterangan) : '';
  if (p) {
    // posisi angsuran saat transaksi ini (tidak termasuk transaksi sesudahnya)
    const sebelum = model.trx.filter(function (x) {
      return x.ID_Penerima === p.ID_Penerima && (x.Tanggal < t.Tanggal || (x.Tanggal.getTime() === t.Tanggal.getTime() && str_(x.No_Bukti) < str_(t.No_Bukti)));
    });
    let angSebelum = 0, pemSebelum = 0, ke = 0;
    sebelum.forEach(function (x) { if (x.Jenis === 'ANGSURAN') { angSebelum += num_(x.Nominal); ke++; } else if (x.Jenis === 'PEMUTIHAN') pemSebelum += num_(x.Nominal); });
    const cicSebelum = num_(p.Cicilan_Awal) + angSebelum;
    const sisaSebelum = num_(p.Modal) - cicSebelum - num_(p.Pemutihan_Awal) - pemSebelum;
    const cicSesudah = cicSebelum + (t.Jenis === 'ANGSURAN' ? nominal : 0);
    const sisaSesudah = sisaSebelum - (t.Jenis === 'ANGSURAN' || t.Jenis === 'PEMUTIHAN' ? nominal : 0);
    ph.cicilan_sebelum = rupiah_(cicSebelum);
    ph.cicilan_total = rupiah_(cicSesudah);
    ph.sisa_sebelum = rupiah_(sisaSebelum);
    ph.sisa_cicilan = rupiah_(sisaSesudah);
    ph.angsuran_ke = t.Jenis === 'ANGSURAN' ? String(ke + 1) : String(ke);
    ph.pemutihan = rupiah_(t.Jenis === 'PEMUTIHAN' ? nominal : num_(p.Pemutihan_Awal) + pemSebelum);
    ph.status_pinjaman = sisaSesudah <= 0.5 ? (t.Jenis === 'PEMUTIHAN' ? 'DIPUTIHKAN' : 'LUNAS') : 'BELUM LUNAS';
  } else {
    ['cicilan_sebelum', 'cicilan_total', 'sisa_sebelum', 'sisa_cicilan', 'pemutihan'].forEach(function (k) { ph[k] = '-'; });
    ph.angsuran_ke = '-'; ph.status_pinjaman = '-';
  }
  return ph;
}

function templateUntukJenis_(jenis) {
  return { PENCAIRAN_MODAL: 'PENCAIRAN', ANGSURAN: 'ANGSURAN', DANA_MASUK: 'BUKTI_KAS', DANA_KELUAR: 'BUKTI_KAS', PEMUTIHAN: 'PEMUTIHAN' }[jenis];
}
function seriNomorUntukJenis_(jenis) {
  return (jenis === 'PENCAIRAN_MODAL' || jenis === 'PEMUTIHAN') ? 'SURAT' : 'KUITANSI';
}
function namaDokumen_(jenis) {
  return {
    PENCAIRAN_MODAL: 'Berita Acara & Kuitansi Pencairan', ANGSURAN: 'Kuitansi Setoran Angsuran',
    DANA_MASUK: 'Bukti Kas Masuk', DANA_KELUAR: 'Bukti Kas Keluar', PEMUTIHAN: 'Berita Acara Pemutihan'
  }[jenis];
}

/** Membuat PDF untuk transaksi; nomor surat dibuat sekali lalu dipakai ulang saat generate ulang. */
function generateDokumenTransaksi_(sess, idTransaksi) {
  const model = loadModel_();
  const t = model.trxAll.filter(function (x) { return x.ID_Transaksi === idTransaksi; })[0];
  if (!t) throw new Error('Transaksi tidak ditemukan.');
  if (str_(t.Status) === 'BATAL') throw new Error('Transaksi BATAL tidak dibuatkan dokumen.');
  if (!str_(t.Nomor_Surat)) {
    t.Nomor_Surat = nextNomorSurat_(seriNomorUntukJenis_(t.Jenis), t.Tanggal);
    updateObj_(SH.TRANSAKSI, t._row, { Nomor_Surat: t.Nomor_Surat });
  }
  const ph = placeholderTransaksi_(model, t);
  const namaDok = namaDokumen_(t.Jenis);
  const namaFile = namaDok + ' - ' + t.No_Bukti + (ph.nama_penerima ? ' - ' + ph.nama_penerima : '');
  const pdf = buatPdfDariTemplate_(templateUntukJenis_(t.Jenis), namaFile, ph, t.Tanggal, 'Transaksi');
  updateObj_(SH.TRANSAKSI, t._row, { Link_PDF: pdf.url });
  appendObj_(SH.SURAT, {
    ID_Surat: Utilities.getUuid(), Nomor_Surat: t.Nomor_Surat, Tanggal_Surat: t.Tanggal, Jenis_Dokumen: templateUntukJenis_(t.Jenis),
    Ref_ID: t.No_Bukti, Perihal: namaDok + (ph.uraian ? ' - ' + ph.uraian : ''), Nama_Tujuan: ph.nama_penerima, Nominal: num_(t.Nominal),
    Nama_File: pdf.nama, Link_PDF: pdf.url, ID_File: pdf.id, Dibuat_Oleh: sess.username, Dibuat_Pada: new Date()
  });
  logAktivitas_(sess, 'GENERATE_PDF', t.No_Bukti + ' -> ' + pdf.nama, 'OK');
  return { url: pdf.url, nama: pdf.nama, nomorSurat: t.Nomor_Surat };
}

function apiGeneratePdf_(sess, d) {
  const pdf = generateDokumenTransaksi_(sess, d.id);
  return ok_(pdf, 'PDF berhasil dibuat: ' + pdf.nama);
}

/** Surat pengantar laporan bulanan: satu PDF berisi satu halaman per tujuan surat. */
function apiGenerateSuratPengantar_(sess, d) {
  const periode = str_(d.periode);
  const rg = periodeRange_(periode);
  const st = readSettings_();
  const tujuan = (Array.isArray(d.tujuan) && d.tujuan.length ? d.tujuan : str_(st.TUJUAN_SURAT_PENGANTAR).split(';')).map(str_).filter(String);
  if (!tujuan.length) return err_('Daftar tujuan surat kosong. Isi TUJUAN_SURAT_PENGANTAR di tab Pengaturan (pisahkan dengan ;).');
  const tglSurat = d.tanggal ? parseTgl_(d.tanggal) : new Date();
  const rek = readRekapRow_(periode);
  let nomor = rek && str_(rek.Nomor_Surat) && !d.nomorBaru ? str_(rek.Nomor_Surat) : nextNomorSurat_('SURAT', tglSurat);

  const ph = placeholderUmum_();
  ph.nomor_surat = nomor;
  ph.tanggal_surat = tglPanjang_(tglSurat);
  ph.tanggal = fmtTgl_(tglSurat);
  ph.tempat_tanggal = ph.tempat_surat + ', ' + tglPanjang_(tglSurat);
  ph.bulan_laporan = rg.label;
  ph.BULAN_LAPORAN = rg.label.toUpperCase();
  ph.jumlah_lampiran = str_(d.jumlahLampiran) || '1 (satu) berkas';
  ph.perihal = 'Laporan Bulanan Dana Pemberdayaan Ekonomi Masyarakat Kelurahan Tode Kisar, Keadaan Bulan ' + rg.label;

  const namaFile = 'Surat Pengantar Laporan Bulan ' + rg.label;
  const pdf = buatPdfDariTemplate_('SURAT_PENGANTAR', namaFile, ph, rg.start, 'Laporan', function (doc) {
    gandakanPerTujuan_(doc, tujuan);
  });
  const model = loadModel_();
  const lap = hitungLaporan_(model, periode);
  const patch = snapshotRekap_(lap);
  patch.Nomor_Surat = nomor; patch.Link_PDF_Surat = pdf.url; patch.Tanggal_Laporan = tglSurat;
  upsertRekap_(periode, patch, sess);
  appendObj_(SH.SURAT, {
    ID_Surat: Utilities.getUuid(), Nomor_Surat: nomor, Tanggal_Surat: tglSurat, Jenis_Dokumen: 'SURAT_PENGANTAR', Ref_ID: periode,
    Perihal: ph.perihal, Nama_Tujuan: tujuan.join('; '), Nominal: '', Nama_File: pdf.nama, Link_PDF: pdf.url, ID_File: pdf.id,
    Dibuat_Oleh: sess.username, Dibuat_Pada: new Date()
  });
  logAktivitas_(sess, 'SURAT_PENGANTAR', periode + ' ' + nomor, 'OK');
  return ok_({ url: pdf.url, nama: pdf.nama, nomorSurat: nomor }, 'Surat pengantar ' + nomor + ' dibuat (' + tujuan.length + ' tujuan).');
}

/** Menggandakan isi body untuk setiap tujuan surat; {{tujuan}} diisi per halaman. */
function gandakanPerTujuan_(doc, tujuan) {
  const body = doc.getBody();
  const T = DocumentApp.ElementType;
  const n = body.getNumChildren();
  const asli = [];
  for (let i = 0; i < n; i++) asli.push(body.getChild(i).copy());
  // halaman pertama
  for (let i = 0; i < n; i++) gantiTujuan_(body.getChild(i), tujuan[0]);
  for (let k = 1; k < tujuan.length; k++) {
    body.appendPageBreak();
    asli.forEach(function (el) {
      const c = el.copy();
      let baru = null;
      const tipe = c.getType();
      if (tipe === T.PARAGRAPH) baru = body.appendParagraph(c.asParagraph());
      else if (tipe === T.TABLE) baru = body.appendTable(c.asTable());
      else if (tipe === T.LIST_ITEM) baru = body.appendListItem(c.asListItem());
      else if (tipe === T.HORIZONTAL_RULE) baru = body.appendHorizontalRule();
      if (baru) gantiTujuan_(baru, tujuan[k]);
    });
  }
}
function gantiTujuan_(el, teks) {
  if (el && typeof el.replaceText === 'function') el.replaceText('\\{\\{\\s*tujuan\\s*\\}\\}', teks);
}

/** Laporan bulanan lengkap (rekap + saldo bank + tabel tiap lampiran) dalam satu PDF. */
function apiGenerateLaporanBulanan_(sess, d) {
  const periode = str_(d.periode);
  const rg = periodeRange_(periode);
  const model = loadModel_();
  if (model.migrasi && periode < periodeOf_(model.migrasi)) return err_('Periode sebelum migrasi tidak tersedia.');
  const lap = hitungLaporan_(model, periode);
  const rek = readRekapRow_(periode);
  const tglLap = d.tanggal ? parseTgl_(d.tanggal) : (rek && rek.Tanggal_Laporan instanceof Date ? rek.Tanggal_Laporan : new Date());

  const ph = placeholderUmum_();
  ph.judul_laporan = lap.judul;
  ph.bulan_laporan = rg.label;
  ph.BULAN_LAPORAN = rg.label.toUpperCase();
  ph.tanggal_laporan = tglPanjang_(tglLap);
  ph.tempat_tanggal = ph.tempat_surat + ', ' + tglPanjang_(tglLap);
  ph.nomor_surat = rek ? str_(rek.Nomor_Surat) : '';
  ph.saldo_bank = rupiah_(lap.bank.W);
  ph.saldo_buku = lap.saldoBuku === null ? '-' : rupiah_(lap.saldoBuku);
  ph.selisih = lap.selisih === null ? '-' : rupiah_(lap.selisih);
  ph.total_modal = rupiah_(lap.total.modal);
  ph.total_sisa = rupiah_(lap.total.sisa);
  ph.jumlah_penerima = String(lap.total.penerima);

  const namaFile = 'Laporan Dana PEM Kel Tode Kisar ' + rg.label;
  const pdf = buatPdfDariTemplate_('LAPORAN_BULANAN', namaFile, ph, rg.start, 'Laporan', function (doc) {
    isiTabelLaporan_(doc, lap, ph);
  });
  const patch = snapshotRekap_(lap);
  patch.Link_PDF_Laporan = pdf.url;
  patch.Tanggal_Laporan = tglLap;
  upsertRekap_(periode, patch, sess);
  appendObj_(SH.SURAT, {
    ID_Surat: Utilities.getUuid(), Nomor_Surat: ph.nomor_surat, Tanggal_Surat: tglLap, Jenis_Dokumen: 'LAPORAN_BULANAN', Ref_ID: periode,
    Perihal: lap.judul, Nama_Tujuan: '', Nominal: lap.bank.W, Nama_File: pdf.nama, Link_PDF: pdf.url, ID_File: pdf.id,
    Dibuat_Oleh: sess.username, Dibuat_Pada: new Date()
  });
  logAktivitas_(sess, 'LAPORAN_BULANAN', periode + ' -> ' + pdf.nama, 'OK');
  return ok_({ url: pdf.url, nama: pdf.nama }, 'Laporan bulanan ' + rg.label + ' berhasil dibuat.');
}

/* ------------------- penyisipan tabel dinamis di Google Docs -------------- */

function cariParagrafPlaceholder_(body, nama) {
  const f = body.findText('\\{\\{\\s*' + nama + '\\s*\\}\\}');
  if (!f) return null;
  let el = f.getElement();
  while (el && el.getParent() && el.getParent().getType() !== DocumentApp.ElementType.BODY_SECTION) el = el.getParent();
  return el;
}

function styleTabel_(table, opt) {
  opt = opt || {};
  const fs = opt.fontSize || 8;
  table.setBorderWidth(0.5).setBorderColor('#555555');
  for (let r = 0; r < table.getNumRows(); r++) {
    const row = table.getRow(r);
    const header = r < (opt.headerRows || 1);
    const total = opt.totalRow && r === table.getNumRows() - 1;
    for (let c = 0; c < row.getNumCells(); c++) {
      const cell = row.getCell(c);
      cell.setPaddingTop(1).setPaddingBottom(1).setPaddingLeft(3).setPaddingRight(3);
      if (header) cell.setBackgroundColor(opt.headerBg || '#D9E2F3');
      if (total) cell.setBackgroundColor('#F2F2F2');
      for (let k = 0; k < cell.getNumChildren(); k++) {
        const ch = cell.getChild(k);
        if (ch.getType() !== DocumentApp.ElementType.PARAGRAPH) continue;
        const par = ch.asParagraph();
        par.setSpacingBefore(0).setSpacingAfter(0).setLineSpacing(1);
        const txt = par.editAsText();
        if (txt.getText().length) {
          txt.setFontSize(fs).setFontFamily('Arial').setBold(!!(header || total));
        }
        if (header) par.setAlignment(DocumentApp.HorizontalAlignment.CENTER);
        else if (opt.rightCols && opt.rightCols.indexOf(c) >= 0) par.setAlignment(DocumentApp.HorizontalAlignment.RIGHT);
        else if (opt.centerCols && opt.centerCols.indexOf(c) >= 0) par.setAlignment(DocumentApp.HorizontalAlignment.CENTER);
      }
    }
  }
  if (opt.widths) opt.widths.forEach(function (w, i) { if (w) table.setColumnWidth(i, w); });
  return table;
}

function isiTabelLaporan_(doc, lap, ph) {
  const body = doc.getBody();

  // 1) Tabel rekap (A..K)
  let par = cariParagrafPlaceholder_(body, 'tabel_rekap');
  if (par) {
    const idx = body.getChildIndex(par);
    const data = [['No', 'Penyaluran', 'Tanggal', 'Jumlah Penerima', 'Jumlah dana disalurkan', 'Cicilan sd bulan lalu', 'Cicilan bulan ini',
      'Cicilan sd Cicilan bulan ini', 'Sisa cicilan', 'Pemutihan', 'KET'],
    ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H = F+G', 'I = E-H-J', 'J', 'K']];
    lap.rekap.forEach(function (r, i) {
      data.push([String(i + 1), r.nama, r.tanggalPanjang, String(r.penerima), angka_(r.modal), angka_(r.cicilanLalu), angka_(r.cicilanIni),
        angka_(r.cicilanTotal), angka_(r.sisa), angka_(r.pemutihan), '']);
    });
    const t = lap.total;
    data.push(['', '', 'TOTAL', String(t.penerima), angka_(t.modal), angka_(t.cicilanLalu), angka_(t.cicilanIni), angka_(t.cicilanTotal),
      angka_(t.sisa), angka_(t.pemutihan), '']);
    const tbl = body.insertTable(idx, data);
    styleTabel_(tbl, { headerRows: 2, totalRow: true, rightCols: [4, 5, 6, 7, 8, 9], centerCols: [0, 3], fontSize: 8,
      widths: [22, 80, 70, 45, 72, 72, 62, 72, 66, 62, 35] });
    hapusParagraf_(body, par);
  }

  // 2) Tabel saldo bank (K..W)
  par = cariParagrafPlaceholder_(body, 'tabel_saldo');
  if (par) {
    const idx = body.getChildIndex(par);
    const data = lap.saldo.map(function (s) { return [s.kode.replace(/\d$/, ''), s.uraian, s.rumus, angka_(s.nilai)]; });
    data.push(['', 'SALDO BUKU BANK SEBENARNYA', '', lap.saldoBuku === null ? '-' : angka_(lap.saldoBuku)]);
    data.push(['', 'SELISIH KURANG/LEBIH', '', lap.selisih === null ? '-' : angka_(lap.selisih)]);
    const tbl = body.insertTable(idx, data);
    styleTabel_(tbl, { headerRows: 0, rightCols: [3], centerCols: [0, 2], fontSize: 9, widths: [24, 260, 80, 110] });
    for (let r = 0; r < tbl.getNumRows(); r++) {
      const kode = tbl.getCell(r, 0).getText();
      const ur = tbl.getCell(r, 1).getText();
      if (kode === 'M' || kode === 'S' || kode === 'W' || ur.indexOf('SELISIH') === 0) {
        for (let c = 0; c < 4; c++) tbl.getCell(r, c).editAsText().setBold(true);
      }
    }
    hapusParagraf_(body, par);
  }

  // 3) Tabel tiap lampiran (satu halaman per lampiran)
  par = cariParagrafPlaceholder_(body, 'tabel_lampiran');
  if (par) {
    let idx = body.getChildIndex(par);
    lap.lampiran.forEach(function (l, li) {
      const label = (l.jenis === 'PENYALURAN' ? 'PENYALURAN' : 'PENGGULIRAN');
      const h1 = body.insertParagraph(idx++, 'LAMPIRAN LAPORAN ' + label + ' DANA PEM TAHAP ' + (l.nama.split(' ').pop() || ''));
      h1.setAlignment(DocumentApp.HorizontalAlignment.CENTER).editAsText().setBold(true).setFontSize(11).setFontFamily('Arial');
      const h2 = body.insertParagraph(idx++, 'KELURAHAN TODE KISAR (' + l.tanggalPanjang.toUpperCase() + ')');
      h2.setAlignment(DocumentApp.HorizontalAlignment.CENTER).editAsText().setBold(true).setFontSize(10).setFontFamily('Arial');
      const data = [['NO', 'NAMA PENERIMA', 'RT', 'RW', 'JENIS USAHA', 'MODAL (Rp)', 'CICILAN SD BULAN LALU', 'CICILAN BULAN INI',
        'CICILAN SD CICILAN BULAN INI', 'SISA CICILAN', 'PEMUTIHAN', 'KET']];
      let tF = 0, tG = 0, tH = 0, tI = 0, tJ = 0, tK = 0;
      l.rows.forEach(function (r, i) {
        data.push([String(i + 1), r.nama, r.rt, r.rw, r.usaha, angka_(r.modal), angka_(r.cicilanLalu), angka_(r.cicilanIni),
          angka_(r.cicilanTotal), angka_(r.sisa), r.pemutihan ? angka_(r.pemutihan) : '', r.ket]);
        tF += r.modal; tG += r.cicilanLalu; tH += r.cicilanIni; tI += r.cicilanTotal; tJ += r.sisa; tK += r.pemutihan;
      });
      data.push(['', 'T O T A L', '', '', '', angka_(tF), angka_(tG), angka_(tH), angka_(tI), angka_(tJ), angka_(tK), '']);
      const tbl = body.insertTable(idx++, data);
      styleTabel_(tbl, { headerRows: 1, totalRow: true, rightCols: [5, 6, 7, 8, 9, 10], centerCols: [0, 2, 3, 11], fontSize: 8,
        widths: [22, 130, 22, 22, 75, 62, 62, 55, 62, 58, 55, 42] });
      const ttd = body.insertTable(idx++, [['', 'PENGELOLA DANA PEM', ''], ['KETUA', '', 'BENDAHARA'], ['\n\n\n' + ph.nama_ketua, '', '\n\n\n' + ph.nama_bendahara]]);
      ttd.setBorderWidth(0);
      for (let r = 0; r < ttd.getNumRows(); r++) for (let c = 0; c < 3; c++) {
        const cp = ttd.getCell(r, c).getChild(0).asParagraph();
        cp.setAlignment(DocumentApp.HorizontalAlignment.CENTER);
        if (ttd.getCell(r, c).getText()) ttd.getCell(r, c).editAsText().setFontSize(9).setFontFamily('Arial').setBold(r === 0 || r === 2);
      }
      if (li < lap.lampiran.length - 1) body.insertParagraph(idx++, '').appendPageBreak();
    });
    hapusParagraf_(body, par);
  }
}

function hapusParagraf_(body, par) {
  if (body.getChildIndex(par) === body.getNumChildren() - 1) {
    par.asParagraph().setText(' ');
  } else {
    par.removeFromParent();
  }
}

/* =============================================================================
 *  TAB Dashboard_Ringkasan (ditulis ulang setiap ada perubahan)
 * ========================================================================== */
function refreshDashboardSheet_(model) {
  try {
    model = model || loadModel_();
    const now = new Date();
    const lap = hitungLaporan_(model, periodeOf_(now));
    const b = lap.bank;
    const masuk = b.K + lap.total.cicilanTotal + b.N + b.Q + b.T + b.U + b.V + b.lainMasuk;
    const rows = [
      ['Periode berjalan', lap.label, '', now],
      ['Total Dana Masuk', masuk, 'Dana PEM + seluruh cicilan + bunga + penerimaan lain', now],
      ['Total Dana Tersalurkan', lap.total.modal, 'Σ modal seluruh lampiran (E)', now],
      ['Total Biaya (Admin+ATK+Pajak+Lain)', b.O + b.P + b.R + b.biayaLain, '', now],
      ['Sisa Saldo Kas / Bank (W)', b.W, 'M + S + T + U + V', now],
      ['Saldo Buku Bank', lap.saldoBuku === null ? '' : lap.saldoBuku, 'diisi di menu Laporan Bulanan', now],
      ['Selisih', lap.selisih === null ? '' : lap.selisih, 'W - saldo buku', now],
      ['Sisa Cicilan (I)', lap.total.sisa, '', now],
      ['Pemutihan (J)', lap.total.pemutihan, '', now],
      ['Cicilan Bulan Ini (G)', lap.total.cicilanIni, '', now],
      ['Jumlah Penerima Manfaat', lap.total.penerima, 'orang/kelompok usaha aktif', now],
      ['Penerima Lunas', lap.total.lunas, '', now],
      ['Penerima Belum Lunas', lap.total.belum, '', now],
      ['Penerima Pemutihan', lap.total.jmlPemutihan, '', now],
      ['Jumlah Lampiran', lap.rekap.length, 'penyaluran + pengguliran', now]
    ];
    const sh = sheet_(SH.DASHBOARD);
    sh.getRange(2, 1, Math.max(sh.getMaxRows() - 1, 1), 4).clearContent();
    sh.getRange(2, 1, rows.length, 4).setValues(rows);
    sh.getRange(3, 2, 9, 1).setNumberFormat(FMT_RP);
    sh.getRange(12, 2, 5, 1).setNumberFormat('0');
    sh.getRange(2, 4, rows.length, 1).setNumberFormat(FMT_WAKTU);
  } catch (ex) {
    console.warn('refreshDashboardSheet_: ' + ex);
  }
}

/* =============================================================================
 *  SETUP AWAL  (jalankan sekali dari editor Apps Script)
 * ========================================================================== */

/**
 * 1. Membuat/merapikan semua tab + header + format.
 * 2. Mengisi tab Pengaturan (identitas LPM, saldo awal, akun awal).
 * 3. Membuat folder Drive dan 6 template Google Docs (bila belum ada).
 * 4. Mengimpor data awal dari DataAwal.gs (bila tab penerima masih kosong).
 */
function setupAwal() {
  const ss = ss_();
  try { ss.setSpreadsheetTimeZone(CONFIG.TZ); ss.setSpreadsheetLocale('id_ID'); } catch (ex) { console.warn(ex); }
  if (!CONFIG.SPREADSHEET_ID) PropertiesService.getScriptProperties().setProperty('SPREADSHEET_ID', ss.getId());

  buatTabPengaturan_(ss);
  [SH.DASHBOARD, SH.TRANSAKSI, SH.PENERIMA, SH.LAMPIRAN, SH.REKAP, SH.SURAT, SH.LOG, SH.CATATAN, SH.RIWAYAT].forEach(function (n) { buatTab_(ss, n); });
  const s1 = ss.getSheetByName('Sheet1') || ss.getSheetByName('Lembar1');
  if (s1 && s1.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(s1);

  const akun = buatAkunAwal_();
  const folder = buatFolderDanTemplate_();
  const impor = imporDataAwal_();

  refreshDashboardSheet_();
  const pesan = [
    '=== SETUP SELESAI ===',
    'Spreadsheet ID  : ' + ss.getId(),
    'Folder utama    : ' + folder.root,
    'Folder arsip    : ' + folder.arsip,
    'Folder template : ' + folder.template,
    'Template        : ' + JSON.stringify(folder.templates, null, 1),
    impor,
    akun.length ? 'Akun awal (sandi akan otomatis di-hash setelah login pertama):\n' + akun.join('\n') : 'Akun di tab Pengaturan sudah ada, tidak diubah.',
    'Langkah berikutnya: Deploy > New deployment > Web app (Execute as: Me, Who has access: Anyone).'
  ].join('\n');
  console.log(pesan);
  return pesan;
}

/** Instalasi lama: tambahkan kolom baru (versi 1.3) di ujung kanan tanpa mengubah data. */
function pastikanKolom_(sh, name) {
  const headers = HEADERS[name];
  if (sh.getMaxColumns() < headers.length) sh.insertColumnsAfter(sh.getMaxColumns(), headers.length - sh.getMaxColumns());
  const ada = sh.getRange(1, 1, 1, headers.length).getValues()[0];
  if (ada[headers.length - 1] === headers[headers.length - 1]) return;
  sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold').setBackground('#1D4ED8').setFontColor('#FFFFFF');
}
function buatTab_(ss, name) {
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  const headers = HEADERS[name];
  sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold').setBackground('#1D4ED8').setFontColor('#FFFFFF');
  sh.setFrozenRows(1);
  const fm = COL_FORMATS[name] || {};
  Object.keys(fm).forEach(function (h) {
    const c = headers.indexOf(h);
    if (c >= 0) sh.getRange(2, c + 1, Math.max(sh.getMaxRows() - 1, 1), 1).setNumberFormat(fm[h]);
  });
  // validasi data sederhana
  const dv = function (col, list) {
    const c = headers.indexOf(col);
    if (c < 0) return;
    sh.getRange(2, c + 1, Math.max(sh.getMaxRows() - 1, 1), 1)
      .setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(list, true).setAllowInvalid(false).build());
  };
  if (name === SH.TRANSAKSI) { dv('Jenis', Object.keys(JENIS)); dv('Arus', ['MASUK', 'KELUAR', 'NON_KAS']); dv('Status', ['AKTIF', 'BATAL']); }
  if (name === SH.PENERIMA) { dv('Status_Data', ['AKTIF', 'NONAKTIF']); }
  if (name === SH.LAMPIRAN) { dv('Jenis', ['PENYALURAN', 'PENGGULIRAN']); dv('Status', ['AKTIF', 'DITUTUP']); }
  sh.autoResizeColumns(1, headers.length);
  return sh;
}

function buatTabPengaturan_(ss) {
  let sh = ss.getSheetByName(SH.PENGATURAN);
  if (!sh) sh = ss.insertSheet(SH.PENGATURAN, 0);
  sh.getRange(1, 1, 1, 3).setValues([['Kunci', 'Nilai', 'Keterangan']]);
  sh.getRange(1, USER_COL, 1, USER_HEADERS.length).setValues([USER_HEADERS]);
  sh.getRange(1, 1, 1, USER_COL + USER_HEADERS.length - 1).setFontWeight('bold').setBackground('#0B1F4B').setFontColor('#FFFFFF');
  sh.getRange(1, 4).setBackground('#FFFFFF');
  sh.setFrozenRows(1);
  const def = [
    ['NAMA_LEMBAGA', 'LEMBAGA PEMBERDAYAAN MASYARAKAT (LPM)', 'Kop surat baris 1'],
    ['KELURAHAN', 'KELURAHAN TODE KISAR', ''],
    ['KECAMATAN', 'KECAMATAN KOTA LAMA', ''],
    ['KOTA', 'KOTA KUPANG', ''],
    ['ALAMAT_SEKRETARIAT', 'Sekretariat : Jln. Taruna IIA No. 04 Kupang', ''],
    ['TELEPON', 'Telp. (0380) 825410 / 08123924523', ''],
    ['TEMPAT_SURAT', 'Kupang', 'Kota pada tanggal surat'],
    ['NAMA_KETUA', 'DODDY RENATA TOEBE', 'Penanda tangan Ketua LPM'],
    ['NAMA_KETUA_SINGKAT', 'DODDY R. TOEBE', 'Nama Ketua di halaman laporan & lampiran (kosong = NAMA_KETUA)'],
    ['NAMA_BENDAHARA', 'RUBENSON S. SIOKAIN', 'Penanda tangan Bendahara'],
    ['NAMA_SEKRETARIS', '', ''],
    ['NAMA_LURAH', 'YEFRI SEMUEL MOY, SH., MH', ''],
    ['JABATAN_LURAH', 'Plt. Lurah', ''],
    ['NIP_LURAH', 'NIP. 19780925 200701 1 014', ''],
    ['TUJUAN_SURAT_PENGANTAR', 'Walikota Kupang;Dinas Koperasi, UKM Kota Kupang;Camat Kota Lama;Lurah Tode Kisar', 'Pisahkan dengan titik koma (;)'],
    ['FORMAT_NOMOR_SURAT', '{no}/LPM/Tode Kisar/{romawi}/{tahun}', '{no} {romawi} {bulan} {tahun}'],
    ['FORMAT_NOMOR_KUITANSI', '{no}/KW/LPM-TK/{romawi}/{tahun}', ''],
    ['NOMOR_SURAT_TERAKHIR_2026', 13, 'Nomor surat terakhir yang sudah terpakai (surat pengantar Desember 2026 = 13)'],
    ['DANA_PEM', 750000000, 'K - Dana PEM awal'],
    ['TANGGAL_MIGRASI', '', 'Transaksi di aplikasi mulai bulan ini. Saldo awal di bawah = posisi laporan Excel terakhir'],
    ['SALDO_AWAL_BUNGA', 32040668, 'N - Bunga bank s.d. bulan sebelum migrasi'],
    ['SALDO_AWAL_ADMIN', 1776000, 'O - Admin bank s.d. migrasi'],
    ['SALDO_AWAL_ATK', 6500000, 'P - ATK s.d. migrasi'],
    ['SALDO_AWAL_PAJAK', 3858031, 'R - Pajak s.d. migrasi'],
    ['SALDO_AWAL_BIAYA_LAIN', 0, ''],
    ['SALDO_AWAL_HADIAH', 0, 'T - Hadiah KCU'],
    ['SALDO_AWAL_SETORAN_NN', 0, 'U - Setoran NN'],
    ['SALDO_AWAL_SETORAN_LEBIH', 0, 'V - Setoran lebih'],
    ['SALDO_AWAL_LAIN_MASUK', 0, '']
  ];
  const st = readSettings_();
  def.forEach(function (d) {
    if (!st.hasOwnProperty(d[0])) setSetting_(d[0], d[1], d[2]);
  });
  if (!str_(readSettings_().TANGGAL_MIGRASI)) {
    const mig = typeof DATA_AWAL_TANGGAL_MIGRASI !== 'undefined' ? parseTgl_(DATA_AWAL_TANGGAL_MIGRASI) : parseTgl_(fmtISO_(new Date()).substring(0, 8) + '01');
    setSetting_('TANGGAL_MIGRASI', mig);
  }
  const last = Math.max(sh.getLastRow(), 2);
  sh.getRange(2, 2, last - 1, 1).setHorizontalAlignment('left');
  const keys = sh.getRange(2, 1, last - 1, 1).getValues();
  keys.forEach(function (k, i) {
    const key = String(k[0]);
    if (key === 'TANGGAL_MIGRASI') sh.getRange(i + 2, 2).setNumberFormat(FMT_TGL);
    else if (key === 'DANA_PEM' || key.indexOf('SALDO_AWAL_') === 0) sh.getRange(i + 2, 2).setNumberFormat(FMT_RP);
  });
  sh.setColumnWidth(1, 220); sh.setColumnWidth(2, 330); sh.setColumnWidth(3, 300); sh.setColumnWidth(4, 20);
  sh.setColumnWidth(USER_COL, 120); sh.setColumnWidth(USER_COL + 1, 200);
  const roleCol = sh.getRange(2, USER_COL + 2, Math.max(sh.getMaxRows() - 1, 1), 1);
  roleCol.setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['ADMIN', 'BENDAHARA', 'KETUA', 'LURAH', 'VIEWER'], true).build());
  sh.getRange(2, USER_COL + 4, Math.max(sh.getMaxRows() - 1, 1), 1)
    .setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['AKTIF', 'NONAKTIF'], true).build());
}

function buatAkunAwal_() {
  if (readUsers_().length) return [];
  const sh = sheet_(SH.PENGATURAN);
  const acak = function () { return String(Math.floor(100000 + Math.random() * 900000)); };
  const akun = [
    ['admin', acak(), 'ADMIN', 'Administrator', 'AKTIF', ''],
    ['bendahara', acak(), 'BENDAHARA', 'Bendahara LPM', 'AKTIF', ''],
    ['ketua', acak(), 'KETUA', 'Ketua LPM', 'AKTIF', ''],
    ['lurah', acak(), 'LURAH', 'Lurah Tode Kisar', 'AKTIF', '']
  ];
  sh.getRange(2, USER_COL, akun.length, USER_HEADERS.length).setValues(akun);
  return akun.map(function (a) { return '  ' + a[0] + ' / ' + a[1] + ' (' + a[2] + ')'; });
}

function buatFolderDanTemplate_() {
  const props = PropertiesService.getScriptProperties();
  const ambil = function (key, buat) {
    let id = conf_(key);
    if (id) { try { DriveApp.getFolderById(id); return id; } catch (ex) { id = ''; } }
    id = buat();
    props.setProperty(key, id);
    return id;
  };
  const rootId = ambil('FOLDER_ROOT_ID', function () { return DriveApp.createFolder('LPM Tode Kisar - Dana PEM').getId(); });
  const root = DriveApp.getFolderById(rootId);
  const arsipId = ambil('FOLDER_ARSIP_ID', function () { return subFolder_(root, '02 Arsip PDF').getId(); });
  const tplFolderId = ambil('FOLDER_TEMPLATE_ID', function () { return subFolder_(root, '01 Template Dokumen').getId(); });
  ambil('FOLDER_TEMP_ID', function () { return subFolder_(root, '03 Temp (boleh dikosongkan)').getId(); });
  try { DriveApp.getFileById(ss_().getId()).moveTo(root); } catch (ex) { console.warn('Spreadsheet tidak dipindah: ' + ex); }

  const tplFolder = DriveApp.getFolderById(tplFolderId);
  const builders = {
    PENCAIRAN: ['TPL - Berita Acara & Kuitansi Pencairan', tplPencairan_],
    ANGSURAN: ['TPL - Kuitansi Setoran Angsuran', tplAngsuran_],
    BUKTI_KAS: ['TPL - Bukti Kas Masuk-Keluar', tplBuktiKas_],
    PEMUTIHAN: ['TPL - Berita Acara Pemutihan', tplPemutihan_],
    SURAT_PENGANTAR: ['TPL - Surat Pengantar Laporan Bulanan', tplSuratPengantar_],
    LAPORAN_BULANAN: ['TPL - Laporan Bulanan Dana PEM', tplLaporan_]
  };
  const hasil = {};
  Object.keys(builders).forEach(function (k) {
    let id = conf_('TEMPLATE_' + k);
    if (id) { try { DriveApp.getFileById(id); hasil[k] = id; return; } catch (ex) { id = ''; } }
    const doc = DocumentApp.create(builders[k][0]);
    builders[k][1](doc);
    doc.saveAndClose();
    DriveApp.getFileById(doc.getId()).moveTo(tplFolder);
    props.setProperty('TEMPLATE_' + k, doc.getId());
    hasil[k] = doc.getId();
  });
  return { root: rootId, arsip: arsipId, template: tplFolderId, templates: hasil };
}

/* ----------------------------- pembuat template --------------------------- */

function kop_(doc) {
  const header = doc.getHeader() || doc.addHeader();
  header.clear();
  const logoId = conf_('LOGO_LPM_FILE_ID');
  if (logoId) {
    try {
      const pl = header.appendParagraph('');
      const img = pl.appendInlineImage(DriveApp.getFileById(logoId).getBlob());
      const w = 56; img.setHeight(Math.round(img.getHeight() * w / img.getWidth())).setWidth(w);
      pl.setAlignment(DocumentApp.HorizontalAlignment.CENTER);
    } catch (ex) { console.warn('Logo gagal disisipkan: ' + ex); }
  }
  const baris = [['{{nama_lembaga}}', 13], ['{{kelurahan}}', 13], ['{{kecamatan}}', 12], ['{{kota}}', 12], ['{{alamat_sekretariat}} {{telepon}}', 9]];
  baris.forEach(function (b, i) {
    const pakaiPertama = i === 0 && !logoId && header.getNumChildren() > 0 && header.getChild(0).getType() === DocumentApp.ElementType.PARAGRAPH;
    const p = pakaiPertama ? header.getChild(0).asParagraph() : header.appendParagraph('');
    p.setText(b[0]);
    p.setAlignment(DocumentApp.HorizontalAlignment.CENTER).setSpacingAfter(0).setSpacingBefore(0);
    p.editAsText().setFontFamily('Times New Roman').setFontSize(b[1]).setBold(i < 4).setItalic(i === 4);
  });
  header.appendHorizontalRule();
}
function setA4_(doc, landscape) {
  const body = doc.getBody();
  if (landscape) body.setPageWidth(842).setPageHeight(595); else body.setPageWidth(595).setPageHeight(842);
  body.setMarginTop(36).setMarginBottom(36).setMarginLeft(50).setMarginRight(42);
  return body;
}
function para_(body, text, o) {
  o = o || {};
  const p = body.appendParagraph(text);
  p.setAlignment(o.align || DocumentApp.HorizontalAlignment.LEFT).setSpacingAfter(o.after === undefined ? 4 : o.after).setSpacingBefore(0);
  if (text) p.editAsText().setFontFamily('Times New Roman').setFontSize(o.size || 11).setBold(!!o.bold).setUnderline(!!o.underline);
  return p;
}
function kvTable_(body, rows, w) {
  const t = body.appendTable(rows.map(function (r) { return [r[0], ':', r[1]]; }));
  t.setBorderWidth(0);
  for (let r = 0; r < t.getNumRows(); r++) for (let c = 0; c < 3; c++) {
    const cell = t.getCell(r, c);
    cell.setPaddingTop(1).setPaddingBottom(1);
    cell.editAsText().setFontFamily('Times New Roman').setFontSize(11);
  }
  t.setColumnWidth(0, w || 150); t.setColumnWidth(1, 12);
  return t;
}
function ttd_(body, kiri, kanan, tengah) {
  const C = DocumentApp.HorizontalAlignment.CENTER;
  const t = body.appendTable([[kiri[0], kanan[0]], ['\n\n\n', '\n\n\n'], [kiri[1], kanan[1]], [kiri[2] || '', kanan[2] || '']]);
  t.setBorderWidth(0);
  for (let r = 0; r < t.getNumRows(); r++) for (let c = 0; c < 2; c++) {
    const cell = t.getCell(r, c);
    cell.getChild(0).asParagraph().setAlignment(C);
    cell.editAsText().setFontFamily('Times New Roman').setFontSize(11).setBold(r === 2).setUnderline(r === 2);
  }
  if (tengah) {
    para_(body, tengah[0], { align: C });
    para_(body, '\n\n', { align: C });
    para_(body, tengah[1], { align: C, bold: true, underline: true, after: 0 });
    para_(body, tengah[2] || '', { align: C });
  }
  return t;
}

function tplPencairan_(doc) {
  kop_(doc);
  const body = setA4_(doc, false);
  const C = DocumentApp.HorizontalAlignment.CENTER, J = DocumentApp.HorizontalAlignment.JUSTIFY;
  body.getChild(0).asParagraph().setText('BERITA ACARA PENYERAHAN DANA PEMBERDAYAAN EKONOMI MASYARAKAT');
  body.getChild(0).asParagraph().setAlignment(C).editAsText().setBold(true).setFontSize(12).setFontFamily('Times New Roman').setUnderline(true);
  para_(body, 'Nomor : {{nomor_surat}}', { align: C, after: 12 });
  para_(body, 'Pada hari ini {{hari}}, tanggal {{tanggal_panjang}}, bertempat di Sekretariat LPM Kelurahan Tode Kisar, yang bertanda tangan di bawah ini:', { align: J });
  kvTable_(body, [['Nama', '{{nama_bendahara}}'], ['Jabatan', 'Bendahara LPM Kelurahan Tode Kisar'], ['Selanjutnya disebut', 'PIHAK PERTAMA']]);
  kvTable_(body, [['Nama Penerima', '{{nama_penerima}}'], ['Alamat', 'RT {{rt}} / RW {{rw}}, Kelurahan Tode Kisar'], ['Jenis Usaha', '{{jenis_usaha}}'], ['No. HP', '{{no_hp}}'], ['Selanjutnya disebut', 'PIHAK KEDUA']]);
  para_(body, 'PIHAK PERTAMA menyerahkan dana pinjaman modal usaha dari Dana Pemberdayaan Ekonomi Masyarakat (Dana PEM) tahap {{nama_lampiran}} kepada PIHAK KEDUA sebesar {{nominal_bantuan}} ({{terbilang}}), dan PIHAK KEDUA menyatakan telah menerima dana tersebut dalam keadaan cukup serta bersedia mengembalikannya secara angsuran sesuai ketentuan LPM Kelurahan Tode Kisar.', { align: J });
  para_(body, 'Demikian Berita Acara ini dibuat untuk dipergunakan sebagaimana mestinya.', { align: J, after: 10 });
  para_(body, '{{tempat_tanggal}}', { align: DocumentApp.HorizontalAlignment.RIGHT });
  ttd_(body, ['PIHAK KEDUA', '{{nama_penerima}}', 'Penerima'], ['PIHAK PERTAMA', '{{nama_bendahara}}', 'Bendahara'], ['Mengetahui, Ketua LPM', '{{nama_ketua}}', '']);
  body.appendPageBreak();
  para_(body, 'KUITANSI', { align: C, bold: true, size: 14, underline: true });
  para_(body, 'No. Bukti : {{no_bukti}}', { align: C, after: 12 });
  kvTable_(body, [['Sudah terima dari', 'Bendahara LPM Kelurahan Tode Kisar'], ['Uang sejumlah', '{{terbilang}}'], ['Untuk pembayaran', 'Pinjaman modal usaha {{jenis_usaha}} - Dana PEM {{nama_lampiran}}'], ['Tanggal pencairan', '{{tanggal_cair}}']], 150);
  para_(body, '', {});
  para_(body, 'Terbilang  {{nominal_bantuan}}', { bold: true, size: 13 });
  para_(body, '{{tempat_tanggal}}', { align: DocumentApp.HorizontalAlignment.RIGHT });
  ttd_(body, ['Mengetahui,', '{{nama_ketua}}', 'Ketua LPM'], ['Yang menerima,', '{{nama_penerima}}', 'Penerima']);
}

function tplAngsuran_(doc) {
  kop_(doc);
  const body = setA4_(doc, false);
  const C = DocumentApp.HorizontalAlignment.CENTER;
  body.getChild(0).asParagraph().setText('KUITANSI SETORAN ANGSURAN');
  body.getChild(0).asParagraph().setAlignment(C).editAsText().setBold(true).setFontSize(14).setFontFamily('Times New Roman').setUnderline(true);
  para_(body, 'Nomor : {{nomor_surat}}   |   No. Bukti : {{no_bukti}}', { align: C, after: 12 });
  kvTable_(body, [
    ['Sudah terima dari', '{{nama_penerima}}'], ['Alamat', 'RT {{rt}} / RW {{rw}}'], ['Pengguliran', '{{nama_lampiran}}'],
    ['Uang sejumlah', '{{terbilang}}'], ['Untuk pembayaran', 'Angsuran ke-{{angsuran_ke}} pinjaman Dana PEM'], ['Tanggal setor', '{{tanggal}}']
  ], 150);
  para_(body, '', {});
  kvTable_(body, [
    ['Modal pinjaman', '{{modal}}'], ['Cicilan sebelumnya', '{{cicilan_sebelum}}'], ['Setoran ini', '{{nominal}}'],
    ['Total cicilan', '{{cicilan_total}}'], ['Sisa pinjaman', '{{sisa_cicilan}}'], ['Status', '{{status_pinjaman}}']
  ], 150);
  para_(body, '', {});
  para_(body, 'Terbilang  {{nominal}}', { bold: true, size: 13 });
  para_(body, '{{tempat_tanggal}}', { align: DocumentApp.HorizontalAlignment.RIGHT });
  ttd_(body, ['Penyetor,', '{{nama_penerima}}', ''], ['Yang menerima,', '{{nama_bendahara}}', 'Bendahara LPM']);
}

function tplBuktiKas_(doc) {
  kop_(doc);
  const body = setA4_(doc, false);
  const C = DocumentApp.HorizontalAlignment.CENTER;
  body.getChild(0).asParagraph().setText('{{judul_bukti}}');
  body.getChild(0).asParagraph().setAlignment(C).editAsText().setBold(true).setFontSize(14).setFontFamily('Times New Roman').setUnderline(true);
  para_(body, 'Nomor : {{nomor_surat}}   |   No. Bukti : {{no_bukti}}', { align: C, after: 12 });
  kvTable_(body, [
    ['Tanggal', '{{tanggal}}'], ['Jenis', '{{jenis_transaksi}} ({{arus}})'], ['Kategori', '{{kategori}}'],
    ['Uraian', '{{uraian}}'], ['Jumlah', '{{nominal}}'], ['Terbilang', '{{terbilang}}'], ['Dicatat oleh', '{{dicatat_oleh}}']
  ], 150);
  para_(body, '', {});
  para_(body, '{{tempat_tanggal}}', { align: DocumentApp.HorizontalAlignment.RIGHT });
  ttd_(body, ['Mengetahui,', '{{nama_ketua}}', 'Ketua LPM'], ['Bendahara,', '{{nama_bendahara}}', '']);
}

function tplPemutihan_(doc) {
  kop_(doc);
  const body = setA4_(doc, false);
  const C = DocumentApp.HorizontalAlignment.CENTER, J = DocumentApp.HorizontalAlignment.JUSTIFY;
  body.getChild(0).asParagraph().setText('BERITA ACARA PEMUTIHAN PINJAMAN DANA PEM');
  body.getChild(0).asParagraph().setAlignment(C).editAsText().setBold(true).setFontSize(12).setFontFamily('Times New Roman').setUnderline(true);
  para_(body, 'Nomor : {{nomor_surat}}', { align: C, after: 12 });
  para_(body, 'Pada hari ini {{hari}}, tanggal {{tanggal_panjang}}, Pengurus LPM Kelurahan Tode Kisar menetapkan pemutihan atas sisa pinjaman Dana PEM dengan data sebagai berikut:', { align: J });
  kvTable_(body, [
    ['Nama Penerima', '{{nama_penerima}}'], ['Alamat', 'RT {{rt}} / RW {{rw}}'], ['Jenis Usaha', '{{jenis_usaha}}'], ['Pengguliran', '{{nama_lampiran}}'],
    ['Modal pinjaman', '{{modal}}'], ['Sudah dicicil', '{{cicilan_sebelum}}'], ['Nominal pemutihan', '{{nominal}}'], ['Terbilang', '{{terbilang}}'], ['Alasan', '{{keterangan}}']
  ], 150);
  para_(body, 'Dengan ditetapkannya pemutihan ini, sisa pinjaman tersebut dicatat pada kolom Pemutihan dalam laporan bulanan Dana PEM.', { align: J, after: 10 });
  para_(body, '{{tempat_tanggal}}', { align: DocumentApp.HorizontalAlignment.RIGHT });
  ttd_(body, ['Ketua LPM,', '{{nama_ketua}}', ''], ['Bendahara,', '{{nama_bendahara}}', ''], ['Mengetahui, {{jabatan_lurah}} Tode Kisar', '{{nama_lurah}}', '{{nip_lurah}}']);
}

function tplSuratPengantar_(doc) {
  kop_(doc);
  const body = setA4_(doc, false);
  const R = DocumentApp.HorizontalAlignment.RIGHT, C = DocumentApp.HorizontalAlignment.CENTER;
  body.getChild(0).asParagraph().setText('{{tempat_tanggal}}');
  body.getChild(0).asParagraph().setAlignment(R).editAsText().setFontFamily('Times New Roman').setFontSize(11);
  para_(body, 'Kepada Yth.', { align: R, after: 0 });
  para_(body, '{{tujuan}}', { align: R, after: 0, bold: true });
  para_(body, 'di', { align: R, after: 0 });
  para_(body, 'Kupang.', { align: R, after: 16 });
  para_(body, 'SURAT PENGANTAR', { align: C, bold: true, underline: true, size: 12, after: 0 });
  para_(body, 'Nomor : {{nomor_surat}}', { align: C, after: 14 });
  const t = body.appendTable([['No', 'Perihal', 'Jumlah', 'Keterangan'], ['1.', '{{perihal}}', '{{jumlah_lampiran}}', 'Dikirim dengan hormat untuk menjadikan maklum.\nTerima kasih.']]);
  for (let r = 0; r < 2; r++) for (let c = 0; c < 4; c++) {
    t.getCell(r, c).editAsText().setFontFamily('Times New Roman').setFontSize(11).setBold(r === 0);
    if (r === 0) t.getCell(r, c).getChild(0).asParagraph().setAlignment(C);
  }
  t.setColumnWidth(0, 30); t.setColumnWidth(1, 230); t.setColumnWidth(2, 90);
  para_(body, '', { after: 16 });
  para_(body, 'Lembaga Pemberdayaan Masyarakat (LPM)', { align: C, after: 0 });
  para_(body, 'KELURAHAN TODE KISAR,', { align: C, after: 0 });
  para_(body, 'KETUA', { align: C, after: 40 });
  para_(body, '{{nama_ketua}}', { align: C, bold: true, underline: true });
}

function tplLaporan_(doc) {
  const body = setA4_(doc, true);
  const C = DocumentApp.HorizontalAlignment.CENTER;
  // Halaman sampul (cover)
  body.getChild(0).asParagraph().setText('\n\n\nL A P O R A N');
  body.getChild(0).asParagraph().setAlignment(C).editAsText().setBold(true).setFontSize(30).setFontFamily('Times New Roman');
  para_(body, 'DANA PEM', { align: C, bold: true, size: 22 });
  para_(body, 'BULAN {{BULAN_LAPORAN}}', { align: C, bold: true, size: 18, after: 30 });
  para_(body, '{{nama_lembaga}}', { align: C, bold: true, size: 16, after: 0 });
  para_(body, '{{kelurahan}}', { align: C, bold: true, size: 16, after: 0 });
  para_(body, '{{kecamatan}}', { align: C, bold: true, size: 14, after: 0 });
  para_(body, '{{kota}}', { align: C, bold: true, size: 14 });
  body.appendPageBreak();
  // Rekap + saldo bank
  para_(body, '{{judul_laporan}}', { align: C, bold: true, size: 12, after: 8 });
  para_(body, '{{tabel_rekap}}', {});
  para_(body, '', { after: 6 });
  para_(body, '{{tabel_saldo}}', {});
  para_(body, '', { after: 6 });
  para_(body, '{{tempat_tanggal}}', { align: DocumentApp.HorizontalAlignment.RIGHT });
  ttd_(body, ['{{jabatan_lurah}},', '{{nama_lurah}}', '{{nip_lurah}}'], ['Ketua LPM', '{{nama_ketua}}', '']);
  body.appendPageBreak();
  // Lampiran per pengguliran
  para_(body, '{{tabel_lampiran}}', {});
}

/* --------------------------- impor data awal ------------------------------ */
function imporDataAwal_() {
  if (typeof DATA_AWAL_PENERIMA === 'undefined' || typeof DATA_AWAL_LAMPIRAN === 'undefined') return 'DataAwal.gs tidak ada - impor data awal dilewati.';
  if (readTable_(SH.PENERIMA).length || readTable_(SH.LAMPIRAN).length) return 'Data penerima/lampiran sudah ada - impor dilewati.';
  const now = new Date();
  const lRows = DATA_AWAL_LAMPIRAN.map(function (l) {
    return objToRow_(SH.LAMPIRAN, { ID_Lampiran: l[0], No: l[1], Jenis: l[2], Nama_Tahap: l[3], Kode: l[4], Tanggal_Salur: parseTgl_(l[5]), Status: l[6], Keterangan: 'Migrasi dari Excel', Dibuat_Pada: now });
  });
  sheet_(SH.LAMPIRAN).getRange(2, 1, lRows.length, lRows[0].length).setValues(lRows);
  const tglL = {};
  DATA_AWAL_LAMPIRAN.forEach(function (l) { tglL[l[0]] = parseTgl_(l[5]); });
  const pRows = DATA_AWAL_PENERIMA.map(function (p) {
    return objToRow_(SH.PENERIMA, {
      ID_Penerima: p[0], ID_Lampiran: p[1], No_Urut: p[2], Nama_Penerima: p[3], RT: String(p[4]), RW: String(p[5]), Jenis_Usaha: p[6], No_HP: '',
      Tanggal_Cair: tglL[p[1]], Modal: p[7], Cicilan_Awal: p[8], Pemutihan_Awal: p[9], Total_Cicilan: 0, Total_Pemutihan: 0, Sisa_Cicilan: 0,
      Status: '', Keterangan: p[10], Status_Data: 'AKTIF', Dibuat_Pada: now, Diubah_Pada: now
    });
  });
  sheet_(SH.PENERIMA).getRange(2, 1, pRows.length, pRows[0].length).setValues(pRows);
  recomputePenerima_();
  return 'Impor data awal: ' + lRows.length + ' lampiran, ' + pRows.length + ' penerima.';
}

/** Utilitas: jalankan manual bila ingin memastikan kolom hitungan & dashboard sinkron. */
function hitungUlangSemua() {
  const model = loadModel_();
  recomputePenerima_(model);
  refreshDashboardSheet_(model);
  console.log('Hitung ulang selesai.');
}

/** Utilitas: reset sandi satu akun (jalankan dari editor, ubah argumen). */
function resetPassword(username, sandiBaru) {
  username = username || 'admin';
  sandiBaru = sandiBaru || String(Math.floor(100000 + Math.random() * 900000));
  const u = readUsers_().filter(function (x) { return x.username === username; })[0];
  if (!u) throw new Error('User tidak ditemukan: ' + username);
  sheet_(SH.PENGATURAN).getRange(u._row, USER_COL + 1).setValue(sandiBaru);
  console.log('Sandi ' + username + ' direset menjadi: ' + sandiBaru + ' (akan di-hash setelah login).');
}

/* =============================================================================
 *  REVISI 1.1 - DASHBOARD v4, CATATAN PENERIMA, IMPOR RIWAYAT EXCEL,
 *  LAPORAN LENGKAP (COVER + SURAT PENGANTAR + LAPORAN) DALAM SATU PDF F4
 * ========================================================================== */

/** Periode "yyyy-MM" dari isi sel (sel bisa saja berubah jadi tanggal oleh Sheets). */
function perStr_(v) {
  if (v instanceof Date) return periodeOf_(v);
  const s = str_(v);
  const m = s.match(/^(\d{4})-(\d{1,2})/);
  return m ? m[1] + '-' + ('0' + m[2]).slice(-2) : s;
}

/* ------------------------- riwayat setoran (matriks penerima x bulan) ------------------------- */

/**
 * Meniru menu "Riwayat Setoran" aplikasi offline: setoran (cicilan bulan ini) tiap penerima
 * untuk 12 bulan dalam satu tahun. Bulan sebelum migrasi diambil dari data impor Excel,
 * bulan sejak migrasi dari transaksi ANGSURAN di aplikasi (ditambah data impor bila ada).
 * Sel null  = laporan bulan itu belum ada / penerima belum terdaftar ("—").
 * Sel 0     = terdaftar tetapi belum menyetor.
 */
function apiRiwayatSetoran_(d) {
  d = d || {};
  const model = loadModel_();
  const migPer = model.migrasi ? periodeOf_(model.migrasi) : '';
  const kini = periodeOf_(new Date());
  const riwayat = bacaRiwayat_(model);
  const perImpor = {};
  const tahunSet = {};
  riwayat.forEach(function (x) { const per = perStr_(x.Periode); if (/^\d{4}-\d{2}$/.test(per)) { perImpor[per] = true; tahunSet[per.substring(0, 4)] = true; } });
  if (migPer) for (let y = +migPer.substring(0, 4); y <= +kini.substring(0, 4); y++) tahunSet[String(y)] = true;
  const tahunTersedia = Object.keys(tahunSet).map(Number).sort(function (a, b) { return b - a; });
  let tahun = parseInt(d.tahun, 10);
  if (!tahun || tahunTersedia.indexOf(tahun) < 0) tahun = tahunTersedia.length ? (tahunTersedia.indexOf(+kini.substring(0, 4)) >= 0 ? +kini.substring(0, 4) : tahunTersedia[0]) : +kini.substring(0, 4);

  const bulan = [];
  for (let m = 1; m <= 12; m++) {
    const per = tahun + '-' + ('0' + m).slice(-2);
    const app = !!(migPer && per >= migPer && per <= kini);
    bulan.push({ periode: per, label: BULAN_ID[m - 1], singkat: BULAN_SINGKAT[m - 1], impor: !!perImpor[per], app: app, ada: !!perImpor[per] || app, end: periodeRange_(per).end });
  }
  const idxPer = {}; bulan.forEach(function (b, i) { idxPer[b.periode] = i; });

  const lmap = {}; model.lampiran.forEach(function (l) { lmap[l.ID_Lampiran] = l; });
  const rows = {}; const urut = [];
  model.penerima.forEach(function (p) {
    const l = lmap[p.ID_Lampiran];
    const o = { id: p.ID_Penerima, nama: str_(p.Nama_Penerima), rt: str_(p.RT), rw: str_(p.RW), usaha: str_(p.Jenis_Usaha),
      lampiranNo: l ? num_(l.No) : 0, lampiran: l ? str_(l.Nama_Tahap) : '', kode: l ? str_(l.Kode) : '', no: num_(p.No_Urut),
      nonaktif: str_(p.Status_Data) === 'NONAKTIF', sel: bulan.map(function () { return null; }) };
    // bulan aplikasi: terdaftar bila pengguliran sudah disalurkan sebelum akhir bulan itu
    bulan.forEach(function (b, i) {
      if (!b.app || o.nonaktif) return;
      if (l && l.Tanggal_Salur instanceof Date && l.Tanggal_Salur >= b.end) return;
      o.sel[i] = 0;
    });
    rows[o.id] = o; urut.push(o);
  });
  riwayat.forEach(function (x) {
    const i = idxPer[perStr_(x.Periode)];
    if (i === undefined) return;
    const o = rows[x.ID_Penerima];
    if (!o) return; // baris impor yang namanya tidak cocok dengan data penerima
    o.sel[i] = (o.sel[i] || 0) + num_(x.Cicilan_Bulan_Ini);
  });
  model.trx.forEach(function (t) {
    if (t.Jenis !== 'ANGSURAN' || !(t.Tanggal instanceof Date)) return;
    const i = idxPer[periodeOf_(t.Tanggal)];
    if (i === undefined) return;
    const o = rows[t.ID_Penerima];
    if (!o) return;
    o.sel[i] = (o.sel[i] || 0) + num_(t.Nominal);
  });

  const totalBulan = bulan.map(function () { return 0; });
  let totalTahun = 0, penyetor = 0;
  const out = urut.filter(function (o) { return o.sel.some(function (v) { return v !== null; }); }).map(function (o) {
    let total = 0, terakhir = 0;
    o.sel.forEach(function (v, i) { if (v) { total += v; totalBulan[i] += v; terakhir = i + 1; } });
    o.total = total; o.terakhir = terakhir; totalTahun += total; if (total > 0) penyetor++;
    delete o.nonaktif;
    return o;
  }).sort(function (a, b) { return a.lampiranNo - b.lampiranNo || a.no - b.no; });

  return {
    tahun: tahun, tahunTersedia: tahunTersedia, bulanKini: kini.substring(0, 4) === String(tahun) ? +kini.substring(5) : 0,
    bulan: bulan.map(function (b) { return { periode: b.periode, label: b.label, singkat: b.singkat, ada: b.ada, sumber: b.impor && b.app ? 'Excel + Aplikasi' : (b.impor ? 'Excel' : (b.app ? 'Aplikasi' : '')) }; }),
    penerima: out, totalBulan: totalBulan.map(function (v, i) { return bulan[i].ada ? v : null; }), totalTahun: totalTahun,
    jumlahPenerima: out.length, jumlahPenyetor: penyetor, tanggalMigrasi: model.migrasi ? fmtTgl_(model.migrasi) : ''
  };
}

/** Riwayat setoran hasil impor Excel (dibaca sekali per permintaan). */
function bacaRiwayat_(model) {
  if (!model._riwayat) model._riwayat = readTable_(SH.RIWAYAT);
  return model._riwayat;
}

/** { ID_Penerima: cicilan bulan ini } untuk satu periode dari riwayat impor. */
function riwayatPeriode_(model, periode) {
  model._rwPer = model._rwPer || {};
  if (!model._rwPer[periode]) {
    const m = {};
    bacaRiwayat_(model).forEach(function (r) {
      if (perStr_(r.Periode) !== periode) return;
      m[r.ID_Penerima] = (m[r.ID_Penerima] || 0) + num_(r.Cicilan_Bulan_Ini);
    });
    model._rwPer[periode] = m;
  }
  return model._rwPer[periode];
}

function labelBulan_(periode) {
  const rg = periodeRange_(periode);
  return { periode: periode, bulan: BULAN_ID[rg.bulan - 1].toUpperCase(), tahun: rg.tahun, bulanKe: rg.bulan,
    label: BULAN_ID[rg.bulan - 1].toUpperCase() + ' ' + rg.tahun };
}

/**
 * Titik tren n bulan sampai periodeAkhir (format sama dengan /api/trend aplikasi lama).
 * Bulan sejak migrasi dihitung langsung dari transaksi; bulan sebelum migrasi diambil
 * dari Rekap_Bulanan hasil impor Excel. Bulan tanpa data tetap muncul di "window".
 */
function trendPoints_(model, periodeAkhir, n, lapAkhir) {
  const migPer = model.migrasi ? periodeOf_(model.migrasi) : '';
  const rekapMap = {};
  model.rekap.forEach(function (r) { rekapMap[perStr_(r.Periode)] = r; });
  const jmlImpor = {};
  try { bacaRiwayat_(model).forEach(function (r) { const q = perStr_(r.Periode); jmlImpor[q] = (jmlImpor[q] || 0) + 1; }); } catch (e) { /* belum ada impor */ }
  const win = [], points = [];
  let p = periodeTambah_(periodeAkhir, -(n - 1));
  for (let i = 0; i < n; i++) {
    const w = labelBulan_(p);
    win.push(w);
    let pt = null;
    if (!migPer || p >= migPer || (p === periodeAkhir && lapAkhir && lapAkhir.sumber === 'IMPOR')) {
      const lap = (p === periodeAkhir && lapAkhir) ? lapAkhir : hitungLaporan_(model, p);
      pt = { modal: lap.total.modal, cicilanTotal: lap.total.cicilanTotal, cicilanIni: lap.total.cicilanIni, sisa: lap.total.sisa,
        pemutihan: lap.total.pemutihan, saldoBank: lap.bank.W, saldoBuku: lap.saldoBuku, selisih: lap.selisih, jumlahPenerima: lap.total.penerima, sumber: lap.sumber === 'IMPOR' ? 'EXCEL' : 'APLIKASI' };
    } else if (rekapMap[p] && str_(rekapMap[p].Total_Modal) !== '') {
      const r = rekapMap[p];
      pt = { modal: num_(r.Total_Modal), cicilanTotal: num_(r.Total_Cicilan), cicilanIni: num_(r.Cicilan_Bulan_Ini), sisa: num_(r.Sisa_Cicilan),
        pemutihan: num_(r.Pemutihan), saldoBank: num_(r.Saldo_Bank_Hitung),
        saldoBuku: str_(r.Saldo_Buku_Bank) === '' ? null : num_(r.Saldo_Buku_Bank), selisih: str_(r.Selisih) === '' ? null : num_(r.Selisih),
        jumlahPenerima: jmlImpor[p] || 0, sumber: 'EXCEL' };
    }
    if (pt) { Object.keys(w).forEach(function (k) { pt[k] = w[k]; }); points.push(pt); }
    p = periodeTambah_(p, 1);
  }
  return { points: points, window: win };
}

/** Data dashboard dengan bentuk yang sama seperti /api/dashboard aplikasi lama (v4). */
function apiDashboardV4_(data) {
  data = data || {};
  const model = loadModel_();
  const periodeList = listPeriode_(model);
  const now = periodeOf_(new Date());
  let periode = str_(data.periode) || now;
  if (!periodeList.some(function (x) { return x.periode === periode; })) {
    periode = periodeList.some(function (x) { return x.periode === now; }) ? now : (periodeList.length ? periodeList[periodeList.length - 1].periode : now);
  }
  // Bulan sebelum migrasi (hasil impor Excel) memakai data file Excel bulan itu; bulan lain dihitung dari transaksi.
  const bulanImpor = !!(model.migrasi && periode < periodeOf_(model.migrasi));
  const lap = (bulanImpor && laporanImpor_(model, periode)) || hitungLaporan_(model, periode);
  const b = lap.bank, t = lap.total;
  const rg = periodeRange_(periode);
  const rek = model.rekap.filter(function (x) { return perStr_(x.Periode) === periode; })[0];
  const st = model.st;
  const labelOf = function (kode) { const s = lap.saldo.filter(function (x) { return x.kode === kode; })[0]; return s ? s.uraian : ''; };

  const penerima = [];
  lap.lampiran.forEach(function (l) {
    l.rows.forEach(function (r) {
      penerima.push({ id: r.id, no: r.no, nama: r.nama, sheet: l.kode, lampiranNo: l.no, lampiranNama: l.nama, rt: r.rt, rw: r.rw, usaha: r.usaha,
        modal: r.modal, cicilanLalu: r.cicilanLalu, cicilanIni: r.cicilanIni, cicilanTotal: r.cicilanTotal, sisa: r.sisa, pemutihan: r.pemutihan,
        ket: r.ket, status: r.status });
    });
  });
  const n = Math.max(1, Math.min(36, num_(data.bulan) || 12));
  const tren = trendPoints_(model, periode, n, lap);
  return {
    periode: periode,
    periodeList: periodeList,
    meta: {
      periode: periode, label: rg.label, sheet: BULAN_SINGKAT[rg.bulan - 1] + ' ' + rg.tahun, judul: lap.judul,
      file: lap.judul, jumlahLampiran: lap.rekap.length,
      tanggal: rek && rek.Tanggal_Laporan instanceof Date ? (str_(st.TEMPAT_SURAT) || 'Kupang') + ', ' + tglPanjang_(rek.Tanggal_Laporan) : '',
      nomorSurat: rek ? str_(rek.Nomor_Surat) : '', linkLaporan: rek ? str_(rek.Link_PDF_Laporan) : '',
      mendatang: periode > now, siap: true, pesan: '', impor: lap.sumber === 'IMPOR', sumberFile: lap.sumberFile || ''
    },
    kpi: {
      modal: t.modal, cicilanLalu: t.cicilanLalu, cicilanIni: t.cicilanIni, cicilanTotal: t.cicilanTotal, sisa: t.sisa, pemutihan: t.pemutihan,
      jumlahPenerima: t.penerima, danaPem: b.K, totalSisa: b.L, sisaDanaBank: b.M, bungaLalu: b.N, admin: b.O, atk: b.P, bungaIni: b.Q,
      pajak: b.R, biayaLain: b.biayaLain, saldoBunga: b.S, hadiah: b.T, setoranNN: b.U, setoranLebih: b.V, lainMasuk: b.lainMasuk,
      saldoBank: b.W, saldoBuku: lap.saldoBuku, selisih: lap.selisih
    },
    labels: { bungaLalu: labelOf('N'), admin: labelOf('O'), atk: labelOf('P'), bungaIni: labelOf('Q'), pajak: labelOf('R'),
      biayaLain: labelOf('R2'), saldoBunga: labelOf('S'), saldoBank: labelOf('W') },
    lampiran: lap.rekap.map(function (r) {
      return { id: r.id, no: r.no, nama: r.nama, tanggal: r.tanggalPanjang, sheet: r.kode || ('L' + r.no), penerima: r.penerima, modal: r.modal,
        cicilanLalu: r.cicilanLalu, cicilanIni: r.cicilanIni, cicilanTotal: r.cicilanTotal, sisa: r.sisa, pemutihan: r.pemutihan };
    }),
    penerima: penerima,
    ringkasan: { penerima: t.penerima, lunas: t.lunas, belum: t.belum, pemutihan: t.jmlPemutihan },
    trend: tren
  };
}

/** Gambar untuk PDF (logo resolusi tinggi & latar sampul) - disimpan di Aset.gs. */
function apiAset_() {
  return {
    logo: typeof ASET_LOGO_PNG !== 'undefined' ? ASET_LOGO_PNG : '',
    cover: typeof ASET_COVER_JPG !== 'undefined' ? ASET_COVER_JPG : '',
    pemkot: typeof ASET_PEMKOT_JPG !== 'undefined' ? ASET_PEMKOT_JPG : ''
  };
}

/* ------------------------- detail penerima lengkap ------------------------ */

/** Riwayat setoran per bulan satu penerima: gabungan impor Excel + transaksi aplikasi. */
function riwayatBulananPenerima_(model, p) {
  const id = p.ID_Penerima;
  const migPer = model.migrasi ? periodeOf_(model.migrasi) : '';
  const map = {};
  const get = function (per) {
    if (!map[per]) map[per] = { periode: per, setoran: 0, pemutihan: 0, excel: 0, aplikasi: 0, cicilanSD: null, jumlahTrx: 0, dariExcel: false, dariApp: false };
    return map[per];
  };
  bacaRiwayat_(model).forEach(function (r) {
    if (r.ID_Penerima !== id) return;
    const m = get(perStr_(r.Periode));
    m.excel += num_(r.Cicilan_Bulan_Ini); m.dariExcel = true;
    m.setoran += num_(r.Cicilan_Bulan_Ini);
    if (str_(r.Cicilan_SD_Bulan_Ini) !== '') m.cicilanSD = num_(r.Cicilan_SD_Bulan_Ini);
    if (num_(r.Pemutihan) && !m.pemutihan) m.pemutihanExcel = num_(r.Pemutihan);
  });
  model.trx.forEach(function (t) {
    if (t.ID_Penerima !== id) return;
    const m = get(periodeOf_(t.Tanggal));
    if (t.Jenis === 'ANGSURAN') { m.aplikasi += num_(t.Nominal); m.setoran += num_(t.Nominal); m.jumlahTrx++; m.dariApp = true; }
    else if (t.Jenis === 'PEMUTIHAN') { m.pemutihan += num_(t.Nominal); m.dariApp = true; }
  });
  const list = Object.keys(map).sort().map(function (k) { return map[k]; });
  // Cicilan s.d. bulan: bulan sejak migrasi dihitung dari Cicilan_Awal + angsuran aplikasi.
  let kumulatifApp = 0;
  list.forEach(function (m) {
    kumulatifApp += m.aplikasi;
    if (!migPer || m.periode >= migPer) m.cicilanSD = num_(p.Cicilan_Awal) + kumulatifApp;
    const rg = periodeRange_(m.periode);
    m.label = rg.label; m.tahun = rg.tahun; m.bulanKe = rg.bulan;
    m.sumber = m.dariExcel && m.dariApp ? 'Excel + Aplikasi' : (m.dariExcel ? 'Excel' : 'Aplikasi');
    delete m.pemutihanExcel; delete m.dariExcel; delete m.dariApp;
  });
  return list;
}

function catatanPenerima_(id) {
  return readTable_(SH.CATATAN).filter(function (c) { return c.ID_Penerima === id && str_(c.Status) !== 'HAPUS'; })
    .sort(function (a, b) { return (b.Dicatat_Pada || 0) - (a.Dicatat_Pada || 0); })
    .map(function (c) {
      return { id: str_(c.ID_Catatan), tanggal: fmtTgl_(c.Tanggal), tanggalISO: fmtISO_(c.Tanggal), catatan: str_(c.Catatan),
        oleh: str_(c.Dicatat_Oleh), pada: fmtWaktu_(c.Dicatat_Pada) };
    });
}

function apiSimpanCatatan_(sess, d) {
  const teks = str_(d.catatan);
  if (!teks) return err_('Catatan masih kosong.');
  if (teks.length > 1000) return err_('Catatan maksimal 1.000 karakter.');
  const p = readTable_(SH.PENERIMA).filter(function (x) { return x.ID_Penerima === d.idPenerima; })[0];
  if (!p) return err_('Penerima tidak ditemukan.');
  const tgl = d.tanggal ? parseTgl_(d.tanggal) : new Date();
  if (!tgl) return err_('Tanggal catatan tidak valid.');
  const row = appendObj_(SH.CATATAN, {
    ID_Catatan: Utilities.getUuid(), ID_Penerima: p.ID_Penerima, Tanggal: tgl, Catatan: teks,
    Dicatat_Oleh: sess.username, Dicatat_Pada: new Date(), Status: 'AKTIF'
  });
  logAktivitas_(sess, 'CATATAN_PENERIMA', p.Nama_Penerima + ': ' + teks.substring(0, 80), 'OK');
  return ok_({ id: row.ID_Catatan, catatan: catatanPenerima_(p.ID_Penerima) }, 'Catatan disimpan.');
}

function apiHapusCatatan_(sess, d) {
  const c = readTable_(SH.CATATAN).filter(function (x) { return str_(x.ID_Catatan) === str_(d.id); })[0];
  if (!c) return err_('Catatan tidak ditemukan.');
  if (sess.role !== 'ADMIN' && str_(c.Dicatat_Oleh) !== sess.username) return err_('Hanya Admin atau pembuat catatan yang dapat menghapus.', 'FORBIDDEN');
  updateObj_(SH.CATATAN, c._row, { Status: 'HAPUS' });
  logAktivitas_(sess, 'HAPUS_CATATAN', str_(c.ID_Penerima) + ': ' + str_(c.Catatan).substring(0, 80), 'OK');
  return ok_({ catatan: catatanPenerima_(c.ID_Penerima) }, 'Catatan dihapus.');
}

/* ------------------------- impor riwayat Excel lama ----------------------- */

function normNama_(s) {
  return str_(s).toUpperCase().replace(/[^A-Z0-9]/g, '');
}

/**
 * Menyimpan hasil baca SATU workbook laporan bulanan lama (dibaca di browser dengan SheetJS).
 * d = { file, periode:'yyyy-MM', rekap:{...}, lampiran:[{ sheet, urutan, rows:[{ no, nama, modal, cicilanIni, cicilanSD, pemutihan }] }] }
 * Impor ulang periode yang sama akan MENGGANTI data periode itu (aman diulang).
 */
function apiImporRiwayat_(sess, d) {
  if (sess.role !== 'ADMIN') return err_('Impor riwayat hanya untuk Admin.', 'FORBIDDEN');
  const periode = perStr_(d.periode);
  if (!/^\d{4}-\d{2}$/.test(periode)) return err_('Periode file tidak terbaca (judul harus memuat "BULAN <nama bulan> <tahun>").');
  const model = loadModel_();
  const migPer = model.migrasi ? periodeOf_(model.migrasi) : '';
  if (migPer && periode > migPer) return err_('Periode ' + periodeRange_(periode).label + ' sesudah tanggal migrasi. Setoran bulan itu dicatat lewat aplikasi, bukan impor.');
  const lampArr = model.lampiran.slice();
  const byKode = {};
  lampArr.forEach(function (l) { byKode[normNama_(l.Kode)] = l; });
  const now = new Date();
  const baris = [];
  const tidakCocok = [];
  let cocok = 0;
  (d.lampiran || []).forEach(function (ls, idx) {
    const l = byKode[normNama_(ls.sheet)] || lampArr[num_(ls.urutan) - 1] || lampArr[idx];
    if (!l) { (ls.rows || []).forEach(function (r) { tidakCocok.push(str_(ls.sheet) + ': ' + str_(r.nama)); }); return; }
    const detail = function (r) {
      return { No_Urut: num_(r.no), Modal: num_(r.modal), Cicilan_SD_Bulan_Lalu: str_(r.cicilanLalu) === '' ? '' : num_(r.cicilanLalu),
        RT: str_(r.rt), RW: str_(r.rw), Jenis_Usaha: str_(r.usaha).substring(0, 100), Ket: str_(r.ket).substring(0, 100) };
    };
    const calon = model.penerima.filter(function (p) { return p.ID_Lampiran === l.ID_Lampiran; });
    const dipakai = {};
    (ls.rows || []).forEach(function (r) {
      const nn = normNama_(r.nama);
      if (!nn) return;
      let p = calon.filter(function (x) { return !dipakai[x.ID_Penerima] && normNama_(x.Nama_Penerima) === nn; })[0];
      if (!p) p = calon.filter(function (x) { return !dipakai[x.ID_Penerima] && num_(x.No_Urut) === num_(r.no) && Math.abs(num_(x.Modal) - num_(r.modal)) < 1; })[0];
      const umum = { Periode: periode, ID_Lampiran: l.ID_Lampiran, Cicilan_Bulan_Ini: num_(r.cicilanIni), Cicilan_SD_Bulan_Ini: num_(r.cicilanSD),
        Pemutihan: num_(r.pemutihan), Sumber_File: str_(d.file).substring(0, 200), Diimpor_Oleh: sess.username, Diimpor_Pada: now };
      if (!p) {
        // tetap disimpan (tanpa ID) supaya laporan bulan itu bisa dibuat ulang lengkap
        tidakCocok.push(str_(l.Kode) + ' no ' + str_(r.no) + ': ' + str_(r.nama));
        baris.push(objToRow_(SH.RIWAYAT, Object.assign(umum, detail(r), { ID_Penerima: '', Nama_Penerima: str_(r.nama).substring(0, 120) })));
        return;
      }
      dipakai[p.ID_Penerima] = true;
      cocok++;
      baris.push(objToRow_(SH.RIWAYAT, Object.assign(umum, detail(r), { ID_Penerima: p.ID_Penerima, Nama_Penerima: str_(r.nama) || str_(p.Nama_Penerima) })));
    });
  });
  if (!cocok) return err_('Tidak ada penerima yang cocok di file ' + str_(d.file) + '. Pastikan ini file laporan bulanan Dana PEM.');

  // Ganti data periode ini (tulis ulang tab sekaligus = jauh lebih cepat daripada hapus baris satu per satu).
  const sh = sheet_(SH.RIWAYAT);
  const w = HEADERS[SH.RIWAYAT].length;
  const last = sh.getLastRow();
  let sisa = [];
  if (last >= 2) {
    sisa = sh.getRange(2, 1, last - 1, w).getValues().filter(function (r) { return r.join('') !== '' && perStr_(r[0]) !== periode; });
    sh.getRange(2, 1, last - 1, w).clearContent();
  }
  const semua = sisa.concat(baris);
  sh.getRange(2, 1, semua.length, 1).setNumberFormat('@');
  semua.forEach(function (r) { r[0] = perStr_(r[0]); });
  sh.getRange(2, 1, semua.length, w).setValues(semua);

  // Ringkasan bulan (untuk grafik tren) hanya untuk bulan sebelum migrasi.
  const rk = d.rekap || {};
  let rekapDisimpan = false;
  if ((!migPer || periode < migPer) && str_(rk.modal) !== '') {
    const patch = {
      Dana_PEM: num_(rk.danaPem), Total_Modal: num_(rk.modal), Cicilan_SD_Bulan_Lalu: num_(rk.cicilanLalu), Cicilan_Bulan_Ini: num_(rk.cicilanIni),
      Total_Cicilan: num_(rk.cicilanTotal), Sisa_Cicilan: num_(rk.sisa), Pemutihan: num_(rk.pemutihan),
      Saldo_Bank_Hitung: str_(rk.saldoBank) === '' ? '' : num_(rk.saldoBank),
      Saldo_Buku_Bank: str_(rk.saldoBuku) === '' ? '' : num_(rk.saldoBuku),
      Selisih: str_(rk.saldoBank) !== '' && str_(rk.saldoBuku) !== '' ? num_(rk.saldoBank) - num_(rk.saldoBuku) : ''
    };
    if (rk.tanggal) { const tg = parseTgl_(rk.tanggal); if (tg) patch.Tanggal_Laporan = tg; }
    if (Array.isArray(rk.saldo) && rk.saldo.length) {
      patch.Rincian_Saldo = JSON.stringify({
        judul: str_(rk.judul).substring(0, 200),
        saldo: rk.saldo.slice(0, 30).map(function (x) { return { kode: str_(x.kode).substring(0, 3), uraian: str_(x.uraian).substring(0, 80), rumus: str_(x.rumus).substring(0, 30), nilai: num_(x.nilai) }; })
      });
    }
    upsertRekap_(periode, patch, sess);
    rekapDisimpan = true;
  }
  logAktivitas_(sess, 'IMPOR_RIWAYAT', periode + ' ' + str_(d.file) + ' (' + cocok + ' cocok, ' + tidakCocok.length + ' tidak cocok)', 'OK');
  return ok_({ periode: periode, label: periodeRange_(periode).label, cocok: cocok, tidakCocok: tidakCocok, rekap: rekapDisimpan },
    'Riwayat ' + periodeRange_(periode).label + ' diimpor: ' + cocok + ' penerima.');
}

/** Ringkasan riwayat yang sudah diimpor (untuk halaman Akun > Impor). */
function apiStatusImpor_() {
  const per = {};
  readTable_(SH.RIWAYAT).forEach(function (r) {
    const p = perStr_(r.Periode);
    if (!per[p]) per[p] = { periode: p, label: periodeRange_(p).label, penerima: 0, setoran: 0, file: str_(r.Sumber_File), pada: fmtWaktu_(r.Diimpor_Pada) };
    per[p].penerima++; per[p].setoran += num_(r.Cicilan_Bulan_Ini);
  });
  return Object.keys(per).sort().reverse().map(function (k) { return per[k]; });
}

/* ------------------------- laporan lengkap satu PDF ----------------------- */

/**
 * Tahap 1: siapkan data & nomor surat (nomor lama dipakai ulang bila sudah ada).
 * PDF disusun di browser (jsPDF) agar ukuran F4, orientasi campuran, dan tabel
 * "pas satu halaman" bisa diatur presisi; hasilnya dikirim balik lewat simpanLaporanLengkap.
 */
function apiSiapkanLaporanLengkap_(sess, d, hanyaBaca) {
  const periode = str_(d.periode);
  if (!/^\d{4}-\d{2}$/.test(periode)) return err_('Periode tidak valid.');
  const model = loadModel_();
  const bulanImpor = !!(model.migrasi && periode < periodeOf_(model.migrasi));
  const st = model.st;
  const rek = readRekapRow_(periode);
  const tgl = d.tanggal ? parseTgl_(d.tanggal) : (rek && rek.Tanggal_Laporan instanceof Date ? rek.Tanggal_Laporan : new Date());
  if (!tgl) return err_('Tanggal laporan tidak valid.');
  const tujuan = (Array.isArray(d.tujuan) && d.tujuan.length ? d.tujuan : str_(st.TUJUAN_SURAT_PENGANTAR).split(';')).map(str_).filter(String);
  if (d.denganSurat !== false && !tujuan.length) return err_('Daftar tujuan surat kosong. Isi TUJUAN_SURAT_PENGANTAR di tab Pengaturan.');
  let nomor, lap, patch;
  if (hanyaBaca) {
    // Untuk peran lihat-saja: tidak menulis apa pun & tidak mengambil nomor surat baru.
    lap = bulanImpor ? laporanImpor_(model, periode) : hitungLaporan_(model, periode);
    if (!lap) return err_('Bulan ' + periodeRange_(periode).label + ' belum diimpor dari Excel.');
    nomor = (rek && str_(rek.Nomor_Surat)) ||
      ('....../LPM/Tode Kisar/' + romawi_(periodeRange_(periode).bulan) + '/' + periodeRange_(periode).tahun);
    return ok_({
      lap: lap, nomorSurat: nomor, tanggalISO: fmtISO_(tgl), tanggalPanjang: tglPanjang_(tgl), tujuan: tujuan,
      lembaga: infoLembaga_(st)
    }, 'Data laporan ' + periodeRange_(periode).label);
  }
  if (bulanImpor) {
    // Bulan lama (data impor Excel): jangan ambil nomor baru dari penomoran tahun berjalan.
    lap = laporanImpor_(model, periode);
    if (!lap) return err_('Bulan ' + periodeRange_(periode).label + ' belum diimpor dari Excel.');
    nomor = str_(d.nomorManual) || (rek ? str_(rek.Nomor_Surat) : '') ||
      ('....../LPM/Tode Kisar/' + romawi_(periodeRange_(periode).bulan) + '/' + periodeRange_(periode).tahun);
    patch = { Tanggal_Laporan: tgl };
    if (str_(d.nomorManual)) patch.Nomor_Surat = str_(d.nomorManual);
  } else {
    nomor = rek && str_(rek.Nomor_Surat) && !d.nomorBaru ? str_(rek.Nomor_Surat) : nextNomorSurat_('SURAT', tgl);
    lap = hitungLaporan_(model, periode);
    patch = snapshotRekap_(lap);
    patch.Nomor_Surat = nomor;
    patch.Tanggal_Laporan = tgl;
  }
  upsertRekap_(periode, patch, sess);
  return ok_({
    lap: lap, nomorSurat: nomor, tanggalISO: fmtISO_(tgl), tanggalPanjang: tglPanjang_(tgl), tujuan: tujuan,
    lembaga: infoLembaga_(st)
  }, 'Nomor surat ' + nomor);
}

/** Tahap 2: simpan PDF gabungan (base64) ke arsip Drive + catat di Rekap_Bulanan & Log_Surat. */
function apiSimpanLaporanLengkap_(sess, d) {
  const periode = str_(d.periode);
  if (!/^\d{4}-\d{2}$/.test(periode)) return err_('Periode tidak valid.');
  const b64 = str_(d.pdfBase64).replace(/^data:application\/pdf;[^,]*,/, '');
  if (!b64) return err_('File PDF kosong.');
  if (b64.length > 30 * 1024 * 1024) return err_('File PDF terlalu besar (maks ~20 MB).');
  const bytes = Utilities.base64Decode(b64);
  if (String.fromCharCode.apply(null, bytes.slice(0, 4).map(function (x) { return x < 0 ? x + 256 : x; })) !== '%PDF') return err_('Data yang dikirim bukan PDF.');
  const rg = periodeRange_(periode);
  const nama = 'Laporan Lengkap Dana PEM Kel Tode Kisar ' + rg.label + '.pdf';
  const folder = folderArsip_(rg.start, 'Laporan');
  const pdf = folder.createFile(Utilities.newBlob(bytes, 'application/pdf', nama));
  if (CONFIG.PDF_PUBLIK) {
    try { pdf.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (ex) { console.warn('Gagal set sharing PDF: ' + ex); }
  }
  const rek = readRekapRow_(periode);
  const nomor = rek ? str_(rek.Nomor_Surat) : '';
  upsertRekap_(periode, { Link_PDF_Laporan: pdf.getUrl(), Link_PDF_Surat: pdf.getUrl() }, sess);
  appendObj_(SH.SURAT, {
    ID_Surat: Utilities.getUuid(), Nomor_Surat: nomor, Tanggal_Surat: rek && rek.Tanggal_Laporan instanceof Date ? rek.Tanggal_Laporan : new Date(),
    Jenis_Dokumen: 'LAPORAN_LENGKAP', Ref_ID: periode, Perihal: 'Cover, Surat Pengantar & Laporan Dana PEM Bulan ' + rg.label,
    Nama_Tujuan: str_(d.tujuan), Nominal: num_(d.saldoBank) || '', Nama_File: nama, Link_PDF: pdf.getUrl(), ID_File: pdf.getId(),
    Dibuat_Oleh: sess.username, Dibuat_Pada: new Date()
  });
  logAktivitas_(sess, 'LAPORAN_LENGKAP', periode + ' -> ' + nama, 'OK');
  return ok_({ url: pdf.getUrl(), id: pdf.getId(), nama: nama, nomorSurat: nomor }, 'Laporan lengkap ' + rg.label + ' tersimpan di arsip Drive.');
}
