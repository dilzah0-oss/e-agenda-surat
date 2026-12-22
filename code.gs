/**
 * E-AGENDA SURAT - Backend (Google Apps Script)
 * Surat masuk, surat keluar, dan undangan disimpan di Google Sheets.
 * Bukti scan disimpan di Google Drive.
 */

// =============================================================================
// KONFIGURASI
// =============================================================================

// AKUN LOGIN: ganti password sebelum dipakai. Boleh tambah akun lain.
const AKUN = [
  { username: 'admin', password: 'GANTI-PASSWORD', nama: 'Administrator' }
];

const TZ = Session.getScriptTimeZone() || 'Asia/Makassar';
const SCAN_FOLDER_NAME = 'E-Agenda Scan Bukti Fisik';
const MAX_SCAN_BYTES = 8 * 1024 * 1024; // 8 MB
const ALLOWED_MIME = ['application/pdf', 'image/jpeg', 'image/png', 'image/webp'];
const SCAN_COLUMNS = ['Bukti Scan URL', 'Bukti Scan Nama'];

const SCHEMA = {
  masuk: {
    sheet: 'Surat Masuk',
    headers: [
      'No Urut', 'Tanggal Surat', 'No Surat', 'Instansi Pengirim', 'Tanggal Terima',
      'Jenis Naskah', 'Perihal', 'Diteruskan Kepada', 'Instruksi', 'Tanggal Disposisi',
      'Status Disposisi', 'Keterangan', 'Bukti Scan URL', 'Bukti Scan Nama', 'ID'
    ],
    dates: ['Tanggal Surat', 'Tanggal Terima', 'Tanggal Disposisi'],
    defaults: { 'Status Disposisi': 'Belum Didisposisi' }
  },
  keluar: {
    sheet: 'Surat Keluar',
    headers: [
      'No Urut', 'Alamat Penerima', 'Tanggal', 'Jenis Naskah', 'Perihal',
      'No Petunjuk', 'Bukti Scan URL', 'Bukti Scan Nama', 'ID'
    ],
    dates: ['Tanggal'],
    defaults: {}
  },
  undangan: {
    sheet: 'Undangan',
    headers: [
      'No Urut', 'Tanggal Surat', 'No Surat', 'Instansi Pengirim', 'Tanggal Terima',
      'Jenis Naskah', 'Perihal', 'Tanggal Acara', 'Pukul', 'Tempat', 'Keterangan',
      'Bukti Scan URL', 'Bukti Scan Nama', 'ID'
    ],
    dates: ['Tanggal Surat', 'Tanggal Terima', 'Tanggal Acara'],
    defaults: {}
  }
};

const LAPORAN_SECTIONS = [
  { type: 'masuk',    judul: 'Surat Masuk',  dateCol: 'Tanggal Terima' },
  { type: 'keluar',   judul: 'Surat Keluar', dateCol: 'Tanggal' },
  { type: 'undangan', judul: 'Undangan',     dateCol: 'Tanggal Terima' }
];

// =============================================================================
// HELPER
// =============================================================================

const fmt_ = (date, pattern) => Utilities.formatDate(date, TZ, pattern);
const str_ = v => String(v || '');
const normalize_ = v => str_(v).trim().toLowerCase();
const toDmy_ = ymd => String(ymd).split('-').reverse().join('-'); // 2026-12-21 -> 21-12-2026

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    return fn();
  } finally {
    lock.releaseLock();
  }
}

function styleHeader_(range) {
  return range.setFontWeight('bold').setBackground('#10233F').setFontColor('#ffffff');
}

// =============================================================================
// WEB APP, LOGIN, TAUTAN TERKAIT
// =============================================================================

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('E-Agenda Surat Cipta Karya')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/** Dipanggil dari Index.html saat klik Masuk. */
function login(username, password) {
  const u = AKUN.find(a =>
    normalize_(a.username) === normalize_(username) && a.password === String(password)
  );
  if (!u) throw new Error('Username atau password salah.');
  if (u.password === 'GANTI-PASSWORD') {
    throw new Error('Password masih bawaan. Ganti dulu di bagian AKUN pada Code.gs, lalu deploy ulang.');
  }
  return { nama: u.nama };
}

/** Tautan terkait untuk panel di menu utama dan sidebar. */
function getLinks() {
  return {
    sheet: SpreadsheetApp.getActiveSpreadsheet().getUrl(),
    drive: 'https://drive.google.com/drive/my-drive',
    editor: 'https://script.google.com/home/projects/' + ScriptApp.getScriptId() + '/edit'
  };
}

// =============================================================================
// UPLOAD BUKTI SCAN (GOOGLE DRIVE)
// =============================================================================

function getScanFolder_() {
  const it = DriveApp.getFoldersByName(SCAN_FOLDER_NAME);
  return it.hasNext() ? it.next() : DriveApp.createFolder(SCAN_FOLDER_NAME);
}

function uploadScanFile(fileObj) {
  if (!fileObj || !fileObj.base64 || !fileObj.name) throw new Error('File scan tidak valid.');

  const mime = fileObj.mimeType || 'application/octet-stream';
  if (!ALLOWED_MIME.includes(mime)) throw new Error('Format file harus PDF, JPG, PNG, atau WEBP.');

  const bytes = Utilities.base64Decode(fileObj.base64);
  if (bytes.length > MAX_SCAN_BYTES) throw new Error('Ukuran file maksimal 8 MB.');

  const safeName = fmt_(new Date(), 'yyyyMMdd-HHmmss') + '_' +
    String(fileObj.name).replace(/[^a-zA-Z0-9._-]/g, '_');

  const file = getScanFolder_().createFile(Utilities.newBlob(bytes, mime, safeName));
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

  return { url: file.getUrl(), name: file.getName() };
}

// =============================================================================
// SHEET
// =============================================================================

/** Ambil sheet sesuai jenis. Dibuat otomatis kalau belum ada. */
function getSheet_(type) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const cfg = SCHEMA[type];
  let sh = ss.getSheetByName(cfg.sheet);

  // Header tidak cocok dengan skema -> arsipkan sheet lama, buat yang baru
  if (sh && sh.getLastRow() > 0 && !headerMatches_(sh, cfg)) {
    sh.setName(`${cfg.sheet} (lama ${fmt_(new Date(), 'ddMMyy-HHmm')})`);
    sh = null;
  }

  if (!sh) sh = ss.insertSheet(cfg.sheet);
  if (sh.getLastRow() === 0) setupSheet_(sh, cfg);
  return sh;
}

function headerMatches_(sh, cfg) {
  const current = sh.getRange(1, 1, 1, cfg.headers.length).getValues()[0];
  return current.join('|') === cfg.headers.join('|');
}

function setupSheet_(sh, cfg) {
  const n = cfg.headers.length;
  const rows = sh.getMaxRows() - 1;
  const formats = cfg.headers.map(h =>
    cfg.dates.includes(h) ? 'dd-MM-yyyy' : (h === 'No Urut' ? '0' : '@')
  );

  sh.getRange(2, 1, rows, n).setNumberFormats(Array(rows).fill(formats));
  styleHeader_(sh.getRange(1, 1, 1, n).setValues([cfg.headers]));
  sh.setFrozenRows(1);
  sh.hideColumns(n); // kolom ID disembunyikan
}

// =============================================================================
// CRUD
// =============================================================================

/** Ubah data dari form (objek per header) menjadi satu baris sheet. */
function toRow_(cfg, data, noUrut, id, existingRow) {
  return cfg.headers.map((h, i) => {
    if (h === 'No Urut') return noUrut;
    if (h === 'ID') return id;

    let v = data[h] == null ? '' : String(data[h]).trim();

    // Saat edit: pertahankan bukti scan lama kalau tidak diganti
    if (!v && existingRow && SCAN_COLUMNS.includes(h)) v = existingRow[i] || '';
    if (!v && cfg.defaults[h]) v = cfg.defaults[h];

    if (cfg.dates.includes(h)) return v ? Utilities.parseDate(v, TZ, 'yyyy-MM-dd') : '';
    return v;
  });
}

function findRow_(sh, cfg, id) {
  const last = sh.getLastRow();
  if (last >= 2) {
    const ids = sh.getRange(2, cfg.headers.length, last - 1, 1).getValues();
    const idx = ids.findIndex(r => r[0] === id);
    if (idx > -1) return idx + 2;
  }
  throw new Error('Data tidak ditemukan (mungkin sudah dihapus).');
}

/** Isi ulang kolom No Urut menjadi 1..N setelah ada baris yang dihapus. */
function renumber_(sh) {
  const count = sh.getLastRow() - 1;
  if (count < 1) return;
  sh.getRange(2, 1, count, 1).setValues(Array.from({ length: count }, (_, i) => [i + 1]));
}

/** Ambil semua data satu jenis, terbaru di atas. */
function listRecords(type) {
  const cfg = SCHEMA[type];
  const sh = getSheet_(type);
  const last = sh.getLastRow();
  if (last < 2) return [];

  return sh.getRange(2, 1, last - 1, cfg.headers.length).getValues()
    .map(row => Object.fromEntries(
      cfg.headers.map((h, i) => [h, row[i] instanceof Date ? fmt_(row[i], 'yyyy-MM-dd') : row[i]])
    ))
    .reverse();
}

function addRecord(type, data) {
  return withLock_(() => {
    const cfg = SCHEMA[type];
    const sh = getSheet_(type);
    const noUrut = sh.getLastRow(); // baris 1 = header, jadi data pertama bernomor 1
    const id = Utilities.getUuid();
    sh.appendRow(toRow_(cfg, data, noUrut, id));
    return { noUrut, id };
  });
}

function updateRecord(type, id, data) {
  return withLock_(() => {
    const cfg = SCHEMA[type];
    const sh = getSheet_(type);
    const range = sh.getRange(findRow_(sh, cfg, id), 1, 1, cfg.headers.length);
    const existing = range.getValues()[0];
    range.setValues([toRow_(cfg, data, existing[0], id, existing)]);
    return true;
  });
}

function deleteRecord(type, id) {
  return withLock_(() => {
    const cfg = SCHEMA[type];
    const sh = getSheet_(type);
    sh.deleteRow(findRow_(sh, cfg, id));
    renumber_(sh);
    return true;
  });
}

/** Cek apakah No Surat sudah pernah dicatat. Mengembalikan data duplikat atau null. */
function cekDuplikat(type, noSurat, excludeId) {
  const target = normalize_(noSurat);
  if (!target) return null;

  const hit = listRecords(type).find(r =>
    r.ID !== excludeId && normalize_(r['No Surat']) === target
  );
  return hit
    ? { perihal: hit['Perihal'], instansi: hit['Instansi Pengirim'], noUrut: hit['No Urut'] }
    : null;
}

// =============================================================================
// BERANDA & AGENDA KEGIATAN
// =============================================================================

function getDashboardStats() {
  const now = new Date();
  const ym = fmt_(now, 'yyyy-MM');
  const hari = fmt_(now, 'yyyy-MM-dd');

  const masuk = listRecords('masuk');
  const keluar = listRecords('keluar');
  const undangan = listRecords('undangan');

  const countStatus = status => masuk.filter(r => r['Status Disposisi'] === status).length;
  const countThisMonth = (rows, col) => rows.filter(r => str_(r[col]).startsWith(ym)).length;

  // Agenda kegiatan diambil dari tanggal acara pada undangan
  const agendaKegiatan = undangan
    .map(r => ({
      id: r.ID,
      tanggalAcara: str_(r['Tanggal Acara']),
      pukul: str_(r['Pukul']),
      tempat: str_(r['Tempat']),
      instansi: str_(r['Instansi Pengirim']),
      noSurat: str_(r['No Surat']),
      jenisNaskah: str_(r['Jenis Naskah']),
      perihal: str_(r['Perihal']),
      buktiUrl: str_(r['Bukti Scan URL'])
    }))
    .sort((a, b) => a.tanggalAcara.localeCompare(b.tanggalAcara));

  return {
    totalMasuk: masuk.length,
    totalKeluar: keluar.length,
    totalUndangan: undangan.length,
    belumDisposisi: countStatus('Belum Didisposisi'),
    disposisiDiproses: countStatus('Diproses'),
    undanganMendatang: agendaKegiatan.filter(a => a.tanggalAcara >= hari).length,
    masukBulanIni: countThisMonth(masuk, 'Tanggal Terima'),
    keluarBulanIni: countThisMonth(keluar, 'Tanggal'),
    undanganBulanIni: countThisMonth(undangan, 'Tanggal Terima'),
    agendaKegiatan,
    hariIni: hari
  };
}

// =============================================================================
// LAPORAN BULANAN
// =============================================================================

function generateLaporan(bulan, tahun) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ym = `${tahun}-${String(bulan).padStart(2, '0')}`;

  const old = ss.getSheetByName('Rekap ' + ym);
  if (old) ss.deleteSheet(old);
  const sh = ss.insertSheet('Rekap ' + ym);

  const total = {};
  let row = 1;
  let maxCols = 0;

  LAPORAN_SECTIONS.forEach(({ type, judul, dateCol }) => {
    const cfg = SCHEMA[type];
    const cols = cfg.headers.slice(0, -1); // tanpa kolom ID

    const rows = listRecords(type).reverse() // urut dari terlama
      .filter(r => str_(r[dateCol]).startsWith(ym))
      .map(r => cols.map(h => (cfg.dates.includes(h) && r[h]) ? toDmy_(r[h]) : r[h]));

    sh.getRange(row, 1).setValue(`Rekap ${judul} - ${ym}`).setFontWeight('bold').setFontSize(13);
    styleHeader_(sh.getRange(row + 1, 1, 1, cols.length).setValues([cols]));
    if (rows.length) {
      sh.getRange(row + 2, 1, rows.length, cols.length).setNumberFormat('@').setValues(rows);
    }

    total[type] = rows.length;
    maxCols = Math.max(maxCols, cols.length);
    row += rows.length + 4;
  });

  sh.autoResizeColumns(1, maxCols);

  return {
    url: ss.getUrl() + '#gid=' + sh.getSheetId(),
    totalMasuk: total.masuk,
    totalKeluar: total.keluar,
    totalUndangan: total.undangan
  };
}
