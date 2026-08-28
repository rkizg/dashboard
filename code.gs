/**
 * ============================================
 * SCRIPT GOOGLE APPS SCRIPT (code.gs)
 * ERP Jahit - Ngide-Gem
 * Spreadsheet: BIGDATAAPP
 * ============================================
 */

// ==========================================
// UTILITAS UMUM
// ==========================================

var ID_MONTHS = ['Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni',
  'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'];

// --- Keamanan, cache, respons API ---
// Deploy Web App: Execute as Me + Who has access: Anyone with Google account (BUKAN anonymous).
// Semua endpoint baca/tulis dicek via assertAuthorized_ (runPublicRead_ / runWithScriptLock_).
// Ganti ['*'] dengan daftar email Google yang boleh akses (baca + tulis), contoh:
// ['aarizkiagustian@gmail.com', 'lutfikun25@gmail.com', 'siskatriazizah@gmail.com']
var ALLOWED_USERS = ['*'];

var CACHE_TTL_SECONDS = 120;
var SHEET_CACHE_KEYS_ = {
  DATA_PROSES: 'sheet_data_proses_v1',
  MASTER_HPP: 'sheet_master_hpp_v1',
  PERSONIL: 'sheet_personil_v1',
  HELPER: 'sheet_helper_parsed_v2',
  GAJI: 'sheet_gaji_master_v1'
};
var STRING_LIMIT_NAMA = 200;
var STRING_LIMIT_KETERANGAN = 500;
var STRING_LIMIT_ALAMAT = 300;
var SHEET_FMT_RUPIAH = '"Rp"#,##0';
var SHEET_FMT_DECIMAL = '#,##0.##';
var SPREADSHEET_ID = '1Zn05530M66OgYb2w-PqixDA58Rgq01Iovfs2VYjSUMM';

var TX_ID_COL_ = {
  KASBON: 8,
  ARUS_KAS: 8,
  BIAYA_OPS: 6,
  PEMBELIAN_BB: 11
};

function getAppSpreadsheet_() {
  var active = SpreadsheetApp.getActiveSpreadsheet();
  try {
    if (active && active.getId && active.getId() === SPREADSHEET_ID) return active;
  } catch (ignore) {}
  return SpreadsheetApp.openById(SPREADSHEET_ID);
}

// VOID / AUDIT — status pembatalan transaksi keuangan (soft delete)
var AUDIT_STATUS_ACTIVE_ = 'AKTIF';
var AUDIT_STATUS_VOID_ = 'VOID';

// SOURCE TRANSACTION — tipe sumber untuk jurnal Arus Kas terintegrasi
var SOURCE_TYPE_ = {
  KASBON: 'KASBON',
  BIAYA_OPS: 'BIAYA_OPS',
  PEMBELIAN_BB: 'PEMBELIAN_BB',
  MANUAL: 'MANUAL',
  TRANSFER_INTERNAL: 'TRANSFER_INTERNAL',
  PRODUKSI: 'PRODUKSI',
  PENGGAJIAN: 'PENGGAJIAN',
  PEMBAYARAN_SUPPLIER: 'PEMBAYARAN_SUPPLIER'
};

// PAYROLL TYPE SEGREGATION — Tipe Kerja yang diperbolehkan di sheet PERSONIL
var TIPE_KERJA_ALLOWED_ = ['Penjahit Borongan', 'Karyawan Tetap', 'Part Time', 'Manajemen'];

// JURNAL STOCK — Movement Reason: alasan wajib untuk setiap entri Jurnal Stock baru
var ALLOWED_MOVEMENT_REASONS_ = [
  'Pemakaian Produksi', 'Koreksi Opname', 'Barang Rusak',
  'Retur Supplier', 'Bonus Supplier', 'Koreksi Manual', 'Lain-lain'
];
var FORBIDDEN_MOVEMENT_REASONS_ = ['Pembelian', 'Pembelian Bahan Baku'];

// GUARD VALIDATOR — kategori yang diperbolehkan untuk input manual Arus Kas
var ALLOWED_MANUAL_ARUS_KAS_CATEGORIES_ = [
  'Modal Masuk', 'Prive / Ambil Owner', 'Transfer Internal',
  'Refund / Pengembalian Dana', 'Koreksi Saldo',
  'Penjualan Manual / Cash Sale', 'Lain-lain Manual'
];

// GUARD VALIDATOR — keyword rules: jika ditemukan dalam kategori/keterangan, tolak dan arahkan ke modul terkait
var FORBIDDEN_KEYWORD_RULES_ = [
  { keywords: ['beli kain', 'bahan', 'dacron', 'plastik', 'packing'], module: 'Pembelian Bahan Baku' },
  { keywords: ['kasbon', 'pinjam', 'bayar kasbon'], module: 'Kasbon' },
  { keywords: ['listrik', 'bensin', 'makan', 'operasional'], module: 'Biaya Operasional' },
  { keywords: ['gaji', 'upah', 'payroll'], module: 'Finalisasi Gaji' }
];

/**
 * GUARD VALIDATOR — cek apakah kategori TIDAK termasuk dalam daftar yang diperbolehkan untuk input manual.
 * @param {string} kategori
 * @returns {boolean} true jika kategori TIDAK diperbolehkan (forbidden)
 */
function isForbiddenManualArusKasCategory_(kategori) {
  var kat = kategori ? kategori.toString().trim().toLowerCase() : '';
  if (!kat) return true;
  for (var i = 0; i < ALLOWED_MANUAL_ARUS_KAS_CATEGORIES_.length; i++) {
    if (kat === ALLOWED_MANUAL_ARUS_KAS_CATEGORIES_[i].toLowerCase()) return false;
  }
  return true;
}

/**
 * GUARD VALIDATOR — cek keyword di kategori dan keterangan, kembalikan nama modul jika cocok.
 * @param {string} kategori
 * @param {string} keterangan
 * @returns {string} nama modul target jika keyword match, '' jika diperbolehkan
 */
function inferManualArusKasGuard_(kategori, keterangan) {
  var katLower = kategori ? kategori.toString().trim().toLowerCase() : '';
  var ketLower = keterangan ? keterangan.toString().trim().toLowerCase() : '';
  var combined = katLower + ' ' + ketLower;
  for (var i = 0; i < FORBIDDEN_KEYWORD_RULES_.length; i++) {
    var rule = FORBIDDEN_KEYWORD_RULES_[i];
    for (var j = 0; j < rule.keywords.length; j++) {
      if (combined.indexOf(rule.keywords[j].toLowerCase()) >= 0) {
        return rule.module;
      }
    }
  }
  return '';
}

/**
 * GUARD VALIDATOR — validasi lengkap payload manual Arus Kas.
 * Keyword check (criteria 2-5) prioritas lebih tinggi dari category allowlist (criterion 1).
 * @param {object} payload - { kategori, keterangan }
 * @returns {{ valid: boolean, message: string }}
 */
function validateManualArusKasPayload_(payload) {
  payload = payload || {};
  var kategori = payload.kategori ? payload.kategori.toString().trim() : '';
  var keterangan = payload.keterangan ? payload.keterangan.toString().trim() : '';

  // Keyword check takes priority (criteria 2-5)
  var guardModule = inferManualArusKasGuard_(kategori, keterangan);
  if (guardModule) {
    var moduleMessages = {
      'Pembelian Bahan Baku': 'Transaksi ini termasuk Pembelian Bahan Baku. Silakan input dari menu Pembelian BB.',
      'Kasbon': 'Transaksi ini termasuk Kasbon. Silakan input dari menu Kasbon.',
      'Biaya Operasional': 'Transaksi ini termasuk Biaya Operasional. Silakan input dari menu Biaya Operasional.',
      'Finalisasi Gaji': 'Transaksi ini termasuk Penggajian. Silakan input dari menu Finalisasi Gaji.'
    };
    return { valid: false, message: moduleMessages[guardModule] || 'Transaksi ini termasuk ' + guardModule + '.' };
  }

  // Category allowlist check (criterion 1)
  if (isForbiddenManualArusKasCategory_(kategori)) {
    return { valid: false, message: "Kategori '" + kategori + "' tidak diperbolehkan untuk input manual." };
  }

  return { valid: true, message: '' };
}

/**
 * BUSINESS FLOW GUARD — public wrapper untuk google.script.run dari index.html.
 * Jangan panggil fungsi berakhiran underscore langsung dari client.
 */
function validateManualArusKasPayload(payload) {
  return validateManualArusKasPayload_(payload);
}

function findColumnByHeader_(sheet, headerNames) {
  if (!sheet) return 0;
  var lastCol = Math.max(sheet.getLastColumn(), 1);
  var headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  for (var c = 0; c < headers.length; c++) {
    var h = headers[c] ? headers[c].toString().trim().toLowerCase() : '';
    for (var n = 0; n < headerNames.length; n++) {
      if (h === headerNames[n].toLowerCase()) return c + 1;
    }
  }
  return 0;
}

function ensureColumnByHeader_(sheet, headerLabel) {
  var col = findColumnByHeader_(sheet, [headerLabel]);
  if (col) return col;
  var newCol = Math.max(sheet.getLastColumn(), 1) + 1;
  sheet.getRange(1, newCol).setValue(headerLabel);
  return newCol;
}

// VOID / AUDIT — pastikan kolom Status, Void At, Void Reason ada di sheet
function ensureAuditColumns_(sheet) {
  if (!sheet) return { statusCol: -1, voidAtCol: -1, voidReasonCol: -1 };
  return {
    statusCol: ensureColumnByHeader_(sheet, 'Status') - 1,
    voidAtCol: ensureColumnByHeader_(sheet, 'Void At') - 1,
    voidReasonCol: ensureColumnByHeader_(sheet, 'Void Reason') - 1
  };
}

function isRowVoid_(row, layout) {
  if (!row || !layout || layout.statusCol === undefined || layout.statusCol < 0) return false;
  var status = row[layout.statusCol];
  if (!status) return false;
  return status.toString().trim().toUpperCase() === AUDIT_STATUS_VOID_;
}

function markRowVoid_(sheet, rowIndex, reason, layout) {
  if (!sheet || !rowIndex || rowIndex < 2) return;
  layout = layout || ensureAuditColumns_(sheet);
  if (layout.statusCol < 0) layout = ensureAuditColumns_(sheet);
  var tz = Session.getScriptTimeZone();
  var now = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss');
  sheet.getRange(rowIndex, layout.statusCol + 1).setValue(AUDIT_STATUS_VOID_);
  sheet.getRange(rowIndex, layout.voidAtCol + 1).setValue(now);
  sheet.getRange(rowIndex, layout.voidReasonCol + 1).setValue(reason || 'Dibatalkan');
}

function resolveSourceTypeFromRefId_(refId) {
  var prefix = linkedRefPrefix_(refId);
  if (prefix === 'KB') return SOURCE_TYPE_.KASBON;
  if (prefix === 'BO') return SOURCE_TYPE_.BIAYA_OPS;
  if (prefix === 'PB') return SOURCE_TYPE_.PEMBELIAN_BB;
  if (prefix === 'TF') return SOURCE_TYPE_.TRANSFER_INTERNAL;
  if (prefix === 'PR' || prefix === 'PRD') return SOURCE_TYPE_.PRODUKSI;
  if (prefix === 'PA' || prefix === 'PAY') return SOURCE_TYPE_.PENGGAJIAN;
  if (prefix === 'PS') return SOURCE_TYPE_.PEMBAYARAN_SUPPLIER;
  return '';
}

function resolveSourceTypeLabelForError_(sourceType) {
  if (sourceType === SOURCE_TYPE_.KASBON) return 'Kasbon';
  if (sourceType === SOURCE_TYPE_.BIAYA_OPS) return 'Biaya Ops';
  if (sourceType === SOURCE_TYPE_.PEMBELIAN_BB) return 'Pembelian BB';
  if (sourceType === SOURCE_TYPE_.TRANSFER_INTERNAL) return 'Transfer Internal';
  if (sourceType === SOURCE_TYPE_.PRODUKSI) return 'Produksi';
  if (sourceType === SOURCE_TYPE_.PENGGAJIAN) return 'Penggajian';
  if (sourceType === SOURCE_TYPE_.PEMBAYARAN_SUPPLIER) return 'Pembayaran Supplier';
  return 'data sumber';
}

function isIntegratedArusKasEntry_(entry) {
  if (!entry) return false;
  if (entry.sourceId) return true;
  if (entry.sourceType && entry.sourceType !== SOURCE_TYPE_.MANUAL) return true;
  return !!extractLinkedRefId_(entry.keterangan || ''); // LEGACY REF SUPPORT
}

function generateTransactionId_(prefix) {
  prefix = prefix || 'TX';
  return prefix + '-' + new Date().getTime().toString(36) + '-' +
    Math.floor(Math.random() * 1679616).toString(36);
}

function ensureTransactionIdHeader_(sheet, idCol) {
  if (!sheet || !idCol) return;
  var header = sheet.getRange(1, idCol).getValue();
  if (!header || header.toString().trim().toLowerCase() !== 'id') {
    sheet.getRange(1, idCol).setValue('ID');
  }
}

function readRowStableId_(row, idCol, rowIndex, prefix) {
  var raw = row && row.length >= idCol ? row[idCol - 1] : '';
  var id = raw !== null && raw !== undefined ? String(raw).trim() : '';
  if (id) return id;
  return prefix + '-LEGACY-' + rowIndex;
}

function appendLinkedRef_(keterangan, refId) {
  if (!refId) return keterangan ? keterangan.toString().trim() : '';
  var ket = keterangan ? keterangan.toString().trim() : '';
  var token = 'ref:' + refId;
  if (ket.indexOf(token) >= 0) return ket;
  return ket ? (ket + ' · ' + token) : token;
}

function extractLinkedRefId_(keterangan) {
  if (!keterangan) return '';
  var m = keterangan.toString().match(/\s*·\s*ref:([A-Z]{2,3}-[a-z0-9-]+)/i);
  if (m) return m[1];
  m = keterangan.toString().match(/^ref:([A-Z]{2,3}-[a-z0-9-]+)/i);
  return m ? m[1] : '';
}

function stripLinkedRefFromKeterangan_(keterangan) {
  if (!keterangan) return '';
  return keterangan.toString().replace(/\s*·\s*ref:[A-Z]{2,3}-[a-z0-9-]+/gi, '').trim();
}

function linkedRefPrefix_(refId) {
  if (!refId) return '';
  var m = refId.toString().match(/^([A-Z]{2,3})-/);
  return m ? m[1] : '';
}

function getKasbonSheetColCount_(sheet) {
  return Math.max(sheet ? sheet.getLastColumn() : 0, 16, TX_ID_COL_.KASBON);
}

function getKasbonExtendedLayout_(sheet) {
  if (!sheet) return ensureAuditColumns_(null);
  ensureKasbonSheetHeaders(sheet);
  return ensureAuditColumns_(sheet);
}

/**
 * LEGACY COMPATIBILITY — Loan ID sintetis untuk pinjaman lama tanpa kolom Loan ID.
 */
function buildLegacyKasbonLoanId_(entry) {
  var nama = (entry && entry.pegawai ? entry.pegawai : 'unknown').toString().trim().replace(/\s+/g, '_');
  var tanggal = entry && entry.tanggal ? entry.tanggal.toString().replace(/-/g, '') : '';
  if (!tanggal && entry && entry.rowIndex) tanggal = String(entry.rowIndex);
  return 'LEGACY-' + nama + '-' + tanggal;
}

function getEffectiveKasbonLoanId_(entry) {
  if (!entry) return '';
  if (entry.loanId) return entry.loanId;
  if (entry.aksi === 'Pinjaman') return buildLegacyKasbonLoanId_(entry);
  return '';
}

function getKasbonMetaLayout_(sheet) {
  if (!sheet) {
    return {
      sourceTypeCol: -1,
      sourceIdCol: -1,
      paymentMethodCol: -1,
      postToArusKasCol: -1
    };
  }
  ensureKasbonSheetHeaders(sheet);
  return {
    sourceTypeCol: findColumnByHeader_(sheet, ['Source Type']) - 1,
    sourceIdCol: findColumnByHeader_(sheet, ['Source ID']) - 1,
    paymentMethodCol: findColumnByHeader_(sheet, ['Payment Method']) - 1,
    postToArusKasCol: findColumnByHeader_(sheet, ['Post To Arus Kas']) - 1
  };
}

function findTransactionRowById_(sheet, idCol, idOrLegacy) {
  if (!sheet || idOrLegacy === null || idOrLegacy === undefined) return 0;
  var target = String(idOrLegacy).trim();
  if (!target) return 0;

  var legacyMatch = target.match(/-LEGACY-(\d+)$/);
  if (legacyMatch) {
    var legacyIdx = parseInt(legacyMatch[1], 10);
    if (!isNaN(legacyIdx) && legacyIdx >= 2 && legacyIdx <= sheet.getLastRow()) return legacyIdx;
  }
  if (/^\d+$/.test(target)) {
    var numIdx = parseInt(target, 10);
    if (!isNaN(numIdx) && numIdx >= 2 && numIdx <= sheet.getLastRow()) return numIdx;
  }

  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return 0;
  ensureTransactionIdHeader_(sheet, idCol);
  var ids = sheet.getRange(2, idCol, lastRow - 1, 1).getValues();
  for (var i = 0; i < ids.length; i++) {
    if (String(ids[i][0]).trim() === target) return i + 2;
  }
  return 0;
}

function backfillMissingTransactionIds_(sheet, idCol, prefix) {
  if (!sheet) return;
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return;
  ensureTransactionIdHeader_(sheet, idCol);
  var ids = sheet.getRange(2, idCol, lastRow - 1, 1).getValues();
  var updates = false;
  for (var i = 0; i < ids.length; i++) {
    if (ids[i][0] !== null && ids[i][0] !== undefined && String(ids[i][0]).trim() !== '') continue;
    sheet.getRange(i + 2, idCol).setValue(generateTransactionId_(prefix));
    updates = true;
  }
  if (updates) SpreadsheetApp.flush();
}

function normalizeServerListFilter_(filterPayload) {
  var f = filterPayload;
  if (f === undefined || f === null || f === '') f = {};
  if (typeof f === 'string') {
    try { f = JSON.parse(f); } catch (e) { f = {}; }
  }
  var startDate = null;
  var endDate = null;
  if (f.startDate) {
    startDate = parseSheetDate(f.startDate) || parseSheetDate(f.startDate + 'T00:00:00');
    if (startDate) {
      startDate = new Date(startDate.getFullYear(), startDate.getMonth(), startDate.getDate());
    }
  }
  if (f.endDate) {
    endDate = parseSheetDate(f.endDate) || parseSheetDate(f.endDate + 'T00:00:00');
    if (endDate) {
      endDate = new Date(endDate.getFullYear(), endDate.getMonth(), endDate.getDate(), 23, 59, 59, 999);
    }
  }
  return {
    startDate: startDate,
    endDate: endDate,
    kategori: f.kategori ? String(f.kategori).trim() : 'ALL',
    supplier: f.supplier ? String(f.supplier).trim() : 'ALL',
    metodeBayar: f.metodeBayar ? String(f.metodeBayar).trim() : 'ALL',
    jenis: f.jenis ? String(f.jenis).trim() : 'ALL',
    sortAsc: f.sortAsc === true || f.sortAsc === 'true'
  };
}

function matchesServerDateFilter_(tanggalVal, filter) {
  if (!filter || (!filter.startDate && !filter.endDate)) return true;
  var d = parseSheetDate(tanggalVal);
  if (!d || isNaN(d.getTime())) return false;
  if (filter.startDate && d < filter.startDate) return false;
  if (filter.endDate && d > filter.endDate) return false;
  return true;
}

function assertAuthorized_() {
  if (!ALLOWED_USERS || !ALLOWED_USERS.length) return;
  if (ALLOWED_USERS.indexOf('*') >= 0) return;

  var email = getActiveUserEmail_();
  if (!email) {
    throw new Error('Akses ditolak. Buka Web App dengan akun Google yang terdaftar di ALLOWED_USERS.');
  }

  var allowed = false;
  for (var i = 0; i < ALLOWED_USERS.length; i++) {
    if (ALLOWED_USERS[i].toString().trim().toLowerCase() === email) {
      allowed = true;
      break;
    }
  }
  if (!allowed) {
    throw new Error('Akses ditolak untuk ' + email + '. Tambahkan email ini ke ALLOWED_USERS di code.gs.');
  }
}

function getActiveUserEmail_() {
  try {
    var email = Session.getActiveUser().getEmail();
    return email ? email.toString().trim().toLowerCase() : '';
  } catch (ignore) {}
  return '';
}

function logError_(context, e) {
  var msg = (e && e.stack) ? e.stack : String(e);
  console.error('[' + context + '] ' + msg);
  try { Logger.log('[' + context + '] ' + msg); } catch (ignore) {}
}

function respondError_(e) {
  var msg = (e && e.message) ? e.message : String(e);
  return { status: 'error', message: msg };
}

function respondSuccess_(data, message) {
  var out = { status: 'success' };
  if (data !== undefined) out.data = data;
  if (message) out.message = message;
  return out;
}

function validateStringLength_(value, fieldLabel, maxLen) {
  var s = value ? value.toString().trim() : '';
  if (s.length > maxLen) {
    throw new Error(fieldLabel + ' terlalu panjang (maks. ' + maxLen + ' karakter).');
  }
  return s;
}

function getCachedJson_(cacheKey, loaderFn) {
  var cache = CacheService.getScriptCache();
  var cached = cache.get(cacheKey);
  if (cached != null) {
    try { return JSON.parse(cached); } catch (ignore) {}
  }
  var data = loaderFn();
  try { cache.put(cacheKey, JSON.stringify(data), CACHE_TTL_SECONDS); } catch (ignore) {}
  return data;
}

function invalidateSheetCaches_(keys) {
  if (!keys || !keys.length) return;
  var cache = CacheService.getScriptCache();
  for (var i = 0; i < keys.length; i++) {
    try { cache.remove(keys[i]); } catch (ignore) {}
  }
}

function invalidateAllSheetCaches_() {
  invalidateSheetCaches_([
    SHEET_CACHE_KEYS_.DATA_PROSES,
    SHEET_CACHE_KEYS_.MASTER_HPP,
    SHEET_CACHE_KEYS_.PERSONIL,
    SHEET_CACHE_KEYS_.HELPER,
    SHEET_CACHE_KEYS_.GAJI
  ]);
}

function getDataProsesValues_() {
  return getCachedJson_(SHEET_CACHE_KEYS_.DATA_PROSES, function() {
    var sheet = getAppSpreadsheet_().getSheetByName('DATA PROSES');
    if (!sheet) return [];
    return sheet.getDataRange().getValues();
  });
}

function getMasterHppValues_() {
  return getCachedJson_(SHEET_CACHE_KEYS_.MASTER_HPP, function() {
    var sheet = getSheetByNames(['Master Produk HPP', 'MASTER PRODUK HPP']);
    if (!sheet) return [];
    return sheet.getDataRange().getValues();
  });
}

function getPersonilDataCached_() {
  return getCachedJson_(SHEET_CACHE_KEYS_.PERSONIL, function() {
    var ss = getAppSpreadsheet_();
    var sheet = ss.getSheetByName('PERSONIL');
    var result = [];
    if (sheet) {
      var data = sheet.getDataRange().getValues();
      // Find Tipe Kerja column dynamically (backward compatible: may not exist)
      var tipeKerjaCol = -1;
      if (data.length > 0) {
        for (var c = 0; c < data[0].length; c++) {
          var h = data[0][c] ? data[0][c].toString().trim().toLowerCase() : '';
          if (h === 'tipe kerja') { tipeKerjaCol = c; break; }
        }
      }
      for (var i = 1; i < data.length; i++) {
        var row = data[i];
        if (row[0]) {
          var jabatan = row[1] ? row[1].toString().trim() : '';
          var rawTipeKerja = (tipeKerjaCol >= 0 && row[tipeKerjaCol]) ? row[tipeKerjaCol].toString().trim() : '';
          result.push({
            nama: row[0].toString().trim(),
            jabatan: jabatan,
            gajiPokok: parseSheetNumber(row[2]),
            tipeKerja: resolveTipeKerja_(rawTipeKerja, jabatan)
          });
        }
      }
    }
    if (result.length) return result;

    // LEGACY COMPATIBILITY — roster dari HELPER tabel KARYAWAN jika PERSONIL kosong
    var helperKaryawan = getHelperKaryawanList_();
    for (var hk = 0; hk < helperKaryawan.length; hk++) {
      var hkEntry = helperKaryawan[hk];
      result.push({
        nama: hkEntry.nama,
        jabatan: hkEntry.jobdesk || hkEntry.jabatan || '',
        gajiPokok: 0,
        tipeKerja: hkEntry.tipeKerja || resolveTipeKerja_('', hkEntry.jobdesk)
      });
    }
    return result;
  });
}

function sheetRawNumber_(num) {
  var n = Number(num);
  return isNaN(n) ? 0 : n;
}

function applySheetNumberFormat_(range, fmt) {
  // Dilewati sengaja: setNumberFormat gagal jika spreadsheet terbuka & sel sedang diedit.
  // Nilai numerik tetap benar via formatRupiahForSheet / formatDecimalForSheet.
}

function parseSheetDate(val) {
  if (val === null || val === undefined || val === '') return null;
  if (val instanceof Date) {
    return isNaN(val.getTime()) ? null : val;
  }
  var s = val.toString().trim();
  if (!s) return null;

  var d = new Date(s.indexOf('T') >= 0 ? s : s + 'T00:00:00');
  if (!isNaN(d.getTime())) return d;

  var parts = s.split(' ');
  if (parts.length === 3) {
    var day = parseInt(parts[0], 10);
    var month = ID_MONTHS.indexOf(parts[1]);
    var year = parseInt(parts[2], 10);
    if (!isNaN(day) && month !== -1 && !isNaN(year)) {
      d = new Date(year, month, day);
      if (!isNaN(d.getTime())) return d;
    }
  }

  var slash = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (slash) {
    d = new Date(parseInt(slash[3], 10), parseInt(slash[2], 10) - 1, parseInt(slash[1], 10));
    if (!isNaN(d.getTime())) return d;
  }
  return null;
}

function parseSheetNumber(val) {
  if (val === null || val === undefined || val === '') return 0;
  if (typeof val === 'number') return isNaN(val) ? 0 : val;
  var s = val.toString().trim();
  if (!s) return 0;
  if (/^Rp\s?/i.test(s)) {
    s = s.replace(/^Rp\s?/i, '').replace(/\./g, '').replace(',', '.');
  } else if (s.indexOf(',') >= 0 && s.indexOf('.') < 0) {
    s = s.replace(',', '.');
  } else {
    s = s.replace(/\./g, '');
  }
  var n = parseFloat(s);
  return isNaN(n) ? 0 : n;
}

function formatRupiahForSheet(num) {
  return sheetRawNumber_(num);
}

function formatDecimalForSheet(num) {
  var n = Number(num);
  return isNaN(n) ? 0 : n;
}

function formatDateIso(d) {
  if (!d || isNaN(d.getTime())) return '';
  var m = d.getMonth() + 1;
  var day = d.getDate();
  return d.getFullYear() + '-' +
    (m < 10 ? '0' : '') + m + '-' +
    (day < 10 ? '0' : '') + day;
}

function formatDateIndonesian(d) {
  if (!d || isNaN(d.getTime())) return '';
  return d.getDate() + ' ' + ID_MONTHS[d.getMonth()] + ' ' + d.getFullYear();
}

function isSameDay(d1, d2) {
  return d1.getFullYear() === d2.getFullYear() &&
    d1.getMonth() === d2.getMonth() &&
    d1.getDate() === d2.getDate();
}

function isDateInRange(dateObj, startDate, endDate) {
  var t = dateObj.getTime();
  return t >= startDate.getTime() && t <= endDate.getTime();
}

function parsePayrollDateRange(startDateStr, endDateStr) {
  var startDate = parseSheetDate(startDateStr + 'T00:00:00');
  var endBase = parseSheetDate(endDateStr + 'T00:00:00');
  if (!startDate || !endBase) return null;
  var endDate = new Date(endBase.getFullYear(), endBase.getMonth(), endBase.getDate(), 23, 59, 59, 999);
  return { startDate: startDate, endDate: endDate };
}

function pegawaiNamesMatch_(a, b) {
  return personNamesMatch_(a, b);
}

function findKasbonPegawaiKey_(map, pegawai) {
  return findMatchingPersonMapKey_(pegawai, map);
}

function isKasbonKategori_(kategori) {
  if (!kategori) return false;
  return kategori.toString().trim().toLowerCase().indexOf('kasbon') >= 0;
}

function getKasbonPegawaiNames_() {
  var seen = {};
  var list = [];
  var personil = getPersonilData();
  for (var i = 0; i < personil.length; i++) {
    var nama = personil[i].nama;
    if (nama && !seen[nama]) {
      seen[nama] = true;
      list.push(nama);
    }
  }
  var entries = getKasbonEntries_();
  for (var j = 0; j < entries.length; j++) {
    if (entries[j].pegawai && !seen[entries[j].pegawai]) {
      seen[entries[j].pegawai] = true;
      list.push(entries[j].pegawai);
    }
  }
  list.sort(function(a, b) {
    if (b.length !== a.length) return b.length - a.length;
    return a.localeCompare(b, 'id');
  });
  return list;
}

function resolvePegawaiFromKeterangan_(keterangan) {
  var ket = keterangan ? keterangan.toString().trim() : '';
  if (!ket) return '';
  var names = getKasbonPegawaiNames_();
  var ketLower = ket.toLowerCase();
  var ketKey = normalizeEmployeeNameKey_(ket);
  for (var i = 0; i < names.length; i++) {
    var nama = names[i];
    var namaLower = nama.toLowerCase();
    if (ketLower === namaLower || personNamesMatch_(ket, nama)) return nama;
    if (ketLower.indexOf(namaLower) >= 0) return nama;
  }
  return '';
}

function appendKasbonPinjamanFromBiaya_() {
  throw new Error('Kasbon bukan Biaya Operasional. Silakan input dari menu Kasbon.');
}

function getSheetByNames(names) {
  var ss = getAppSpreadsheet_();
  for (var i = 0; i < names.length; i++) {
    var sheet = ss.getSheetByName(names[i]);
    if (sheet) return sheet;
  }
  return null;
}

function buildProsesDict_(dataProses) {
  var dict = {};
  for (var i = 1; i < dataProses.length; i++) {
    var rawSku = dataProses[i][0] ? dataProses[i][0].toString().trim() : '';
    if (!rawSku) continue;
    var entry = {
      sku: rawSku,
      harga: parseSheetNumber(dataProses[i][1]),
      waktuJahit: parseSheetNumber(dataProses[i][2]),
      waktuPotong: parseSheetNumber(dataProses[i][3])
    };
    var normKey = normalizeSkuKey_(rawSku);
    dict[normKey] = entry;
    if (!dict[rawSku]) dict[rawSku] = entry;
  }
  return dict;
}

function normalizeSkuKey_(sku) {
  if (!sku) return '';
  return sku.toString().trim().replace(/\s+/g, ' ').toLowerCase();
}

function parseSheetTextCell_(rawVal, displayVal) {
  var display = displayVal !== null && displayVal !== undefined ? String(displayVal).trim() : '';
  if (display) return display;
  if (rawVal === null || rawVal === undefined) return '';
  if (rawVal instanceof Date) return '';
  return rawVal.toString().trim();
}

function readSheetTextColumnsFresh_(sheet, textColumnIndexes) {
  if (!sheet) return [];
  var range = sheet.getDataRange();
  var values = range.getValues();
  if (!values.length) return values;
  var displays = range.getDisplayValues();
  var cols = textColumnIndexes || [];
  for (var r = 1; r < values.length; r++) {
    for (var c = 0; c < cols.length; c++) {
      var colIdx = cols[c];
      values[r][colIdx] = parseSheetTextCell_(values[r][colIdx], displays[r][colIdx]);
    }
  }
  return values;
}

function readDataProsesFresh_() {
  var sheet = getAppSpreadsheet_().getSheetByName('DATA PROSES');
  return readSheetTextColumnsFresh_(sheet, [0]);
}

function readDataJahitFresh_() {
  var sheet = getAppSpreadsheet_().getSheetByName('DATA JAHIT');
  return readSheetTextColumnsFresh_(sheet, [2, 3, 5]);
}

function buildSkuLookupCandidates_(sku, variasi) {
  var list = [];
  var seen = {};
  function addCandidate(val) {
    var v = val ? val.toString().trim() : '';
    if (!v) return;
    var key = normalizeSkuKey_(v);
    if (seen[key]) return;
    seen[key] = true;
    list.push(v);
  }
  var trimmed = sku ? sku.toString().trim() : '';
  var varTrimmed = variasi ? variasi.toString().trim() : '';
  addCandidate(trimmed);
  if (varTrimmed && varTrimmed !== '-') {
    addCandidate(trimmed + ' ' + varTrimmed);
  }
  return list;
}

function lookupProsesEntry_(dict, sku, variasi) {
  if (!dict || !sku) return null;
  var candidates = buildSkuLookupCandidates_(sku, variasi);
  for (var i = 0; i < candidates.length; i++) {
    var candidate = candidates[i];
    var hit = dict[normalizeSkuKey_(candidate)] || dict[candidate] || null;
    if (hit) return hit;
  }
  return null;
}

/**
 * Komisi jahit per nama dari DATA JAHIT × harga DATA PROSES (SKU + variasi).
 * Sama dengan logika getPenggajian — bukan hanya SKU tanpa variasi.
 */
function buildKomisiJahitByNamaMap_(startDate, endDate) {
  var map = {};
  var sheetJahit = getAppSpreadsheet_().getSheetByName('DATA JAHIT');
  if (!sheetJahit) return map;
  var dictProses = buildProsesDict_(readDataProsesFresh_());
  var dataJahit = readDataJahitFresh_();
  for (var i = 1; i < dataJahit.length; i++) {
    var row = dataJahit[i];
    if (isEmptyJahitRow(row)) continue;
    var rowDateObj = parseSheetDate(row[0]);
    if (!rowDateObj || !isDateInRange(rowDateObj, startDate, endDate)) continue;
    var nama = row[5] ? row[5].toString().trim() : '';
    if (!nama) continue;
    var sku = row[2] ? row[2].toString().trim() : '';
    var variasi = row[3] ? row[3].toString().trim() : '';
    var jumlah = parseSheetNumber(row[4]);
    var prosesEntry = lookupProsesEntry_(dictProses, sku, variasi);
    var hargaSatuan = prosesEntry ? prosesEntry.harga : 0;
    var subtotal = hargaSatuan * jumlah;
    if (subtotal <= 0 && jumlah <= 0) continue;
    var mapKey = normalizeEmployeeNameKey_(nama);
    if (!map[mapKey]) {
      map[mapKey] = { nama: nama, total: 0, hariKerja: {}, detail: [] };
    }
    map[mapKey].nama = pickPreferredEmployeeName_(map[mapKey].nama, nama);
    map[mapKey].total += subtotal;
    map[mapKey].hariKerja[formatDateIso(rowDateObj)] = true;
    map[mapKey].detail.push({
      tanggal: formatDateIndonesian(rowDateObj),
      sesi: row[1] ? row[1].toString().trim() : '',
      sku: sku,
      variasi: variasi,
      jumlah: jumlah,
      hargaSatuan: hargaSatuan,
      subTotal: subtotal
    });
  }
  Object.keys(map).forEach(function(key) {
    map[key].hariKerjaCount = Object.keys(map[key].hariKerja || {}).length;
    map[key].detail.sort(function(a, b) {
      var da = parseSheetDate(a.tanggal);
      var db = parseSheetDate(b.tanggal);
      var ta = da && !isNaN(da.getTime()) ? da.getTime() : 0;
      var tb = db && !isNaN(db.getTime()) ? db.getTime() : 0;
      if (ta !== tb) return ta - tb;
      return (a.sesi || '').localeCompare(b.sesi || '');
    });
  });
  return map;
}

function resolveKomisiJahitEntry_(nama, rosterKey, komisiMap) {
  if (!komisiMap) return null;
  if (komisiMap[rosterKey]) return komisiMap[rosterKey];
  var matchKey = findMatchingPersonMapKey_(nama, komisiMap);
  if (matchKey && komisiMap[matchKey]) return komisiMap[matchKey];
  return null;
}

function resolveKomisiJahitTotal_(nama, rosterKey, komisiMap) {
  var entry = resolveKomisiJahitEntry_(nama, rosterKey, komisiMap);
  return entry ? (entry.total || 0) : 0;
}

function lookupHppEntry_(dict, sku, variasi) {
  if (!dict || !sku) return null;
  var candidates = buildSkuLookupCandidates_(sku, variasi);
  for (var i = 0; i < candidates.length; i++) {
    var candidate = candidates[i];
    var hit = dict[normalizeSkuKey_(candidate)] || dict[candidate] || null;
    if (hit) return hit;
  }
  return null;
}

function readSheetValuesFreshByName_(sheetName) {
  var sheet = getAppSpreadsheet_().getSheetByName(sheetName);
  if (!sheet) return [];
  return sheet.getDataRange().getValues();
}

function readMasterHppValuesFresh_() {
  var sheet = getSheetByNames(['Master Produk HPP', 'MASTER PRODUK HPP']);
  return readSheetTextColumnsFresh_(sheet, [0]);
}

function resolvePenjahitCanonical_(name, displayMap) {
  var trimmed = name ? name.toString().trim() : '';
  if (!trimmed) return '';
  var key = normalizePenjahitKey_(trimmed);
  if (!displayMap[key]) displayMap[key] = trimmed;
  return displayMap[key];
}

function consolidateRingkasanLineItems_(items) {
  var map = {};
  var order = [];
  for (var i = 0; i < (items || []).length; i++) {
    var it = items[i];
    var key = normalizeSkuKey_(it.sku) + '|' + (it.variasi ? it.variasi.toString().trim().toLowerCase() : '');
    if (!map[key]) {
      map[key] = {
        sku: it.sku,
        variasi: it.variasi || '',
        jumlah: 0,
        waktuJahit: 0,
        waktuPotong: 0,
        waktuPotongPerUnit: it.waktuPotongPerUnit || 0,
        kainPerUnit: it.kainPerUnit || 0,
        kainDibutuhkan: 0,
        kelengkapan: it.kelengkapan || ''
      };
      order.push(key);
    }
    var agg = map[key];
    agg.jumlah += it.jumlah || 0;
    agg.waktuJahit += it.waktuJahit || 0;
    agg.waktuPotong += it.waktuPotong || 0;
    agg.kainDibutuhkan += it.kainDibutuhkan || 0;
    if (!agg.kelengkapan && it.kelengkapan) agg.kelengkapan = it.kelengkapan;
  }
  return order.map(function(k) { return map[k]; });
}

function parseKasbonAmount(row) {
  var colC = parseSheetNumber(row[2]);
  var colD = parseSheetNumber(row[3]);
  if (colC >= 1000) return colC;
  if (colD >= 1000) return colD;
  return colC || colD || 0;
}

var KASBON_TIPE_ALLOWED = ['Jangka Panjang', 'Mingguan'];
var KASBON_AKSI_ALLOWED = ['Pinjaman', 'Bayar'];
var KASBON_BASE_HEADERS_ = [
  'Pegawai', 'Tanggal', 'Jumlah', 'Keterangan', 'Dibuat', 'Tipe',
  'Aksi', 'ID', 'Sumber Dana', 'Loan ID', 'Parent Loan ID', 'Allocation Method'
];

function normalizeKasbonTipe(tipe) {
  if (!tipe) return 'Jangka Panjang';
  var s = tipe.toString().trim().toLowerCase();
  if (s.indexOf('minggu') >= 0) return 'Mingguan';
  if (s.indexOf('jangka') >= 0 || s.indexOf('panjang') >= 0 || s.indexOf('cicil') >= 0) return 'Jangka Panjang';
  var raw = tipe.toString().trim();
  if (KASBON_TIPE_ALLOWED.indexOf(raw) >= 0) return raw;
  return 'Jangka Panjang';
}

function normalizeKasbonAksi(aksi) {
  if (!aksi) return 'Bayar';
  var s = aksi.toString().trim().toLowerCase();
  if (s.indexOf('pinjam') >= 0) return 'Pinjaman';
  if (s.indexOf('bayar') >= 0 || s.indexOf('cicil') >= 0) return 'Bayar';
  var raw = aksi.toString().trim();
  if (KASBON_AKSI_ALLOWED.indexOf(raw) >= 0) return raw;
  return 'Bayar';
}

function parseKasbonCicilanFromKeterangan(keterangan) {
  if (!keterangan) return 0;
  var s = keterangan.toString();
  var match = s.match(/cicilan\s*[=:]\s*([\d.,]+)/i);
  if (match) return parseSheetNumber(match[1]);
  return 0;
}

function getKasbonSheet() {
  return getAppSpreadsheet_().getSheetByName('KASBON');
}

function migrateKasbonLegacyAuditColumns_(sheet, headers) {
  if (!sheet || !headers || headers.length < 12) return;
  var h10 = headers[9] ? headers[9].toString().trim().toLowerCase() : '';
  var h11 = headers[10] ? headers[10].toString().trim().toLowerCase() : '';
  var h12 = headers[11] ? headers[11].toString().trim().toLowerCase() : '';
  var hasLegacyAudit = h10 === 'status' && h11 === 'void at' && h12 === 'void reason';
  if (!hasLegacyAudit) return;

  var lastRow = sheet.getLastRow();
  var rowCount = Math.max(lastRow - 1, 0);
  var legacyRows = rowCount > 0 ? sheet.getRange(2, 10, rowCount, 3).getValues() : [];

  sheet.getRange(1, 10, 1, 3).setValues([[
    'Loan ID', 'Parent Loan ID', 'Allocation Method'
  ]]);
  ensureColumnByHeader_(sheet, 'Source Type');
  ensureColumnByHeader_(sheet, 'Source ID');
  ensureColumnByHeader_(sheet, 'Payment Method');
  ensureColumnByHeader_(sheet, 'Post To Arus Kas');
  var audit = ensureAuditColumns_(sheet);

  if (!legacyRows.length) return;

  var auditRows = sheet.getRange(2, audit.statusCol + 1, rowCount, 3).getValues();
  var loanRows = sheet.getRange(2, 10, rowCount, 3).getValues();
  var changedAudit = false;
  var changedLoan = false;
  for (var i = 0; i < legacyRows.length; i++) {
    var statusRaw = legacyRows[i][0];
    var statusText = statusRaw ? statusRaw.toString().trim().toUpperCase() : '';
    var looksLikeLoanId = statusRaw && /^LN-/i.test(statusRaw.toString().trim());
    var hasAuditData = (statusText === AUDIT_STATUS_VOID_ || statusText === AUDIT_STATUS_ACTIVE_ ||
      !!legacyRows[i][1] || !!legacyRows[i][2]);
    if (!hasAuditData || looksLikeLoanId) continue;

    auditRows[i][0] = legacyRows[i][0];
    auditRows[i][1] = legacyRows[i][1];
    auditRows[i][2] = legacyRows[i][2];
    loanRows[i][0] = '';
    loanRows[i][1] = '';
    loanRows[i][2] = '';
    changedAudit = true;
    changedLoan = true;
  }

  if (changedAudit) sheet.getRange(2, audit.statusCol + 1, rowCount, 3).setValues(auditRows);
  if (changedLoan) sheet.getRange(2, 10, rowCount, 3).setValues(loanRows);
}

function ensureKasbonSheetHeaders(sheet) {
  if (!sheet) return;
  var headers = sheet.getRange(1, 1, 1, Math.max(sheet.getLastColumn(), 12)).getValues()[0];
  migrateKasbonLegacyAuditColumns_(sheet, headers);
  sheet.getRange(1, 1, 1, KASBON_BASE_HEADERS_.length).setValues([KASBON_BASE_HEADERS_]);
  ensureColumnByHeader_(sheet, 'Source Type');
  ensureColumnByHeader_(sheet, 'Source ID');
  ensureColumnByHeader_(sheet, 'Payment Method');
  ensureColumnByHeader_(sheet, 'Post To Arus Kas');
  ensureTransactionIdHeader_(sheet, TX_ID_COL_.KASBON);
  ensureAuditColumns_(sheet);
  sheet.getRange(1, 1, 1, sheet.getLastColumn()).setFontWeight('bold');
  sheet.setFrozenRows(1);
}

function parseKasbonRow(row, rowIndex, auditLayout) {
  var pegawai = row[0] ? row[0].toString().trim() : '';
  if (!pegawai) return null;

  auditLayout = auditLayout || ensureAuditColumns_(getKasbonSheet());
  if (isRowVoid_(row, auditLayout)) return null; // VOID / AUDIT — diabaikan dari list/ringkasan

  var rowDate = parseSheetDate(row[1]);
  var dibuatDate = parseSheetDate(row[4]);
  var tipe = normalizeKasbonTipe(row.length > 5 ? row[5] : '');
  var aksi = normalizeKasbonAksi(row.length > 6 ? row[6] : '');
  var nominal = parseKasbonAmount(row);
  var keterangan = row[3] ? row[3].toString().trim() : '';
  var cicilan = parseKasbonCicilanFromKeterangan(keterangan);

  if (!row[5] && !row[6] && nominal > 0) {
    aksi = 'Bayar';
    tipe = 'Jangka Panjang';
  }

  var sumberRaw = row.length > 8 && row[8] ? row[8].toString().trim() : '';
  if (!sumberRaw && keterangan) {
    var sm = keterangan.match(/Sumber:\s*(Petty Cash|Saldo Debit)/i);
    if (sm) sumberRaw = sm[1];
  }

  return {
    id: readRowStableId_(row, TX_ID_COL_.KASBON, rowIndex, 'KB'),
    rowIndex: rowIndex,
    pegawai: pegawai,
    tanggal: rowDate ? formatDateIso(rowDate) : (row[1] ? row[1].toString().trim() : ''),
    nominal: nominal,
    keterangan: keterangan,
    dibuat: dibuatDate ? formatDateIso(dibuatDate) : (row[4] ? row[4].toString().trim() : ''),
    tipe: tipe,
    aksi: aksi,
    cicilan: cicilan,
    sumberDana: sumberRaw,
    metodePembayaran: normalizeMetodePembayaranKas_(sumberRaw),
    loanId: row.length > 9 && row[9] ? row[9].toString().trim() : '',
    parentLoanId: row.length > 10 && row[10] ? row[10].toString().trim() : '',
    allocationMethod: row.length > 11 && row[11] ? row[11].toString().trim() : '',
    sourceType: (function() {
      var col = findColumnByHeader_(getKasbonSheet(), ['Source Type']);
      return col > 0 && row.length >= col && row[col - 1] ? row[col - 1].toString().trim() : '';
    })(),
    sourceId: (function() {
      var col = findColumnByHeader_(getKasbonSheet(), ['Source ID']);
      return col > 0 && row.length >= col && row[col - 1] ? row[col - 1].toString().trim() : '';
    })(),
    paymentMethod: (function() {
      var col = findColumnByHeader_(getKasbonSheet(), ['Payment Method']);
      return col > 0 && row.length >= col && row[col - 1] ? row[col - 1].toString().trim() : '';
    })(),
    postToArusKas: (function() {
      var col = findColumnByHeader_(getKasbonSheet(), ['Post To Arus Kas']);
      if (col <= 0 || row.length < col) return true;
      var raw = row[col - 1];
      if (raw === '' || raw === null || raw === undefined) return true;
      var s = raw.toString().trim().toLowerCase();
      return !(s === 'false' || s === '0' || s === 'no' || s === 'tidak');
    })()
  };
}

function getDueSaturdayForMingguan_(pinjamDate) {
  var d = new Date(pinjamDate.getFullYear(), pinjamDate.getMonth(), pinjamDate.getDate());
  var dow = d.getDay();
  if (dow === 6) return d;
  var add = 6 - dow;
  if (add <= 0) add += 7;
  d.setDate(d.getDate() + add);
  return d;
}

function buildKasbonRingkasan_(entries) {
  var map = {};
  var i;
  for (i = 0; i < entries.length; i++) {
    var e = entries[i];
    if (!map[e.pegawai]) {
      map[e.pegawai] = {
        pegawai: e.pegawai,
        jangkaPanjang: { pinjaman: 0, bayar: 0, sisa: 0, cicilanPerGaji: 0 },
        mingguan: { pinjaman: 0, bayar: 0, sisa: 0, jatuhTempo: [] },
        totalSisa: 0,
        perLoanBalances: [],
        hasLoanIds: false
      };
    }
    var bucket = e.tipe === 'Mingguan' ? map[e.pegawai].mingguan : map[e.pegawai].jangkaPanjang;
    if (e.aksi === 'Pinjaman') {
      bucket.pinjaman += e.nominal;
      if (e.tipe === 'Jangka Panjang' && e.cicilan > 0) {
        map[e.pegawai].jangkaPanjang.cicilanPerGaji = e.cicilan;
      }
      if (e.tipe === 'Mingguan' && e.tanggal) {
        var due = parseSheetDate(e.tanggal);
        if (due) {
          var dueDate = getDueSaturdayForMingguan_(due);
          map[e.pegawai].mingguan.jatuhTempo.push({
            tanggalPinjam: e.tanggal,
            jatuhTempo: formatDateIso(dueDate),
            nominal: e.nominal
          });
        }
      }
    } else {
      bucket.bayar += e.nominal;
    }
  }

  // Build per-loan balances for entries with Loan IDs
  var loanMap = {}; // loanId -> { loanId, pegawai, tipe, tanggal, rowIndex, pinjaman, bayar, sisa, cicilan }
  for (i = 0; i < entries.length; i++) {
    var el = entries[i];
    if (el.aksi === 'Pinjaman') {
      var effectiveLoanId = getEffectiveKasbonLoanId_(el);
      if (!effectiveLoanId) continue;
      if (map[el.pegawai]) map[el.pegawai].hasLoanIds = true;
      loanMap[effectiveLoanId] = {
        loanId: effectiveLoanId,
        pegawai: el.pegawai,
        tipe: el.tipe,
        tanggal: el.tanggal,
        rowIndex: el.rowIndex,
        pinjaman: el.nominal,
        bayar: 0,
        sisa: el.nominal,
        cicilan: el.cicilan || 0
      };
    }
  }
  // Apply payments that reference a specific parentLoanId
  for (i = 0; i < entries.length; i++) {
    var ep = entries[i];
    if (ep.aksi !== 'Bayar' || !ep.parentLoanId) continue;
    var parentIds = ep.parentLoanId.indexOf(',') >= 0
      ? ep.parentLoanId.split(',')
      : [ep.parentLoanId];
    var remainingPay = ep.nominal;
    for (var pi = 0; pi < parentIds.length && remainingPay > 0; pi++) {
      var pid = parentIds[pi].trim();
      if (!loanMap[pid]) continue;
      var outstanding = Math.max(0, loanMap[pid].pinjaman - loanMap[pid].bayar);
      var applied = Math.min(remainingPay, outstanding);
      loanMap[pid].bayar += applied;
      remainingPay -= applied;
    }
  }
  // Calculate sisa for each loan and attach to employee ringkasan
  var loanIds = Object.keys(loanMap);
  for (i = 0; i < loanIds.length; i++) {
    var loan = loanMap[loanIds[i]];
    loan.sisa = Math.max(0, loan.pinjaman - loan.bayar);
    if (map[loan.pegawai]) {
      map[loan.pegawai].perLoanBalances.push(loan);
    }
  }
  // Sort per-loan balances by priority: Mingguan first, then Jangka Panjang, oldest tanggal first, rowIndex tiebreaker
  var pegawaiKeys = Object.keys(map);
  for (i = 0; i < pegawaiKeys.length; i++) {
    map[pegawaiKeys[i]].perLoanBalances.sort(function(a, b) {
      var aPriority = a.tipe === 'Mingguan' ? 0 : 1;
      var bPriority = b.tipe === 'Mingguan' ? 0 : 1;
      if (aPriority !== bPriority) return aPriority - bPriority;
      // Oldest tanggal first
      var aDate = a.tanggal || '';
      var bDate = b.tanggal || '';
      if (aDate !== bDate) return aDate < bDate ? -1 : 1;
      // rowIndex tiebreaker
      return (a.rowIndex || 0) - (b.rowIndex || 0);
    });
  }

  var keys = Object.keys(map);
  for (i = 0; i < keys.length; i++) {
    var item = map[keys[i]];
    item.jangkaPanjang.sisa = Math.max(0, item.jangkaPanjang.pinjaman - item.jangkaPanjang.bayar);
    item.mingguan.sisa = Math.max(0, item.mingguan.pinjaman - item.mingguan.bayar);
    item.totalSisa = item.jangkaPanjang.sisa + item.mingguan.sisa;
    if (!item.jangkaPanjang.cicilanPerGaji && item.jangkaPanjang.sisa > 0) {
      item.jangkaPanjang.cicilanPerGaji = item.jangkaPanjang.sisa;
    }
  }
  return map;
}

function getKasbonEntries_() {
  var sheet = getKasbonSheet();
  if (!sheet) return [];
  ensureKasbonSheetHeaders(sheet);
  backfillMissingTransactionIds_(sheet, TX_ID_COL_.KASBON, 'KB');
  var auditLayout = ensureAuditColumns_(sheet);
  var data = sheet.getDataRange().getValues();
  var entries = [];
  for (var i = 1; i < data.length; i++) {
    var parsed = parseKasbonRow(data[i], i + 1, auditLayout);
    if (parsed && parsed.nominal > 0) entries.push(parsed);
  }
  return entries;
}

function computeKasbonPayrollForPegawai_(ringkasanKey, ringkasan, startDate, endDate, pegawaiMatch, entries) {
  var empty = {
    bayar: 0,
    sisa: 0,
    autoBayar: 0,
    bayarPeriode: 0,
    bayarJangkaPanjang: 0,
    bayarMingguan: 0,
    jangkaPanjangSisa: 0,
    mingguanSisa: 0,
    cicilanPerGaji: 0,
    mingguanJatuhTempo: 0,
    detail: [],
    allocationPlan: []
  };
  if (!pegawaiMatch) return empty;
  if (!ringkasanKey) {
    ringkasanKey = findKasbonPegawaiKey_(ringkasan, pegawaiMatch);
  }
  if (!ringkasanKey || !ringkasan[ringkasanKey]) return empty;

  var info = ringkasan[ringkasanKey];

  var bayarPeriode = 0;
  entries = entries || [];
  var i;
  for (i = 0; i < entries.length; i++) {
    var e = entries[i];
    if (!pegawaiNamesMatch_(e.pegawai, pegawaiMatch) || e.aksi !== 'Bayar') continue;
    var eDate = parseSheetDate(e.tanggal);
    if (eDate && isDateInRange(eDate, startDate, endDate)) {
      bayarPeriode += e.nominal;
      empty.detail.push(e);
    }
  }

  // Determine if we use per-loan FIFO or LEGACY_AGGREGATE mode
  var allocationPlan = [];
  var bayarJangkaPanjang = 0;
  var bayarMingguan = 0;
  var autoBayar = 0;

  if (info.hasLoanIds && info.perLoanBalances && info.perLoanBalances.length > 0) {
    // FIFO KASBON ALLOCATION — Mingguan jatuh tempo dulu, lalu Jangka Panjang
    var outstandingLoans = [];
    for (i = 0; i < info.perLoanBalances.length; i++) {
      if (info.perLoanBalances[i].sisa > 0) {
        outstandingLoans.push(info.perLoanBalances[i]);
      }
    }

    for (i = 0; i < outstandingLoans.length; i++) {
      var loan = outstandingLoans[i];
      var deductAmount = 0;
      if (loan.tipe === 'Mingguan') {
        deductAmount = loan.sisa;
        bayarMingguan += deductAmount;
      } else {
        deductAmount = loan.cicilan > 0 ? Math.min(loan.cicilan, loan.sisa) : loan.sisa;
        bayarJangkaPanjang += deductAmount;
      }
      if (deductAmount > 0) {
        allocationPlan.push({
          loanId: loan.loanId,
          tipe: loan.tipe,
          tanggal: loan.tanggal,
          amountApplied: deductAmount,
          sisaSebelum: loan.sisa,
          sisaSesudah: loan.sisa - deductAmount,
          allocationMethod: 'FIFO_PAYROLL'
        });
      }
    }
    autoBayar = bayarMingguan + bayarJangkaPanjang;
  } else {
    // LEGACY_AGGREGATE mode — no Loan IDs, treat as single pool per tipe
    var jpSisa = info.jangkaPanjang.sisa;
    var cicilan = info.jangkaPanjang.cicilanPerGaji || 0;
    var autoJP = jpSisa > 0 ? Math.min(jpSisa, cicilan > 0 ? cicilan : jpSisa) : 0;

    var mingguanDue = 0;
    var todayEnd = endDate ? new Date(endDate.getTime()) : new Date();
    for (i = 0; i < entries.length; i++) {
      var em = entries[i];
      if (!pegawaiNamesMatch_(em.pegawai, pegawaiMatch) || em.tipe !== 'Mingguan' || em.aksi !== 'Pinjaman') continue;
      var pinjamDate = parseSheetDate(em.tanggal);
      if (!pinjamDate) continue;
      var jatuhSabtu = getDueSaturdayForMingguan_(pinjamDate);
      if (jatuhSabtu.getTime() <= todayEnd.getTime() && info.mingguan.sisa > 0) {
        mingguanDue += em.nominal;
      }
    }
    mingguanDue = Math.min(mingguanDue, info.mingguan.sisa);

    bayarJangkaPanjang = autoJP;
    bayarMingguan = mingguanDue;
    autoBayar = bayarJangkaPanjang + bayarMingguan;

    if (autoBayar > 0) {
      allocationPlan.push({
        loanId: null,
        tipe: 'LEGACY_AGGREGATE',
        tanggal: null,
        amountApplied: autoBayar,
        sisaSebelum: info.totalSisa,
        sisaSesudah: Math.max(0, info.totalSisa - autoBayar)
      });
    }
  }

  var bayar = Math.min(autoBayar, info.totalSisa);
  var totalSisa = info.totalSisa;

  return {
    bayar: bayar,
    sisa: Math.max(0, totalSisa - bayar),
    autoBayar: autoBayar,
    bayarPeriode: bayarPeriode,
    bayarJangkaPanjang: bayarJangkaPanjang,
    bayarMingguan: bayarMingguan,
    jangkaPanjangSisa: info.jangkaPanjang.sisa,
    mingguanSisa: info.mingguan.sisa,
    cicilanPerGaji: info.jangkaPanjang.cicilanPerGaji || 0,
    mingguanJatuhTempo: bayarMingguan,
    detail: empty.detail,
    allocationPlan: allocationPlan
  };
}

function resolveKasbonPayrollForPegawai_(pegawai, ringkasan, startDate, endDate, entries) {
  var key = findKasbonPegawaiKey_(ringkasan, pegawai);
  if (!key) {
    return computeKasbonPayrollForPegawai_(null, ringkasan, startDate, endDate, pegawai, entries);
  }
  return computeKasbonPayrollForPegawai_(key, ringkasan, startDate, endDate, pegawai, entries);
}

function buildKasbonPayrollMapForPenjahit_(penjahitNames, startDate, endDate) {
  var entries = getKasbonEntries_();
  var ringkasan = buildKasbonRingkasan_(entries);
  var map = {};
  for (var i = 0; i < penjahitNames.length; i++) {
    var name = penjahitNames[i];
    map[name] = resolveKasbonPayrollForPegawai_(name, ringkasan, startDate, endDate, entries);
  }
  return map;
}

function getKasbonMapForRange(startDate, endDate) {
  var entries = getKasbonEntries_();
  var ringkasan = buildKasbonRingkasan_(entries);
  var map = {};
  var keys = Object.keys(ringkasan);
  for (var i = 0; i < keys.length; i++) {
    var pegawai = keys[i];
    map[pegawai] = computeKasbonPayrollForPegawai_(pegawai, ringkasan, startDate, endDate, pegawai, entries);
  }
  return map;
}

function getKasbonList() {
  try {
    return runPublicRead_(function() {
    var sheet = getKasbonSheet();
    if (!sheet) {
      return { status: 'error', message: "Sheet 'KASBON' tidak ditemukan." };
    }
    var entries = getKasbonEntries_();
    entries.sort(function(a, b) {
      return compareSheetDatesDesc(a.tanggal, b.tanggal);
    });
    var ringkasan = buildKasbonRingkasan_(entries);
    var ringkasanList = Object.keys(ringkasan).map(function(k) { return ringkasan[k]; });
    ringkasanList.sort(function(a, b) {
      return a.pegawai.localeCompare(b.pegawai, 'id');
    });
    return {
      status: 'success',
      data: entries,
      ringkasan: ringkasanList
    };
    });
  } catch (e) {
    logError_('getKasbonList', e);
    return respondError_(e);
  }
}

function getKasbonPegawaiList() {
  try {
    return runPublicRead_(function() {
    var seen = {};
    var list = [];
    var personil = getPersonilData();
    for (var i = 0; i < personil.length; i++) {
      var nama = personil[i].nama;
      if (nama && !seen[nama]) {
        seen[nama] = true;
        list.push(nama);
      }
    }
    var entries = getKasbonEntries_();
    for (var j = 0; j < entries.length; j++) {
      if (entries[j].pegawai && !seen[entries[j].pegawai]) {
        seen[entries[j].pegawai] = true;
        list.push(entries[j].pegawai);
      }
    }
    list.sort(function(a, b) { return a.localeCompare(b, 'id'); });
    return { status: 'success', data: list };
    });
  } catch (e) {
    logError_('getKasbonPegawaiList', e);
    return respondError_(e);
  }
}

/**
 * FIFO KASBON ALLOCATION — alokasi pembayaran ke pinjaman outstanding per pegawai.
 * Prioritas: Mingguan (terlama dulu) → Jangka Panjang (terlama dulu).
 * LEGACY COMPATIBILITY — pinjaman tanpa Loan ID memakai ID sintetis LEGACY-[nama]-[tanggal/row].
 */
function allocateKasbonPaymentFifo_(pegawai, amount, entries) {
  var loans = [];
  for (var i = 0; i < entries.length; i++) {
    var e = entries[i];
    if (!pegawaiNamesMatch_(e.pegawai, pegawai)) continue;
    if (e.aksi !== 'Pinjaman') continue;
    var effectiveLoanId = getEffectiveKasbonLoanId_(e);
    if (!effectiveLoanId) continue;
    loans.push({
      loanId: effectiveLoanId,
      tipe: e.tipe,
      tanggal: e.tanggal,
      rowIndex: e.rowIndex,
      nominal: e.nominal
    });
  }

  var loanBalances = {};
  for (var li = 0; li < loans.length; li++) {
    loanBalances[loans[li].loanId] = loans[li].nominal;
  }

  for (var k = 0; k < entries.length; k++) {
    var bayar = entries[k];
    if (!pegawaiNamesMatch_(bayar.pegawai, pegawai)) continue;
    if (bayar.aksi !== 'Bayar') continue;
    if (!bayar.parentLoanId) continue;

    if (bayar.parentLoanId.indexOf(',') < 0) {
      var singleId = bayar.parentLoanId.trim();
      if (loanBalances[singleId] !== undefined) {
        loanBalances[singleId] = Math.max(0, loanBalances[singleId] - bayar.nominal);
      }
    } else {
      var fifoIds = bayar.parentLoanId.split(',');
      var remainingPay = bayar.nominal;
      for (var fi = 0; fi < fifoIds.length && remainingPay > 0; fi++) {
        var fid = fifoIds[fi].trim();
        if (loanBalances[fid] !== undefined && loanBalances[fid] > 0) {
          var deduct = Math.min(loanBalances[fid], remainingPay);
          loanBalances[fid] -= deduct;
          remainingPay -= deduct;
        }
      }
    }
  }

  var outstandingLoans = [];
  for (var m = 0; m < loans.length; m++) {
    var bal = loanBalances[loans[m].loanId] || 0;
    if (bal > 0) {
      outstandingLoans.push({
        loanId: loans[m].loanId,
        tipe: loans[m].tipe,
        tanggal: loans[m].tanggal,
        rowIndex: loans[m].rowIndex,
        balance: bal
      });
    }
  }

  outstandingLoans.sort(function(a, b) {
    var aPriority = a.tipe === 'Mingguan' ? 0 : 1;
    var bPriority = b.tipe === 'Mingguan' ? 0 : 1;
    if (aPriority !== bPriority) return aPriority - bPriority;
    if (a.tanggal < b.tanggal) return -1;
    if (a.tanggal > b.tanggal) return 1;
    return a.rowIndex - b.rowIndex;
  });

  var allocations = [];
  var remaining = amount;
  for (var n = 0; n < outstandingLoans.length && remaining > 0; n++) {
    var loan = outstandingLoans[n];
    var applied = Math.min(loan.balance, remaining);
    allocations.push({ loanId: loan.loanId, amountApplied: applied });
    remaining -= applied;
  }

  return allocations;
}

/**
 * Tulis baris Kasbon Bayar dengan metadata lengkap (termasuk payroll non-cash).
 */
function writeKasbonBayarRow_(sheet, metaLayout, params) {
  var newRow = sheet.getLastRow() + 1;
  var colCount = Math.max(
    sheet.getLastColumn(),
    metaLayout.postToArusKasCol >= 0 ? metaLayout.postToArusKasCol + 1 : 16,
    16
  );
  var rowArr = new Array(colCount).fill('');
  rowArr[0] = params.pegawai;
  rowArr[1] = params.tanggal;
  rowArr[2] = formatDecimalForSheet(params.nominal);
  rowArr[3] = params.keterangan;
  rowArr[4] = formatDateIso(new Date());
  rowArr[5] = params.tipe || 'Jangka Panjang';
  rowArr[6] = 'Bayar';
  rowArr[7] = params.kasbonId;
  rowArr[8] = params.sumberLabel || 'Non-Cash';
  rowArr[9] = '';
  rowArr[10] = params.parentLoanId || '';
  rowArr[11] = params.allocationMethod || '';
  if (metaLayout.sourceTypeCol >= 0) rowArr[metaLayout.sourceTypeCol] = params.sourceType || '';
  if (metaLayout.sourceIdCol >= 0) rowArr[metaLayout.sourceIdCol] = params.sourceId || '';
  if (metaLayout.paymentMethodCol >= 0) rowArr[metaLayout.paymentMethodCol] = params.paymentMethod || '';
  if (metaLayout.postToArusKasCol >= 0) {
    rowArr[metaLayout.postToArusKasCol] = params.postToArusKas === false ? 'FALSE' : 'TRUE';
  }
  sheet.getRange(newRow, 1, 1, colCount).setValues([rowArr]);
  applySheetNumberFormat_(sheet.getRange(newRow, 3), SHEET_FMT_DECIMAL);
  return newRow;
}

function addKasbonEntry(payload) {
  try {
    return runWithScriptLock_(function() {
      if (!payload) throw new Error('Data kasbon kosong.');

      var pegawai = payload.pegawai ? payload.pegawai.toString().trim() : '';
      if (!pegawai) throw new Error('Nama pegawai wajib diisi.');

      var tipe = normalizeKasbonTipe(payload.tipe);
      var aksi = normalizeKasbonAksi(payload.aksi);
      var nominal = parseSheetNumber(payload.nominal);
      if (nominal <= 0) throw new Error('Nominal harus lebih dari 0.');

      var tanggalStr = payload.tanggal ? payload.tanggal.toString().trim() : '';
      var rowDate = parseSheetDate(tanggalStr) || parseSheetDate(tanggalStr + 'T00:00:00');
      if (!rowDate) throw new Error('Tanggal tidak valid.');

      var keterangan = payload.keterangan ? payload.keterangan.toString().trim() : '';
      var cicilan = parseSheetNumber(payload.cicilan);
      if (tipe === 'Jangka Panjang' && aksi === 'Pinjaman' && cicilan > 0) {
        var cicilanNote = 'Cicilan: ' + Math.round(cicilan);
        keterangan = keterangan ? (cicilanNote + ' | ' + keterangan) : cicilanNote;
      }

      var sheet = getKasbonSheet();
      if (!sheet) throw new Error("Sheet 'KASBON' tidak ditemukan.");
      ensureKasbonSheetHeaders(sheet);
      var metaLayout = getKasbonMetaLayout_(sheet);

      pegawai = validateStringLength_(pegawai, 'Nama pegawai', STRING_LIMIT_NAMA);
      keterangan = validateStringLength_(keterangan, 'Keterangan', STRING_LIMIT_KETERANGAN);

      var metodeArus = normalizeMetodePembayaranKas_(payload.metodePembayaran || payload.sumberDana || '');
      if (!isValidMetodePembayaranKas_(metodeArus)) {
        throw new Error('Pilih sumber dana: Petty Cash atau Saldo Debit.');
      }
      var sumberLabel = formatSumberDanaForSheet_(metodeArus);

      var today = new Date();
      var lastRow = sheet.getLastRow();
      var newKasbonRow = lastRow + 1;
      var kasbonId = generateTransactionId_('KB');
      var postToArusKas = payload.postToArusKas !== false;
      if (payload.source === 'PAYROLL' || payload.paymentMethod === 'POTONG_GAJI') {
        postToArusKas = false;
      }

      // Loan ID generation: Pinjaman gets a unique LN-xxx
      var loanId = '';
      var parentLoanId = '';
      var allocationMethod = '';

      if (aksi === 'Pinjaman') {
        loanId = generateTransactionId_('LN');
        allocationMethod = 'DIRECT';
      } else if (aksi === 'Bayar') {
        // Bayar: determine allocation method
        var requestedLoanId = payload.loanId ? payload.loanId.toString().trim() : '';

        if (requestedLoanId) {
          // DIRECT allocation: validate Loan ID exists and belongs to this employee
          var allEntries = getKasbonEntries_();
          var foundLoan = null;
          for (var vi = 0; vi < allEntries.length; vi++) {
            if (allEntries[vi].loanId === requestedLoanId) {
              foundLoan = allEntries[vi];
              break;
            }
          }
          if (!foundLoan || !pegawaiNamesMatch_(foundLoan.pegawai, pegawai)) {
            throw new Error('Loan ID tidak ditemukan atau bukan milik pegawai ini.');
          }
          parentLoanId = requestedLoanId;
          allocationMethod = 'DIRECT';
        } else {
          // FIFO allocation: auto-allocate to oldest outstanding loans
          var fifoEntries = getKasbonEntries_();
          var allocations = allocateKasbonPaymentFifo_(pegawai, nominal, fifoEntries);
          if (allocations.length > 0) {
            // Set Parent Loan ID: single or comma-separated if multiple
            var parentIds = [];
            for (var ai = 0; ai < allocations.length; ai++) {
              parentIds.push(allocations[ai].loanId);
            }
            parentLoanId = parentIds.join(',');
            allocationMethod = 'FIFO';
          } else {
            // No outstanding loans with Loan ID found — LEGACY_AGGREGATE mode
            allocationMethod = 'LEGACY_AGGREGATE';
          }
        }
      }

      var colCount = Math.max(
        sheet.getLastColumn(),
        metaLayout.postToArusKasCol >= 0 ? metaLayout.postToArusKasCol + 1 : 16,
        16
      );
      var rowArr = new Array(colCount).fill('');
      rowArr[0] = pegawai;
      rowArr[1] = formatDateIso(rowDate);
      rowArr[2] = formatDecimalForSheet(nominal);
      rowArr[3] = keterangan;
      rowArr[4] = formatDateIso(today);
      rowArr[5] = tipe;
      rowArr[6] = aksi;
      rowArr[7] = kasbonId;
      rowArr[8] = sumberLabel;
      rowArr[9] = loanId;
      rowArr[10] = parentLoanId;
      rowArr[11] = allocationMethod;
      if (metaLayout.sourceTypeCol >= 0) rowArr[metaLayout.sourceTypeCol] = SOURCE_TYPE_.MANUAL;
      if (metaLayout.paymentMethodCol >= 0) rowArr[metaLayout.paymentMethodCol] = metodeArus;
      if (metaLayout.postToArusKasCol >= 0) rowArr[metaLayout.postToArusKasCol] = postToArusKas ? 'TRUE' : 'FALSE';
      sheet.getRange(newKasbonRow, 1, 1, colCount).setValues([rowArr]);
      applySheetNumberFormat_(sheet.getRange(newKasbonRow, 3), SHEET_FMT_DECIMAL);

      try {
        if (postToArusKas) {
          var arusKet = buildKasbonArusKasKeterangan_(aksi, pegawai, keterangan);
          var arusKat = aksi === 'Pinjaman' ? 'Kasbon Karyawan' : 'Pelunasan Kasbon';
          if (aksi === 'Pinjaman') {
            appendArusKasKeluarIntegrated_(formatDateIso(rowDate), metodeArus, nominal, arusKet, arusKat, kasbonId, SOURCE_TYPE_.KASBON);
          } else {
            appendArusKasMasukIntegrated_(formatDateIso(rowDate), metodeArus, nominal, arusKet, arusKat, kasbonId, SOURCE_TYPE_.KASBON);
          }
        }
      } catch (arusErr) {
        sheet.deleteRow(newKasbonRow);
        throw arusErr;
      }

      SpreadsheetApp.flush();

      var sumberMsg = metodeArus === 'Debit' ? 'Saldo Debit' : 'Petty Cash';
      var arusMsg = postToArusKas ? ' & tercatat di Arus Kas.' : ' (non-cash, tanpa Arus Kas).';
      var result = {
        status: 'success',
        id: kasbonId,
        message: (aksi === 'Pinjaman' ? 'Pinjaman' : 'Pembayaran') + ' kasbon berhasil dicatat dari ' + sumberMsg + arusMsg
      };
      if (loanId) result.loanId = loanId;
      if (allocationMethod) result.allocationMethod = allocationMethod;
      if (parentLoanId) result.parentLoanId = parentLoanId;
      return result;
    });
  } catch (e) {
    logError_('handler', e);
    return respondError_(e);
  }
}

function voidKasbonEntry_(idOrRowIndex, reason) {
  var sheet = getKasbonSheet();
  if (!sheet) throw new Error("Sheet 'KASBON' tidak ditemukan.");

  var idx = findTransactionRowById_(sheet, TX_ID_COL_.KASBON, idOrRowIndex);
  if (!idx) throw new Error('Data kasbon tidak ditemukan.');

  var colCount = getKasbonSheetColCount_(sheet);
  var rowData = sheet.getRange(idx, 1, 1, colCount).getValues()[0];
  var auditLayout = ensureAuditColumns_(sheet);
  if (isRowVoid_(rowData, auditLayout)) throw new Error('Transaksi kasbon sudah dibatalkan.');

  var entry = parseKasbonRowForVoid_(rowData, idx);
  if (!entry) throw new Error('Data kasbon tidak valid.');

  // SOURCE TRANSACTION → DERIVED JOURNAL (satu arah)
  markRowVoid_(sheet, idx, reason || 'Batalkan kasbon', auditLayout);
  var fullEntry = parseKasbonRow(rowData, idx, auditLayout);
  if (!fullEntry || fullEntry.postToArusKas !== false) {
    voidDerivedArusKasBySourceId_(entry.id, reason || 'Batalkan kasbon');
  }
  // REMOVED: legacyBoRef extraction — only void by KB-prefixed Source ID

  SpreadsheetApp.flush();
  return {
    status: 'success',
    message: 'Transaksi kasbon berhasil dibatalkan. Arus Kas terkait juga dibatalkan.'
  };
}

function parseKasbonRowForVoid_(row, rowIndex) {
  var pegawai = row[0] ? row[0].toString().trim() : '';
  if (!pegawai) return null;
  return {
    id: readRowStableId_(row, TX_ID_COL_.KASBON, rowIndex, 'KB'),
    pegawai: pegawai,
    nominal: parseKasbonAmount(row),
    aksi: normalizeKasbonAksi(row.length > 6 ? row[6] : ''),
    keterangan: row[3] ? row[3].toString().trim() : ''
  };
}

function deleteKasbonEntry(idOrRowIndex) {
  try {
    return runWithScriptLock_(function() {
      return voidKasbonEntry_(idOrRowIndex, 'Batalkan kasbon');
    });
  } catch (e) {
    logError_('handler', e);
    return respondError_(e);
  }
}

function isEmptyJahitRow(row) {
  var sku = row[2] ? row[2].toString().trim() : '';
  var tgl = row[0];
  return !sku && (tgl === '' || tgl === null || tgl === undefined);
}

function normalizeSesi(sesi) {
  if (!sesi) return '';
  var s = sesi.toString().trim().toUpperCase();
  return s === 'PAGI' || s === 'SIANG' ? s : sesi.toString().trim();
}

function compareSheetDatesDesc(a, b) {
  var da = parseSheetDate(a);
  var db = parseSheetDate(b);
  var ta = da && !isNaN(da.getTime()) ? da.getTime() : 0;
  var tb = db && !isNaN(db.getTime()) ? db.getTime() : 0;
  return tb - ta;
}

var SCRIPT_LOCK_TIMEOUT_MS = 30000;

function runWithScriptLock_(fn, invalidateKeys) {
  assertAuthorized_();
  var lock = LockService.getScriptLock();
  lock.waitLock(SCRIPT_LOCK_TIMEOUT_MS);
  try {
    var result = fn();
    if (invalidateKeys !== false) {
      if (invalidateKeys && invalidateKeys.length) {
        invalidateSheetCaches_(invalidateKeys);
      } else {
        invalidateAllSheetCaches_();
      }
    }
    return result;
  } finally {
    lock.releaseLock();
  }
}

/** Semua endpoint baca data Web App — wajib lewat auth yang sama dengan write. */
function runPublicRead_(fn) {
  assertAuthorized_();
  return fn();
}

// ==========================================
// WEB APP
// ==========================================

function doGet(e) {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('ERP Jahit - Ngide-Gem')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.DEFAULT)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// ==========================================
// FITUR 1: SUBMIT DATA → DATA JAHIT
// ==========================================

function submitBatchData(dataArray) {
  try {
    return runWithScriptLock_(function() {
      var sheet = getSheetByNames(['DATA JAHIT', 'Sheet1']);
      if (!sheet) sheet = getAppSpreadsheet_().getSheets()[0];

      if (!dataArray || dataArray.length === 0) {
        throw new Error('Data kosong.');
      }

      var numRows = dataArray.length;
      var numCols = dataArray[0].length;
      var startRow = sheet.getLastRow() + 1;
      sheet.getRange(startRow, 1, numRows, numCols).setValues(dataArray);
      SpreadsheetApp.flush();

      // --- BOM Auto-Deduction (Requirement 6.3, 6.4) ---
      // Aggregate production quantities per SKU from submitted data
      // DATA JAHIT row format: [tanggal, sesi, nama/sku, variasi, jumlah, penjahit]
      var skuQuantities = {};
      var skuTanggal = {};
      for (var i = 0; i < dataArray.length; i++) {
        var row = dataArray[i];
        var sku = row[2] ? row[2].toString().trim() : '';
        var jumlah = parseSheetNumber(row[4]);
        var tanggal = row[0] ? row[0].toString().trim() : '';
        if (!sku || jumlah <= 0) continue;
        if (!skuQuantities[sku]) {
          skuQuantities[sku] = 0;
          skuTanggal[sku] = tanggal;
        }
        skuQuantities[sku] += jumlah;
        // Keep the latest tanggal for each SKU
        if (tanggal) skuTanggal[sku] = tanggal;
      }

      var warnings = [];
      var skuKeys = Object.keys(skuQuantities);

      for (var s = 0; s < skuKeys.length; s++) {
        var skuName = skuKeys[s];
        var totalQty = skuQuantities[skuName];
        var bomTanggal = skuTanggal[skuName] || formatDateIso(new Date());

        // Look up BOM for the SKU
        var bom = getBomForSku_(skuName);

        if (!bom || bom.length === 0) {
          // BOM missing/incomplete — save production data, return warning
          warnings.push("Peringatan: BOM untuk SKU '" + skuName + "' tidak ditemukan. Pemakaian bahan tidak dicatat.");
          continue;
        }

        // Calculate total materials needed: BOM jumlahPerUnit × production quantity
        var materials = [];
        for (var b = 0; b < bom.length; b++) {
          materials.push({
            nama: bom[b].namaBahan,
            jumlah: bom[b].jumlahPerUnit * totalQty,
            satuan: bom[b].satuan
          });
        }

        // Validate stock availability
        var validation = validateBahanCukup_(materials);
        if (!validation.cukup) {
          // Insufficient stock — save production data, return warning (not a blocker)
          warnings.push("Peringatan: Stok tidak cukup untuk deduction otomatis. Pemakaian bahan tidak dicatat.");
          continue;
        }

        // Stock sufficient — post material consumption
        try {
          var sourceId = buildProduksiSourceId_();
          postPemakaianBahanProduksi_(bomTanggal, materials, sourceId);
        } catch (bomErr) {
          // BOM deduction failure is not a blocker — DATA JAHIT already saved
          warnings.push("Peringatan: Gagal mencatat pemakaian bahan untuk SKU '" + skuName + "'. " + (bomErr.message || ''));
        }
      }

      var message = numRows + ' baris data berhasil disimpan.';
      if (warnings.length > 0) {
        message += ' ' + warnings.join(' ');
      }

      return { status: 'success', message: message, warnings: warnings.length > 0 ? warnings : undefined };
    });
  } catch (error) {
    logError_('handler', error);
    return respondError_(error);
  }
}

// ==========================================
// FITUR 2: DAFTAR PENJAHIT
// ==========================================

function getPersonilList() {
  try {
    var personil = getPersonilDataCached_();
    var result = [];
    var seen = {};
    for (var i = 0; i < personil.length; i++) {
      var nama = personil[i].nama;
      var jabatan = personil[i].jabatan ? personil[i].jabatan.toString().toLowerCase() : '';
      if (!nama) continue;
      if (jabatan.indexOf('penjahit') >= 0 || jabatan.indexOf('kepala produksi') >= 0) {
        if (!seen[nama]) {
          seen[nama] = true;
          result.push(nama);
        }
      }
    }
    result.sort(function(a, b) { return a.localeCompare(b, 'id'); });
    return result;
  } catch (e) {
    logError_('getPersonilList', e);
    return [];
  }
}

function countCuttingPersonil() {
  try {
    var list = getPersonilData();
    var count = 0;
    for (var i = 0; i < list.length; i++) {
      var jabatan = list[i].jabatan ? list[i].jabatan.toString().toLowerCase() : '';
      if (jabatan.indexOf('cutting') >= 0) {
        count++;
      }
    }
    return count;
  } catch (e) {
    logError_('countCuttingPersonil', e);
    return 0;
  }
}

// ==========================================
// FITUR 3: RINGKASAN UTAMA (HARGA + WAKTU)
// ==========================================

function getRingkasanAI(tanggalStr, sesi, personil) {
  try {
    var ss = getAppSpreadsheet_();
    var sheetJahit = ss.getSheetByName('DATA JAHIT');
    var sheetProses = ss.getSheetByName('DATA PROSES');

    if (!sheetJahit || !sheetProses) {
      throw new Error("Sheet 'DATA JAHIT' atau 'DATA PROSES' tidak ditemukan.");
    }

    var dictProses = buildProsesDict_(readDataProsesFresh_());
    var targetDate = parseSheetDate(tanggalStr + 'T00:00:00');
    if (!targetDate) {
      throw new Error('Format tanggal tidak valid: ' + tanggalStr);
    }

    var dataJahit = readDataJahitFresh_();
    var totalHarga = 0;
    var totalPotong = 0;
    var totalJahit = 0;

    for (var i = 1; i < dataJahit.length; i++) {
      var row = dataJahit[i];
      if (isEmptyJahitRow(row)) continue;

      var rowDateObj = parseSheetDate(row[0]);
      if (!rowDateObj || !isSameDay(rowDateObj, targetDate)) continue;

      var rowSesi = normalizeSesi(row[1]);
      var rowPenjahit = row[5] ? row[5].toString().trim() : '';
      if (rowSesi !== normalizeSesi(sesi) || normalizePenjahitKey_(rowPenjahit) !== normalizePenjahitKey_(personil)) continue;

      var sku = row[2] ? row[2].toString().trim() : '';
      var variasi = row[3] ? row[3].toString().trim() : '';
      var jumlah = parseSheetNumber(row[4]);
      var proses = lookupProsesEntry_(dictProses, sku, variasi);
      if (proses && jumlah > 0) {
        totalHarga += proses.harga * jumlah;
        totalPotong += proses.waktuPotong * jumlah;
        totalJahit += proses.waktuJahit * jumlah;
      }
    }

    return {
      status: 'success',
      totalHarga: totalHarga,
      totalWaktu: totalPotong + totalJahit
    };
  } catch (e) {
    logError_('handler', e);
    return respondError_(e);
  }
}


function emptySesiBucket_() {
  return {
    totalHarga: 0,
    totalWaktu: 0,
    totalWaktuJahit: 0,
    totalWaktuPotong: 0,
    totalKainDibutuhkan: 0,
    items: []
  };
}

function ensurePenjahitInMap_(byPenjahit, name) {
  if (!byPenjahit[name]) {
    byPenjahit[name] = {
      PAGI: emptySesiBucket_(),
      SIANG: emptySesiBucket_(),
      totalHarga: 0,
      totalWaktu: 0
    };
  }
}

function aggregateRingkasanPenjahit_(dataJahit, dictProses, dictHpp, targetDate) {
  var byPenjahit = {};
  var penjahitDisplay = {};
  var sessionPotong = { PAGI: 0, SIANG: 0 };
  var sessionKain = { PAGI: 0, SIANG: 0 };
  dictHpp = dictHpp || {};
  for (var i = 1; i < dataJahit.length; i++) {
    var row = dataJahit[i];
    if (isEmptyJahitRow(row)) continue;
    var rowDateObj = parseSheetDate(row[0]);
    if (!rowDateObj || !isSameDay(rowDateObj, targetDate)) continue;
    var rowSesi = normalizeSesi(row[1]);
    if (rowSesi !== 'PAGI' && rowSesi !== 'SIANG') continue;
    var rowPenjahit = row[5] ? row[5].toString().trim() : '';
    if (!rowPenjahit) continue;
    var canonicalPenjahit = resolvePenjahitCanonical_(rowPenjahit, penjahitDisplay);
    var skuRaw = row[2] ? row[2].toString().trim() : '';
    var variasiRaw = row[3] ? row[3].toString().trim() : '';
    var jumlah = parseSheetNumber(row[4]);
    var proses = lookupProsesEntry_(dictProses, skuRaw, variasiRaw);
    if (!skuRaw || !proses || jumlah <= 0) continue;
    var hpp = lookupHppEntry_(dictHpp, skuRaw, variasiRaw);
    var waktuJahitLine = proses.waktuJahit * jumlah;
    var waktuPotongLine = proses.waktuPotong * jumlah;
    var kainPerUnit = hpp ? hpp.kainDibutuhkan : 0;
    var kainLine = kainPerUnit * jumlah;
    var kelengkapan = hpp && hpp.kelengkapan ? hpp.kelengkapan : '';
    sessionPotong[rowSesi] += waktuPotongLine;
    sessionKain[rowSesi] += kainLine;
    ensurePenjahitInMap_(byPenjahit, canonicalPenjahit);
    var harga = proses.harga * jumlah;
    var waktu = waktuJahitLine + waktuPotongLine;
    byPenjahit[canonicalPenjahit][rowSesi].totalHarga += harga;
    byPenjahit[canonicalPenjahit][rowSesi].totalWaktu += waktu;
    byPenjahit[canonicalPenjahit][rowSesi].totalWaktuJahit += waktuJahitLine;
    byPenjahit[canonicalPenjahit][rowSesi].totalWaktuPotong += waktuPotongLine;
    byPenjahit[canonicalPenjahit][rowSesi].totalKainDibutuhkan += kainLine;
    byPenjahit[canonicalPenjahit][rowSesi].items.push({
      sku: proses.sku || skuRaw,
      variasi: variasiRaw,
      jumlah: jumlah,
      waktuJahit: waktuJahitLine,
      waktuPotong: waktuPotongLine,
      waktuPotongPerUnit: proses.waktuPotong,
      kainPerUnit: kainPerUnit,
      kainDibutuhkan: kainLine,
      kelengkapan: kelengkapan
    });
    byPenjahit[canonicalPenjahit].totalHarga += harga;
    byPenjahit[canonicalPenjahit].totalWaktu += waktu;
  }
  return { byPenjahit: byPenjahit, sessionPotong: sessionPotong, sessionKain: sessionKain };
}

function buildRingkasanPenjahitPayload_(byPenjahit, sessionPotong, sessionKain) {
  var penjahitList = Object.keys(byPenjahit).sort(function(a, b) {
    return a.localeCompare(b, 'id');
  });
  var data = penjahitList.map(function(name) {
    var item = byPenjahit[name];
    return {
      penjahit: name,
      pagi: {
        totalHarga: item.PAGI.totalHarga,
        totalWaktu: item.PAGI.totalWaktu,
        totalWaktuJahit: item.PAGI.totalWaktuJahit,
        totalWaktuPotong: item.PAGI.totalWaktuPotong,
        totalKainDibutuhkan: item.PAGI.totalKainDibutuhkan,
        items: consolidateRingkasanLineItems_(item.PAGI.items)
      },
      siang: {
        totalHarga: item.SIANG.totalHarga,
        totalWaktu: item.SIANG.totalWaktu,
        totalWaktuJahit: item.SIANG.totalWaktuJahit,
        totalWaktuPotong: item.SIANG.totalWaktuPotong,
        totalKainDibutuhkan: item.SIANG.totalKainDibutuhkan,
        items: consolidateRingkasanLineItems_(item.SIANG.items)
      },
      totalHarga: item.totalHarga,
      totalWaktu: item.totalWaktu
    };
  });
  var grandHarga = 0;
  var grandWaktu = 0;
  var grandPagiHarga = 0;
  var grandPagiWaktu = 0;
  var grandSiangHarga = 0;
  var grandSiangWaktu = 0;
  for (var j = 0; j < data.length; j++) {
    grandHarga += data[j].totalHarga;
    grandWaktu += data[j].totalWaktu;
    grandPagiHarga += data[j].pagi.totalHarga;
    grandPagiWaktu += data[j].pagi.totalWaktu;
    grandSiangHarga += data[j].siang.totalHarga;
    grandSiangWaktu += data[j].siang.totalWaktu;
  }
  return {
    data: data,
    grandTotalHarga: grandHarga,
    grandTotalWaktu: grandWaktu,
    grandPagi: { totalHarga: grandPagiHarga, totalWaktu: grandPagiWaktu },
    grandSiang: { totalHarga: grandSiangHarga, totalWaktu: grandSiangWaktu },
    grandPagiPotong: sessionPotong.PAGI,
    grandSiangPotong: sessionPotong.SIANG,
    grandPagiKain: sessionKain.PAGI,
    grandSiangKain: sessionKain.SIANG
  };
}

function getRingkasanAllPenjahit(tanggalStr) {
  try {
    return runPublicRead_(function() {
    var ss = getAppSpreadsheet_();
    var sheetJahit = ss.getSheetByName('DATA JAHIT');
    var sheetProses = ss.getSheetByName('DATA PROSES');
    if (!sheetJahit || !sheetProses) {
      throw new Error("Sheet 'DATA JAHIT' atau 'DATA PROSES' tidak ditemukan.");
    }
    var dictProses = buildProsesDict_(readDataProsesFresh_());
    var dictHpp = buildHppDict_(readMasterHppValuesFresh_());
    var targetDate = parseSheetDate(tanggalStr + 'T00:00:00');
    if (!targetDate) throw new Error('Format tanggal tidak valid: ' + tanggalStr);
    var agg = aggregateRingkasanPenjahit_(readDataJahitFresh_(), dictProses, dictHpp, targetDate);
    var payload = buildRingkasanPenjahitPayload_(agg.byPenjahit, agg.sessionPotong, agg.sessionKain);
    return {
      status: 'success',
      data: payload.data,
      grandTotalHarga: payload.grandTotalHarga,
      grandTotalWaktu: payload.grandTotalWaktu,
      grandPagi: payload.grandPagi,
      grandSiang: payload.grandSiang,
      grandPagiPotong: payload.grandPagiPotong,
      grandSiangPotong: payload.grandSiangPotong,
      grandPagiKain: payload.grandPagiKain,
      grandSiangKain: payload.grandSiangKain,
      cuttingPersonilCount: countCuttingPersonil()
    };
    });
  } catch (e) {
    logError_('getRingkasanAllPenjahit', e);
    return respondError_(e);
  }
}

// ==========================================
// FITUR 4: ESTIMASI WAKTU POTONG
// ==========================================

function getEstimasiWaktuPotong(tanggalStr, sesi) {
  try {
    return runPublicRead_(function() {
    var ss = getAppSpreadsheet_();
    var sheetJahit = ss.getSheetByName('DATA JAHIT');
    var sheetProses = ss.getSheetByName('DATA PROSES');

    if (!sheetJahit || !sheetProses) {
      throw new Error("Sheet 'DATA JAHIT' atau 'DATA PROSES' tidak ditemukan.");
    }

    var dictProses = buildProsesDict_(readDataProsesFresh_());
    var targetDate = parseSheetDate(tanggalStr + 'T00:00:00');
    if (!targetDate) {
      throw new Error('Format tanggal tidak valid: ' + tanggalStr);
    }

    var targetSesi = normalizeSesi(sesi);
    var dataJahit = readDataJahitFresh_();
    var totalPotong = 0;

    for (var i = 1; i < dataJahit.length; i++) {
      var row = dataJahit[i];
      if (isEmptyJahitRow(row)) continue;

      var rowDateObj = parseSheetDate(row[0]);
      if (!rowDateObj || !isSameDay(rowDateObj, targetDate)) continue;

      var rowSesi = normalizeSesi(row[1]);
      if (rowSesi !== targetSesi) continue;

      var sku = row[2] ? row[2].toString().trim() : '';
      var variasi = row[3] ? row[3].toString().trim() : '';
      var jumlah = parseSheetNumber(row[4]);
      var proses = lookupProsesEntry_(dictProses, sku, variasi);
      if (proses && jumlah > 0) {
        totalPotong += proses.waktuPotong * jumlah;
      }
    }

    return { status: 'success', totalPotong: totalPotong };
    });
  } catch (e) {
    logError_('getEstimasiWaktuPotong', e);
    return respondError_(e);
  }
}

// ==========================================
// FITUR 5: PENGGAJIAN PENJAHIT
// ==========================================

function getPenggajian(startDateStr, endDateStr, options) {
  try {
    return runPublicRead_(function() {
    var ss = getAppSpreadsheet_();
    var sheetJahit = ss.getSheetByName('DATA JAHIT');
    var sheetProses = ss.getSheetByName('DATA PROSES');

    if (!sheetJahit || !sheetProses) {
      throw new Error("Sheet 'DATA JAHIT' atau 'DATA PROSES' tidak ditemukan.");
    }

    var range = parsePayrollDateRange(startDateStr, endDateStr);
    if (!range) {
      throw new Error('Format tanggal tidak valid.');
    }
    if (range.endDate < range.startDate) {
      throw new Error('Tanggal akhir harus lebih besar atau sama dengan tanggal awal.');
    }

    var startDate = range.startDate;
    var endDate = range.endDate;
    var dictProses = buildProsesDict_(readDataProsesFresh_());
    var personilList = getPersonilDataCached_();
    var gajiMasterMap = getGajiMasterMap_();
    var helperJobdeskMap = getHelperJobdeskRates_();
    var dataJahit = readDataJahitFresh_();
    var gajiMap = {};

    // Build lookup of personnel resolved Tipe Kerja for filtering
    var personilTipeKerjaMap = {};
    for (var p = 0; p < personilList.length; p++) {
      var pKey = normalizeEmployeeNameKey_(personilList[p].nama);
      personilTipeKerjaMap[pKey] = personilList[p].tipeKerja || resolveTipeKerja_('', personilList[p].jabatan);
    }

    for (var i = 1; i < dataJahit.length; i++) {
      var row = dataJahit[i];
      if (isEmptyJahitRow(row)) continue;

      var rowDateObj = parseSheetDate(row[0]);
      if (!rowDateObj || !isDateInRange(rowDateObj, startDate, endDate)) continue;

      var penjahitRaw = row[5] ? row[5].toString().trim() : '';
      if (!penjahitRaw) continue;
      var mapKey = upsertPenjahitGajiMapEntry_(gajiMap, penjahitRaw);

      var sku = row[2] ? row[2].toString().trim() : '';
      var variasi = row[3] ? row[3].toString().trim() : '';
      var jumlah = parseSheetNumber(row[4]);
      var prosesEntry = lookupProsesEntry_(dictProses, sku, variasi);
      var hargaSatuan = prosesEntry ? prosesEntry.harga : 0;
      var totalHarga = hargaSatuan * jumlah;

      var dateKey = formatDateIso(rowDateObj);
      gajiMap[mapKey].totalGaji += totalHarga;
      gajiMap[mapKey].hariKerja[dateKey] = true;
      gajiMap[mapKey].detail.push({
        tanggal: formatDateIndonesian(rowDateObj),
        sesi: row[1] ? row[1].toString().trim() : '',
        sku: sku,
        variasi: variasi,
        jumlah: jumlah,
        hargaSatuan: hargaSatuan,
        subTotal: totalHarga
      });
    }

    var result = Object.keys(gajiMap).map(function(key) {
      var item = gajiMap[key];
      item.detail.sort(function(a, b) {
        var da = parseSheetDate(a.tanggal);
        var db = parseSheetDate(b.tanggal);
        var ta = da && !isNaN(da.getTime()) ? da.getTime() : 0;
        var tb = db && !isNaN(db.getTime()) ? db.getTime() : 0;
        if (ta !== tb) return ta - tb;
        return (a.sesi || '').localeCompare(b.sesi || '');
      });
      var hariKerja = Object.keys(item.hariKerja).length;
      var komisiJahit = item.totalGaji;
      var jobdesk = resolvePenjahitJobdesk_(item.penjahit, personilList, gajiMasterMap);
      var rates = resolveGajiRatesForEmployee_(item.penjahit, jobdesk, gajiMasterMap, helperJobdeskMap);
      var uangMakanPerHari = rates.uangMakan || 0;
      var uangMakanTotal = uangMakanPerHari * hariKerja;
      var totalGajiBruto = komisiJahit + uangMakanTotal;
      return {
        penjahit: item.penjahit,
        totalGaji: komisiJahit,
        uangMakanPerHari: uangMakanPerHari,
        uangMakanTotal: uangMakanTotal,
        totalGajiBruto: totalGajiBruto,
        sumberUangMakan: resolveGajiMasterEntry_(item.penjahit, gajiMasterMap) ? 'GAJI' :
          (uangMakanPerHari > 0 ? 'HELPER' : 'MANUAL'),
        hariKerja: hariKerja,
        detail: item.detail
      };
    });

    // PAYROLL TYPE SEGREGATION: filter only Penjahit Borongan personnel
    result = result.filter(function(r) {
      var empKey = normalizeEmployeeNameKey_(r.penjahit);
      var resolvedTipe = personilTipeKerjaMap[empKey] || resolveTipeKerja_('', '');
      // Also check via fuzzy key match
      if (!personilTipeKerjaMap[empKey]) {
        var matchedKey = findMatchingPersonMapKey_(r.penjahit, personilTipeKerjaMap);
        if (matchedKey) resolvedTipe = personilTipeKerjaMap[matchedKey];
        else resolvedTipe = resolveTipeKerja_('', 'penjahit'); // from DATA JAHIT → default to Penjahit Borongan
      }
      return resolvedTipe === 'Penjahit Borongan';
    });

    result.sort(function(a, b) { return a.penjahit.localeCompare(b.penjahit, 'id'); });

    var penjahitNames = result.map(function(r) { return r.penjahit; });
    var kasbonMap = buildKasbonPayrollMapForPenjahit_(penjahitNames, startDate, endDate);

    return {
      status: 'success',
      data: result,
      kasbon: kasbonMap
    };
    });
  } catch (e) {
    logError_('getPenggajian', e);
    return respondError_(e);
  }
}

// ==========================================
// FITUR 6: DATA PERSONIL
// ==========================================

function getPersonilData() {
  try {
    return getPersonilDataCached_();
  } catch (e) {
    logError_('getPersonilData', e);
    return [];
  }
}

/**
 * PAYROLL TYPE SEGREGATION — resolve Tipe Kerja dari value sheet atau fallback dari jabatan.
 * Jika tipeKerja valid (ada di TIPE_KERJA_ALLOWED_, case-insensitive) → return matched allowed value.
 * Jika kosong/invalid → cek jabatan: jika mengandung "penjahit" → 'Penjahit Borongan', else → 'Karyawan Tetap'.
 * @param {string} tipeKerja - nilai dari sheet PERSONIL kolom Tipe Kerja
 * @param {string} jabatan - nilai dari sheet PERSONIL kolom Jabatan
 * @returns {string} resolved Tipe Kerja (salah satu dari 4 allowed values)
 */
function resolveTipeKerja_(tipeKerja, jabatan) {
  var raw = tipeKerja ? tipeKerja.toString().trim() : '';
  if (raw) {
    var rawLower = raw.toLowerCase();
    for (var i = 0; i < TIPE_KERJA_ALLOWED_.length; i++) {
      if (rawLower === TIPE_KERJA_ALLOWED_[i].toLowerCase()) {
        return TIPE_KERJA_ALLOWED_[i];
      }
    }
  }
  // Fallback: check jabatan for "penjahit" substring
  var jab = jabatan ? jabatan.toString().trim().toLowerCase() : '';
  if (jab.indexOf('penjahit') >= 0) {
    return 'Penjahit Borongan';
  }
  return 'Karyawan Tetap';
}

// ==========================================
// FITUR 7: GAJI KARYAWAN (PERSONIL + ABSENSI + GAJI + HELPER)
// ==========================================

function normalizeEmployeeNameKey_(name) {
  return name ? name.toString().trim().toLowerCase().replace(/\s+/g, '') : '';
}

function employeeKeysMatch_(keyA, keyB) {
  if (!keyA || !keyB) return false;
  if (keyA === keyB) return true;
  var shorter = keyA.length <= keyB.length ? keyA : keyB;
  var longer = keyA.length <= keyB.length ? keyB : keyA;
  if (shorter.length < 4) return false;
  return longer.indexOf(shorter) === 0;
}

function personNamesMatch_(a, b) {
  if (!a || !b) return false;
  var keyA = normalizeEmployeeNameKey_(a);
  var keyB = normalizeEmployeeNameKey_(b);
  if (keyA === keyB) return true;
  return employeeKeysMatch_(keyA, keyB);
}

function findMatchingPersonMapKey_(name, map) {
  if (!name || !map) return null;
  if (map[name]) return name;
  var keys = Object.keys(map);
  for (var i = 0; i < keys.length; i++) {
    if (personNamesMatch_(keys[i], name)) return keys[i];
  }
  return null;
}

function resolvePenjahitJobdesk_(penjahitName, personilList, gajiMasterMap) {
  var i;
  for (i = 0; i < (personilList || []).length; i++) {
    var p = personilList[i];
    if (personNamesMatch_(p.nama, penjahitName)) {
      return p.jabatan || 'Penjahit';
    }
  }
  var master = resolveGajiMasterEntry_(penjahitName, gajiMasterMap);
  if (master && master.jobdesk) return master.jobdesk;
  return 'Penjahit';
}

function upsertPenjahitGajiMapEntry_(gajiMap, penjahitRaw) {
  var trimmed = penjahitRaw ? penjahitRaw.toString().trim() : '';
  if (!trimmed) return '';
  var key = normalizeEmployeeNameKey_(trimmed);
  var existingKey = findMatchingPersonMapKey_(trimmed, gajiMap);
  if (existingKey) {
    gajiMap[existingKey].penjahit = pickPreferredEmployeeName_(gajiMap[existingKey].penjahit, trimmed);
    return existingKey;
  }
  gajiMap[key] = {
    penjahit: trimmed,
    totalGaji: 0,
    hariKerja: {},
    detail: []
  };
  return key;
}

function pickPreferredEmployeeName_(nameA, nameB) {
  var a = nameA ? nameA.toString().trim() : '';
  var b = nameB ? nameB.toString().trim() : '';
  if (!a) return b;
  if (!b) return a;
  return a.length >= b.length ? a : b;
}

function findMatchingRosterKey_(nama, roster) {
  var key = normalizeEmployeeNameKey_(nama);
  if (!key || !roster) return null;
  if (roster[key]) return key;
  var rosterKeys = Object.keys(roster);
  var i;
  for (i = 0; i < rosterKeys.length; i++) {
    if (employeeKeysMatch_(key, rosterKeys[i])) return rosterKeys[i];
  }
  for (i = 0; i < rosterKeys.length; i++) {
    var rNama = roster[rosterKeys[i]].nama;
    if (personNamesMatch_(nama, rNama)) return rosterKeys[i];
  }
  return null;
}

function upsertEmployeeRoster_(roster, nama, jabatan) {
  if (!nama) return '';
  var trimmed = nama.toString().trim();
  var key = normalizeEmployeeNameKey_(trimmed);
  var existingKey = findMatchingRosterKey_(trimmed, roster);
  if (existingKey) {
    var existing = roster[existingKey];
    existing.nama = pickPreferredEmployeeName_(existing.nama, trimmed);
    if (jabatan) {
      if (!existing.jabatan) existing.jabatan = jabatan;
      else if (jabatan.length > existing.jabatan.length) existing.jabatan = jabatan;
    }
    return existingKey;
  }
  roster[key] = { nama: trimmed, jabatan: jabatan || '' };
  return key;
}

function resolveGajiMasterEntry_(nama, gajiMasterMap) {
  if (!gajiMasterMap) return null;
  var key = normalizeEmployeeNameKey_(nama);
  if (gajiMasterMap[key]) return gajiMasterMap[key];
  var mapKeys = Object.keys(gajiMasterMap);
  for (var i = 0; i < mapKeys.length; i++) {
    if (employeeKeysMatch_(key, mapKeys[i])) return gajiMasterMap[mapKeys[i]];
  }
  return null;
}

function mergeAbsensiAgg_(target, source) {
  if (!source) return target;
  target.nama = pickPreferredEmployeeName_(target.nama, source.nama);
  target.hariCatat += source.hariCatat || 0;
  target.hariHadir += source.hariHadir || 0;
  target.hariLengkap += source.hariLengkap || 0;
  target.hariAlpa += source.hariAlpa || 0;
  target.totalMenitKerja += source.totalMenitKerja || 0;
  target.detail = sortAbsensiEntries_((target.detail || []).concat(source.detail || []));
  return target;
}

function rekeyAbsensiMapToRoster_(absensiMap, roster) {
  var merged = {};
  Object.keys(absensiMap || {}).forEach(function(srcKey) {
    var entry = absensiMap[srcKey];
    var rosterKey = findMatchingRosterKey_(entry.nama, roster);
    if (!rosterKey) rosterKey = upsertEmployeeRoster_(roster, entry.nama, '');
    if (!merged[rosterKey]) {
      merged[rosterKey] = {
        nama: roster[rosterKey].nama,
        hariCatat: 0,
        hariHadir: 0,
        hariLengkap: 0,
        hariAlpa: 0,
        totalMenitKerja: 0,
        detail: []
      };
    }
    mergeAbsensiAgg_(merged[rosterKey], entry);
  });
  return merged;
}

function rekeyNumericMapToRoster_(numMap, roster) {
  var merged = {};
  Object.keys(numMap || {}).forEach(function(srcKey) {
    var rosterKey = roster[srcKey] ? srcKey : findMatchingRosterKey_(srcKey, roster);
    if (!rosterKey) rosterKey = srcKey;
    merged[rosterKey] = (merged[rosterKey] || 0) + numMap[srcKey];
  });
  return merged;
}

function rekeyKomisiJahitMapToRoster_(komisiMap, roster) {
  var merged = {};
  Object.keys(komisiMap || {}).forEach(function(srcKey) {
    var entry = komisiMap[srcKey];
    var rosterKey = roster[srcKey] ? srcKey : findMatchingRosterKey_(entry.nama || srcKey, roster);
    if (!rosterKey) rosterKey = srcKey;
    if (!merged[rosterKey]) {
      merged[rosterKey] = { nama: entry.nama || srcKey, total: 0, hariKerja: {}, detail: [] };
    }
    merged[rosterKey].nama = pickPreferredEmployeeName_(merged[rosterKey].nama, entry.nama || '');
    merged[rosterKey].total += entry.total || 0;
    Object.keys(entry.hariKerja || {}).forEach(function(dateKey) {
      merged[rosterKey].hariKerja[dateKey] = true;
    });
    merged[rosterKey].detail = merged[rosterKey].detail.concat(entry.detail || []);
  });
  Object.keys(merged).forEach(function(key) {
    merged[key].hariKerjaCount = Object.keys(merged[key].hariKerja || {}).length;
    merged[key].detail.sort(function(a, b) {
      var da = parseSheetDate(a.tanggal);
      var db = parseSheetDate(b.tanggal);
      var ta = da && !isNaN(da.getTime()) ? da.getTime() : 0;
      var tb = db && !isNaN(db.getTime()) ? db.getTime() : 0;
      if (ta !== tb) return ta - tb;
      return (a.sesi || '').localeCompare(b.sesi || '');
    });
  });
  return merged;
}

function ratesJobdesk_(emp, gajiMasterMap, key, helperKaryawanMap) {
  var helperK = resolveHelperKaryawanEntry_(emp.nama, helperKaryawanMap);
  if (helperK && helperK.jobdesk) return helperK.jobdesk;
  var master = resolveGajiMasterEntry_(emp.nama, gajiMasterMap) || gajiMasterMap[key];
  if (master && master.jobdesk) return master.jobdesk;
  return emp.jabatan || '';
}

function resolveHelperKaryawanEntry_(nama, helperKaryawanMap) {
  if (!helperKaryawanMap || !nama) return null;
  var key = normalizeEmployeeNameKey_(nama);
  if (helperKaryawanMap[key]) return helperKaryawanMap[key];
  var mapKeys = Object.keys(helperKaryawanMap);
  for (var i = 0; i < mapKeys.length; i++) {
    if (employeeKeysMatch_(key, mapKeys[i])) return helperKaryawanMap[mapKeys[i]];
  }
  return null;
}

function normalizeHelperHeaderCell_(val) {
  return val ? val.toString().trim().toLowerCase().replace(/\s+/g, ' ') : '';
}

/**
 * HELPER sheet — deteksi layout tabel GAJI (Jobdesk, Gaji Pokok, Uang Makan, Tunjangan).
 * Mapping spreadsheet: kolom D–G pada baris header tabel GAJI.
 */
function findHelperGajiTableLayout_(data) {
  var maxScan = Math.min(data.length, 25);
  for (var r = 0; r < maxScan; r++) {
    var row = data[r];
    var jobdeskCol = -1;
    var gajiCol = -1;
    var uangMakanCol = -1;
    var tunjanganCol = -1;
    for (var c = 0; c < row.length; c++) {
      var h = normalizeHelperHeaderCell_(row[c]);
      if (!h) continue;
      if (h === 'jobdesk' && jobdeskCol < 0) jobdeskCol = c;
      else if (h.indexOf('gaji pokok') >= 0 || h === 'gaji') gajiCol = c;
      else if (h.indexOf('uang makan') >= 0) uangMakanCol = c;
      else if (h.indexOf('tunjangan') >= 0) tunjanganCol = c;
    }
    if (jobdeskCol >= 0 && gajiCol >= 0) {
      return {
        headerRow: r,
        jobdeskCol: jobdeskCol,
        gajiCol: gajiCol,
        uangMakanCol: uangMakanCol,
        tunjanganCol: tunjanganCol
      };
    }
  }
  // LEGACY COMPATIBILITY — posisi tetap D–G baris 2 (index 1)
  return { headerRow: 1, jobdeskCol: 3, gajiCol: 4, uangMakanCol: 5, tunjanganCol: 6 };
}

/**
 * HELPER sheet — deteksi layout tabel KARYAWAN (Nama | Jobdesk).
 * Mapping spreadsheet: kolom K–L pada baris header "KARYAWAN".
 */
function findHelperKaryawanTableLayout_(data) {
  var maxScan = Math.min(data.length, 25);
  for (var r = 0; r < maxScan; r++) {
    var row = data[r];
    for (var c = 0; c < row.length - 1; c++) {
      if (normalizeHelperHeaderCell_(row[c]) === 'karyawan' &&
          normalizeHelperHeaderCell_(row[c + 1]) === 'jobdesk') {
        return { headerRow: r, namaCol: c, jobdeskCol: c + 1 };
      }
    }
  }
  // LEGACY COMPATIBILITY — posisi tetap K–L (index 10–11)
  return { headerRow: 1, namaCol: 10, jobdeskCol: 11 };
}

function parseHelperGajiJobdeskTable_(data) {
  var layout = findHelperGajiTableLayout_(data);
  var map = {};
  for (var r = layout.headerRow + 1; r < data.length; r++) {
    var row = data[r];
    var job = row[layout.jobdeskCol] ? row[layout.jobdeskCol].toString().trim() : '';
    if (!job) continue;
    if (normalizeHelperHeaderCell_(job) === 'jobdesk') continue;
    var gaji = parseSheetNumber(row[layout.gajiCol]);
    var uangMakan = layout.uangMakanCol >= 0 ? parseSheetNumber(row[layout.uangMakanCol]) : 0;
    var tunjangan = layout.tunjanganCol >= 0 ? parseSheetNumber(row[layout.tunjanganCol]) : 0;
    if (gaji <= 0 && uangMakan <= 0 && tunjangan <= 0) continue;
    map[job.toLowerCase()] = {
      jobdesk: job,
      gajiPokok: gaji,
      uangMakan: uangMakan,
      tunjangan: tunjangan
    };
  }
  return map;
}

function parseHelperKaryawanTable_(data) {
  var layout = findHelperKaryawanTableLayout_(data);
  var list = [];
  var seen = {};
  for (var r = layout.headerRow + 1; r < data.length; r++) {
    var row = data[r];
    var nama = row[layout.namaCol] ? row[layout.namaCol].toString().trim() : '';
    if (!nama) continue;
    var namaNorm = normalizeHelperHeaderCell_(nama);
    if (namaNorm === 'karyawan' || namaNorm === 'nama' || namaNorm === 'pegawai') continue;
    var jobdesk = row[layout.jobdeskCol] ? row[layout.jobdeskCol].toString().trim() : '';
    var key = normalizeEmployeeNameKey_(nama);
    if (seen[key]) continue;
    seen[key] = true;
    list.push({
      nama: nama,
      jobdesk: jobdesk,
      jabatan: jobdesk,
      tipeKerja: resolveTipeKerja_('', jobdesk)
    });
  }
  return list;
}

function getHelperParsedData_() {
  return getCachedJson_(SHEET_CACHE_KEYS_.HELPER, function() {
    var sheet = getAppSpreadsheet_().getSheetByName('HELPER');
    if (!sheet) return { gajiJobdeskMap: {}, karyawanList: [] };
    var data = sheet.getDataRange().getValues();
    return {
      gajiJobdeskMap: parseHelperGajiJobdeskTable_(data),
      karyawanList: parseHelperKaryawanTable_(data)
    };
  });
}

function getHelperJobdeskRates_() {
  return getHelperParsedData_().gajiJobdeskMap;
}

function getHelperKaryawanList_() {
  return getHelperParsedData_().karyawanList;
}

function getHelperKaryawanMap_() {
  var list = getHelperKaryawanList_();
  var map = {};
  for (var i = 0; i < list.length; i++) {
    map[normalizeEmployeeNameKey_(list[i].nama)] = list[i];
  }
  return map;
}

function getGajiSheet_() {
  var sheet = getSheetByNames(['GAJI', 'Gaji', 'gaji']);
  if (!sheet) return null;
  var header = sheet.getRange(1, 1, 1, Math.max(sheet.getLastColumn(), 7)).getValues()[0];
  if (!isGajiMasterHeaderRow_(header)) return null;
  return sheet;
}

function isGajiMasterHeaderRow_(headerRow) {
  if (!headerRow || !headerRow.length) return false;
  var text = '';
  for (var i = 0; i < headerRow.length; i++) {
    text += (headerRow[i] ? headerRow[i].toString() : '') + ' ';
  }
  text = text.toLowerCase();
  if (text.indexOf('tanggal') >= 0 && text.indexOf('sesi') >= 0 && text.indexOf('sku') >= 0) return false;
  return text.indexOf('karyawan') >= 0 || text.indexOf('gaji') >= 0 || text.indexOf('jobdesk') >= 0 || text.indexOf('jabatan') >= 0;
}

function getGajiMasterMap_() {
  return getCachedJson_(SHEET_CACHE_KEYS_.GAJI, function() {
    var sheet = getGajiSheet_();
    var map = {};
    if (!sheet) return map;
    var data = sheet.getDataRange().getValues();
    if (data.length < 2) return map;

    var headerRow = data[0];
    var cols = { nama: 0, jobdesk: 1, gajiPokok: 2, uangMakan: 3, tunjangan: 4, potongan: 5, keterangan: 6 };
    for (var c = 0; c < headerRow.length; c++) {
      var h = headerRow[c] ? headerRow[c].toString().trim().toLowerCase() : '';
      if (h.indexOf('karyawan') >= 0 || h === 'nama' || h === 'pegawai') cols.nama = c;
      else if (h.indexOf('jobdesk') >= 0 || h.indexOf('jabatan') >= 0) cols.jobdesk = c;
      else if (h.indexOf('gaji pokok') >= 0 || h === 'gaji') cols.gajiPokok = c;
      else if (h.indexOf('uang makan') >= 0) cols.uangMakan = c;
      else if (h.indexOf('tunjangan') >= 0) cols.tunjangan = c;
      else if (h.indexOf('potongan') >= 0) cols.potongan = c;
      else if (h.indexOf('keterangan') >= 0 || h.indexOf('catatan') >= 0) cols.keterangan = c;
    }

    for (var i = 1; i < data.length; i++) {
      var row = data[i];
      var nama = row[cols.nama] ? row[cols.nama].toString().trim() : '';
      if (!nama) continue;
      var key = normalizeEmployeeNameKey_(nama);
      map[key] = {
        nama: nama,
        jobdesk: row[cols.jobdesk] ? row[cols.jobdesk].toString().trim() : '',
        gajiPokok: parseSheetNumber(row[cols.gajiPokok]),
        uangMakan: parseSheetNumber(row[cols.uangMakan]),
        tunjangan: parseSheetNumber(row[cols.tunjangan]),
        potongan: parseSheetNumber(row[cols.potongan]),
        keterangan: row[cols.keterangan] ? row[cols.keterangan].toString().trim() : ''
      };
    }
    return map;
  });
}

function resolveGajiRatesForEmployee_(nama, jobdesk, gajiMasterMap, helperJobdeskMap) {
  var master = resolveGajiMasterEntry_(nama, gajiMasterMap);
  if (master) return master;

  var jobKey = jobdesk ? jobdesk.toString().trim().toLowerCase() : '';
  var helper = null;
  if (jobKey && helperJobdeskMap[jobKey]) {
    helper = helperJobdeskMap[jobKey];
  } else if (jobKey) {
    var helperKeys = Object.keys(helperJobdeskMap || {});
    for (var i = 0; i < helperKeys.length; i++) {
      var hk = helperKeys[i];
      if (jobKey.indexOf(hk) >= 0 || hk.indexOf(jobKey) >= 0) {
        helper = helperJobdeskMap[hk];
        break;
      }
    }
  }
  return {
    nama: nama,
    jobdesk: jobdesk || (helper ? helper.jobdesk : ''),
    gajiPokok: helper ? helper.gajiPokok : 0,
    uangMakan: helper ? helper.uangMakan : 0,
    tunjangan: helper ? (helper.tunjangan || 0) : 0,
    potongan: 0,
    keterangan: ''
  };
}

function getAbsensiSheet_() {
  return getSheetByNames(['ABSENSI', 'Absensi', 'absensi']);
}

function findAbsensiHeaderRowIndex_(data) {
  for (var i = 0; i < data.length; i++) {
    var row = data[i];
    for (var c = 0; c < row.length; c++) {
      if (row[c] && row[c].toString().trim().toLowerCase() === 'tanggal') {
        return i;
      }
    }
  }
  return -1;
}

function parseAbsensiColumnMap_(headerRow) {
  var cols = { tanggal: 1, nama: 2, masuk: 3, keluar: 4 };
  for (var c = 0; c < headerRow.length; c++) {
    var h = headerRow[c] ? headerRow[c].toString().trim().toLowerCase() : '';
    if (h === 'tanggal') cols.tanggal = c;
    else if (h === 'nama') cols.nama = c;
    else if (h.indexOf('masuk') >= 0) cols.masuk = c;
    else if (h.indexOf('keluar') >= 0) cols.keluar = c;
  }
  return cols;
}

function parseJamMenit_(val) {
  if (val === null || val === undefined || val === '') return null;
  if (val instanceof Date) {
    if (isNaN(val.getTime())) return null;
    return val.getHours() * 60 + val.getMinutes();
  }
  if (typeof val === 'number' && !isNaN(val)) {
    if (val >= 0 && val < 1) {
      return Math.round(val * 24 * 60) % (24 * 60);
    }
    return null;
  }
  var s = val.toString().trim();
  if (!s) return null;
  var m = s.match(/^(\d{1,2}):(\d{2})/);
  if (m) return parseInt(m[1], 10) * 60 + parseInt(m[2], 10);
  return null;
}

function formatJamAbsensiDisplay_(val) {
  var menit = parseJamMenit_(val);
  if (menit == null) return '';
  var h = Math.floor(menit / 60) % 24;
  var m = menit % 60;
  return (h < 10 ? '0' : '') + h + ':' + (m < 10 ? '0' : '') + m;
}

function calcDurasiMenitAbsensi_(menitMasuk, menitKeluar) {
  if (menitMasuk == null || menitKeluar == null) return 0;
  if (menitKeluar >= menitMasuk) return menitKeluar - menitMasuk;
  return (24 * 60 - menitMasuk) + menitKeluar;
}

function formatDurasiMenitAbsensi_(menit) {
  if (!menit || menit <= 0) return '-';
  var h = Math.floor(menit / 60);
  var m = menit % 60;
  if (h > 0 && m > 0) return h + ' jam ' + m + ' mnt';
  if (h > 0) return h + ' jam';
  return m + ' mnt';
}

function absensiEntryQuality_(e) {
  var q = 0;
  if (e.hadir) q += 2;
  if (e.lengkap) q += 4;
  if ((e.durasiMenit || 0) > 0) q += 1;
  return q;
}

function mergeAbsensiEntry_(a, b) {
  var jamMasuk = a.jamMasuk || b.jamMasuk;
  var jamKeluar = a.jamKeluar || b.jamKeluar;
  var menitMasuk = parseJamMenit_(jamMasuk);
  var menitKeluar = parseJamMenit_(jamKeluar);
  var hadir = menitMasuk != null;
  var lengkap = hadir && menitKeluar != null;
  var durasiMenit = calcDurasiMenitAbsensi_(menitMasuk, menitKeluar);
  return {
    tanggal: a.tanggal || b.tanggal,
    tanggalLabel: a.tanggalLabel || b.tanggalLabel,
    nama: a.nama || b.nama,
    jamMasuk: jamMasuk,
    jamKeluar: jamKeluar,
    hadir: hadir,
    lengkap: lengkap,
    durasiMenit: durasiMenit,
    durasiLabel: formatDurasiMenitAbsensi_(durasiMenit)
  };
}

function sortAbsensiEntries_(entries) {
  entries.sort(function(a, b) {
    if (a.tanggal !== b.tanggal) return a.tanggal < b.tanggal ? -1 : 1;
    return (a.nama || '').localeCompare(b.nama || '', 'id');
  });
  return entries;
}

function buildAbsensiEntryFromRow_(row, cols, rowDate) {
  var rawMasuk = row[cols.masuk];
  var rawKeluar = row[cols.keluar];
  var menitMasuk = parseJamMenit_(rawMasuk);
  var menitKeluar = parseJamMenit_(rawKeluar);
  var jamMasuk = formatJamAbsensiDisplay_(rawMasuk);
  var jamKeluar = formatJamAbsensiDisplay_(rawKeluar);
  var hadir = menitMasuk != null;
  var lengkap = hadir && menitKeluar != null;
  var durasiMenit = calcDurasiMenitAbsensi_(menitMasuk, menitKeluar);
  return {
    tanggal: formatDateIso(rowDate),
    tanggalLabel: formatDateIndonesian(rowDate),
    nama: row[cols.nama] ? row[cols.nama].toString().trim() : '',
    jamMasuk: jamMasuk,
    jamKeluar: jamKeluar,
    hadir: hadir,
    lengkap: lengkap,
    durasiMenit: durasiMenit,
    durasiLabel: formatDurasiMenitAbsensi_(durasiMenit)
  };
}

function getAbsensiEntriesInRange_(startDate, endDate) {
  var sheet = getAbsensiSheet_();
  if (!sheet) return [];
  var data = sheet.getDataRange().getValues();
  if (!data.length) return [];

  var headerIdx = findAbsensiHeaderRowIndex_(data);
  if (headerIdx < 0) return [];

  var cols = parseAbsensiColumnMap_(data[headerIdx]);
  var entries = [];

  for (var i = headerIdx + 1; i < data.length; i++) {
    var row = data[i];
    var nama = row[cols.nama] ? row[cols.nama].toString().trim() : '';
    if (!nama || nama.toLowerCase() === 'nama') continue;

    var rowDate = parseSheetDate(row[cols.tanggal]);
    if (!rowDate || !isDateInRange(rowDate, startDate, endDate)) continue;

    entries.push(buildAbsensiEntryFromRow_(row, cols, rowDate));
  }
  return entries;
}

function dedupeAbsensiEntries_(entries) {
  var map = {};
  for (var i = 0; i < entries.length; i++) {
    var e = entries[i];
    var dk = normalizeEmployeeNameKey_(e.nama) + '|' + (e.tanggal || '');
    if (!map[dk]) {
      map[dk] = e;
      continue;
    }
    var prev = map[dk];
    var prevQ = absensiEntryQuality_(prev);
    var nextQ = absensiEntryQuality_(e);
    if (nextQ > prevQ) {
      map[dk] = e;
    } else if (nextQ === prevQ) {
      map[dk] = mergeAbsensiEntry_(prev, e);
    }
  }
  return sortAbsensiEntries_(Object.keys(map).map(function(k) { return map[k]; }));
}

function aggregateAbsensiByNama_(entries) {
  var map = {};
  for (var i = 0; i < entries.length; i++) {
    var e = entries[i];
    var key = normalizeEmployeeNameKey_(e.nama);
    if (!map[key]) {
      map[key] = {
        nama: e.nama,
        hariCatat: 0,
        hariHadir: 0,
        hariLengkap: 0,
        hariAlpa: 0,
        totalMenitKerja: 0,
        detail: []
      };
    }
    var agg = map[key];
    agg.hariCatat++;
    if (e.hadir) agg.hariHadir++;
    else agg.hariAlpa++;
    if (e.lengkap) agg.hariLengkap++;
    agg.totalMenitKerja += e.durasiMenit || 0;
    agg.detail.push(e);
  }
  Object.keys(map).forEach(function(key) {
    map[key].detail = sortAbsensiEntries_(map[key].detail);
  });
  return map;
}

function buildEmployeeRoster_(personilList, gajiMasterMap, absensiMap, helperKaryawanList) {
  var roster = {};
  (helperKaryawanList || []).forEach(function(k) {
    upsertEmployeeRoster_(roster, k.nama, k.jobdesk || k.jabatan || '');
  });
  (personilList || []).forEach(function(p) {
    upsertEmployeeRoster_(roster, p.nama, p.jabatan || '');
  });
  Object.keys(gajiMasterMap || {}).forEach(function(key) {
    var g = gajiMasterMap[key];
    upsertEmployeeRoster_(roster, g.nama, g.jobdesk || '');
  });
  Object.keys(absensiMap || {}).forEach(function(key) {
    upsertEmployeeRoster_(roster, absensiMap[key].nama, '');
  });
  return roster;
}

function kasbonMapByKey_(kasbonMap, key) {
  var keys = Object.keys(kasbonMap || {});
  for (var i = 0; i < keys.length; i++) {
    var kNorm = normalizeEmployeeNameKey_(keys[i]);
    if (kNorm === key || employeeKeysMatch_(kNorm, key)) return kasbonMap[keys[i]];
  }
  return null;
}

function getGajiKaryawan(startDateStr, endDateStr, options) {
  try {
    return runPublicRead_(function() {
    var range = parsePayrollDateRange(startDateStr, endDateStr);
    if (!range) {
      throw new Error('Format tanggal tidak valid.');
    }
    if (range.endDate < range.startDate) {
      throw new Error('Tanggal akhir harus lebih besar atau sama dengan tanggal awal.');
    }
    var startDate = range.startDate;
    var endDate = range.endDate;

    var personilList = getPersonilDataCached_();
    var gajiMasterMap = getGajiMasterMap_();
    var helperJobdeskMap = getHelperJobdeskRates_();
    var helperKaryawanList = getHelperKaryawanList_();
    var helperKaryawanMap = getHelperKaryawanMap_();
    var absensiEntries = dedupeAbsensiEntries_(getAbsensiEntriesInRange_(startDate, endDate));
    var absensiMapRaw = aggregateAbsensiByNama_(absensiEntries);

    var roster = buildEmployeeRoster_(personilList, gajiMasterMap, absensiMapRaw, helperKaryawanList);

    var komisiMapRaw = buildKomisiJahitByNamaMap_(startDate, endDate);
    Object.keys(komisiMapRaw).forEach(function(k) {
      upsertEmployeeRoster_(roster, komisiMapRaw[k].nama, '');
    });

    var absensiMap = rekeyAbsensiMapToRoster_(absensiMapRaw, roster);
    var komisiMap = rekeyKomisiJahitMapToRoster_(komisiMapRaw, roster);

    var kasbonMap = getKasbonMapForRange(startDate, endDate);
    var rosterKeys = Object.keys(roster);
    rosterKeys.sort(function(a, b) {
      return roster[a].nama.localeCompare(roster[b].nama, 'id');
    });

    // Build personil + HELPER KARYAWAN Tipe Kerja map
    var personilTipeKerjaMap = {};
    for (var pi = 0; pi < personilList.length; pi++) {
      var pKey = normalizeEmployeeNameKey_(personilList[pi].nama);
      personilTipeKerjaMap[pKey] = personilList[pi].tipeKerja || resolveTipeKerja_('', personilList[pi].jabatan);
    }
    for (var hki = 0; hki < helperKaryawanList.length; hki++) {
      var hkItem = helperKaryawanList[hki];
      var hkKey = normalizeEmployeeNameKey_(hkItem.nama);
      if (!personilTipeKerjaMap[hkKey]) {
        personilTipeKerjaMap[hkKey] = hkItem.tipeKerja || resolveTipeKerja_('', hkItem.jobdesk);
      }
    }

    var hasil = rosterKeys.map(function(key) {
      var emp = roster[key];
      var helperK = resolveHelperKaryawanEntry_(emp.nama, helperKaryawanMap);
      var jobdesk = ratesJobdesk_(emp, gajiMasterMap, key, helperKaryawanMap);
      var rates = resolveGajiRatesForEmployee_(emp.nama, jobdesk, gajiMasterMap, helperJobdeskMap);
      var abs = absensiMap[key] || {
        hariCatat: 0, hariHadir: 0, hariLengkap: 0, hariAlpa: 0, totalMenitKerja: 0, detail: []
      };
      var komisiJahitEntry = komisiMap[key] || resolveKomisiJahitEntry_(emp.nama, key, komisiMapRaw);
      var komisiJahit = komisiJahitEntry ? (komisiJahitEntry.total || 0) : 0;
      var gajiPokokPerHari = rates.gajiPokok || 0;
      var uangMakanPerHari = rates.uangMakan || 0;
      // Uang makan = tarif per hari × hari hadir (ABSENSI)
      var hariKehadiran = abs.hariHadir || 0;
      var gajiPokokTotal = gajiPokokPerHari * hariKehadiran;
      var uangMakanTotal = uangMakanPerHari * hariKehadiran;
      var tunjangan = rates.tunjangan || 0;
      var potongan = rates.potongan || 0;

      var totalGaji = gajiPokokTotal + uangMakanTotal + tunjangan + komisiJahit - potongan;
      var kb = kasbonMap[emp.nama] || kasbonMapByKey_(kasbonMap, key) || { bayar: 0, sisa: 0, autoBayar: 0 };
      var kasbonBayar = kb.bayar || 0;
      var kasbonSisa = kb.sisa || 0;

      return {
        nama: emp.nama,
        jobdesk: jobdesk,
        jabatan: jobdesk,
        tipeKerja: personilTipeKerjaMap[key] ||
          (helperK ? resolveTipeKerja_('', helperK.jobdesk) : resolveTipeKerja_('', jobdesk)),
        gajiPokok: gajiPokokTotal,
        gajiPokokPerHari: gajiPokokPerHari,
        uangMakanPerHari: uangMakanPerHari,
        uangMakanTotal: uangMakanTotal,
        hariHadir: hariKehadiran,
        hariLengkap: abs.hariLengkap,
        hariAlpa: abs.hariAlpa,
        hariCatat: abs.hariCatat,
        jamKerjaJam: Math.round((abs.totalMenitKerja / 60) * 10) / 10,
        tunjangan: tunjangan,
        potongan: potongan,
        pendapatanJahit: komisiJahit,
        komisiJahit: komisiJahit,
        hariKerjaJahit: komisiJahitEntry ? (komisiJahitEntry.hariKerjaCount || 0) : 0,
        detailJahit: komisiJahitEntry ? (komisiJahitEntry.detail || []) : [],
        totalGaji: totalGaji,
        kasbonBayar: kasbonBayar,
        kasbonSisa: kasbonSisa,
        gajiBersih: totalGaji - kasbonBayar,
        sumberGaji: resolveGajiMasterEntry_(emp.nama, gajiMasterMap) ? 'GAJI' :
          ((rates.gajiPokok || rates.uangMakan) ? 'HELPER-GAJI' : 'MANUAL'),
        sumberJobdesk: helperK && helperK.jobdesk ? 'HELPER-KARYAWAN' :
          (resolveGajiMasterEntry_(emp.nama, gajiMasterMap) ? 'GAJI' : 'PERSONIL'),
        absensiDetail: (abs.detail || []).map(function(d) {
          return {
            tanggal: d.tanggal,
            tanggalLabel: d.tanggalLabel || d.tanggal,
            nama: emp.nama,
            jamMasuk: d.jamMasuk || '',
            jamKeluar: d.jamKeluar || '',
            hadir: !!d.hadir,
            lengkap: !!d.lengkap,
            durasiMenit: d.durasiMenit || 0,
            durasiLabel: d.durasiLabel || formatDurasiMenitAbsensi_(d.durasiMenit || 0)
          };
        })
      };
    });

    return {
      status: 'success',
      data: hasil,
      kasbon: kasbonMap,
      periode: {
        start: formatDateIso(startDate),
        end: formatDateIso(endDate),
        startLabel: formatDateIndonesian(startDate),
        endLabel: formatDateIndonesian(endDate)
      },
      ringkasan: {
        totalKaryawan: hasil.length,
        totalHariHadir: hasil.reduce(function(s, r) { return s + (r.hariHadir || 0); }, 0),
        totalGajiBersih: hasil.reduce(function(s, r) { return s + (r.gajiBersih || 0); }, 0),
        totalAbsensi: absensiEntries.length,
        punyaSheetAbsensi: !!getAbsensiSheet_(),
        punyaSheetGaji: !!getGajiSheet_(),
        punyaHelperKaryawan: helperKaryawanList.length > 0,
        punyaHelperGajiJobdesk: Object.keys(helperJobdeskMap).length > 0,
        jumlahHelperKaryawan: helperKaryawanList.length,
        jumlahHelperJobdesk: Object.keys(helperJobdeskMap).length
      }
    };
    });
  } catch (e) {
    logError_('getGajiKaryawan', e);
    return respondError_(e);
  }
}

function ensureGajiSheet_() {
  var ss = getAppSpreadsheet_();
  var sheet = getGajiSheet_();
  if (!sheet) {
    sheet = ss.insertSheet('GAJI');
    sheet.getRange(1, 1, 1, 7).setValues([[
      'Karyawan', 'Jobdesk', 'Gaji Pokok', 'Uang Makan', 'Tunjangan', 'Potongan', 'Keterangan'
    ]]);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function initGajiSheetFromPersonil() {
  try {
    return runWithScriptLock_(function() {
      var sheet = ensureGajiSheet_();
      var personil = getPersonilDataCached_();
      var helperKaryawan = getHelperKaryawanList_();
      var sourceList = helperKaryawan.length ? helperKaryawan : personil;
      var helperMap = getHelperJobdeskRates_();
      var rows = [];
      for (var i = 0; i < sourceList.length; i++) {
        var p = sourceList[i];
        var jobKey = (p.jobdesk || p.jabatan || '').toLowerCase();
        var helper = helperMap[jobKey] || null;
        if (!helper && jobKey) {
          var hkeys = Object.keys(helperMap);
          for (var j = 0; j < hkeys.length; j++) {
            if (jobKey.indexOf(hkeys[j]) >= 0 || hkeys[j].indexOf(jobKey) >= 0) {
              helper = helperMap[hkeys[j]];
              break;
            }
          }
        }
        rows.push([
          p.nama,
          p.jabatan || '',
          helper ? formatRupiahForSheet(helper.gajiPokok) : 0,
          helper ? formatRupiahForSheet(helper.uangMakan) : 0,
          helper ? formatRupiahForSheet(helper.tunjangan || 0) : 0,
          0,
          ''
        ]);
      }
      if (rows.length) {
        var lastRow = sheet.getLastRow();
        if (lastRow > 1) sheet.deleteRows(2, lastRow - 1);
        sheet.getRange(2, 1, rows.length, 7).setValues(rows);
      }
      SpreadsheetApp.flush();
      return { status: 'success', message: 'Sheet GAJI siap dengan ' + rows.length + ' karyawan dari HELPER KARYAWAN + tarif HELPER GAJI.' };
    });
  } catch (e) {
    logError_('initGajiSheetFromPersonil', e);
    return respondError_(e);
  }
}

// ==========================================
// FITUR 8: BIAYA OPERASIONAL
// Kolom sheet: A=Tanggal, B=Kategori, C=Keterangan, D=Jumlah (Rp), E=SUMBER DANA, F=ID
// ==========================================

function formatSumberDanaForSheet_(norm) {
  if (norm === 'Cash') return 'Petty Cash';
  if (norm === 'Debit') return 'Saldo Debit';
  return norm ? norm.toString().trim() : '';
}

function formatArusKasSumberForSheet_(jenisNorm) {
  if (jenisNorm === 'Petty Cash') return 'Petty Cash';
  return 'Saldo Debit';
}

function normalizeMetodePembayaranKas_(val) {
  if (!val) return '';
  var s = val.toString().trim().toLowerCase();
  if (s.indexOf('petty') >= 0 || s === 'cash' || s === 'tunai') return 'Cash';
  if (s.indexOf('debit') >= 0 || s.indexOf('saldo') >= 0) return 'Debit';
  var raw = val.toString().trim();
  if (raw === 'Debit' || raw === 'Cash') return raw;
  return '';
}

function isValidMetodePembayaranKas_(val) {
  return val === 'Debit' || val === 'Cash';
}

function collectBiayaKategoriList_(sheet) {
  if (!sheet) return [];
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  var values = sheet.getRange(2, 2, lastRow - 1, 1).getValues();
  var seen = {};
  var list = [];
  for (var i = 0; i < values.length; i++) {
    var k = values[i][0] ? values[i][0].toString().trim() : '';
    if (!k || seen[k]) continue;
    seen[k] = true;
    list.push(k);
  }
  list.sort(function(a, b) { return a.localeCompare(b, 'id'); });
  return list;
}

function collectPembelianSupplierList_(sheet) {
  if (!sheet) return [];
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  var values = sheet.getRange(2, 3, lastRow - 1, 1).getValues();
  var seen = {};
  var list = [];
  for (var i = 0; i < values.length; i++) {
    var s = values[i][0] ? values[i][0].toString().trim() : '';
    if (!s || seen[s]) continue;
    seen[s] = true;
    list.push(s);
  }
  list.sort(function(a, b) { return a.localeCompare(b, 'id'); });
  return list;
}

function getBiayaOperasional(filterPayload) {
  try {
    return runPublicRead_(function() {
    var sheet = getSheetByNames(['CATATAN BIAYA OPERASIONAL', 'CATATAN_OPERASIONAL']);
    if (!sheet) {
      return { status: 'error', message: "Sheet 'CATATAN BIAYA OPERASIONAL' tidak ditemukan." };
    }

    var filter = normalizeServerListFilter_(filterPayload);
    ensureTransactionIdHeader_(sheet, TX_ID_COL_.BIAYA_OPS);
    backfillMissingTransactionIds_(sheet, TX_ID_COL_.BIAYA_OPS, 'BO');
    var auditLayout = ensureAuditColumns_(sheet);

    var data = sheet.getDataRange().getValues();
    if (data.length < 2) {
      return { status: 'success', data: [], kategoriList: [] };
    }

    var kategoriList = collectBiayaKategoriList_(sheet);
    var result = [];
    for (var i = 1; i < data.length; i++) {
      var row = data[i];
      if (isRowVoid_(row, auditLayout)) continue; // VOID / AUDIT
      var kategori = row[1] ? row[1].toString().trim() : '';
      var keterangan = row[2] ? row[2].toString().trim() : '';
      var jumlah = parseSheetNumber(row[3]);
      var rowDate = parseSheetDate(row[0]);

      if (!kategori && !keterangan && jumlah === 0) continue;
      if (!rowDate && !kategori) continue;
      if (filter.kategori !== 'ALL' && kategori !== filter.kategori) continue;
      if (!matchesServerDateFilter_(row[0], filter)) continue;

      result.push({
        id: readRowStableId_(row, TX_ID_COL_.BIAYA_OPS, i + 1, 'BO'),
        tanggal: rowDate ? formatDateIso(rowDate) : (row[0] ? row[0].toString().trim() : ''),
        kategori: kategori,
        deskripsi: keterangan,
        jumlah: jumlah,
        metodePembayaran: row.length > 4 && row[4] ? normalizeMetodePembayaranKas_(row[4]) : ''
      });
    }

    result.sort(function(a, b) {
      var cmp = compareSheetDatesDesc(a.tanggal, b.tanggal);
      return filter.sortAsc ? -cmp : cmp;
    });

    return { status: 'success', data: result, kategoriList: kategoriList };
    });
  } catch (e) {
    logError_('getBiayaOperasional', e);
    return respondError_(e);
  }
}

function addBiayaOperasional(tanggalStr, kategori, keterangan, jumlah, metodePembayaran) {
  try {
    return runWithScriptLock_(function() {
      var sheet = getSheetByNames(['CATATAN BIAYA OPERASIONAL', 'CATATAN_OPERASIONAL']);
      if (!sheet) {
        throw new Error("Sheet 'CATATAN BIAYA OPERASIONAL' tidak ditemukan.");
      }

      var pembayaranNorm = normalizeMetodePembayaranKas_(metodePembayaran);
      if (!isValidMetodePembayaranKas_(pembayaranNorm)) {
        throw new Error('Pilih sumber dana: Saldo Debit atau Petty Cash.');
      }

      var rowDate = parseSheetDate(tanggalStr) || parseSheetDate(tanggalStr + 'T00:00:00');
      var tanggalWrite = rowDate ? formatDateIso(rowDate) : tanggalStr;
      var jumlahNum = parseSheetNumber(jumlah);
      if (jumlahNum <= 0) {
        throw new Error('Jumlah harus lebih dari 0.');
      }

      kategori = validateStringLength_(kategori || 'Lain-lain', 'Kategori', STRING_LIMIT_NAMA);
      keterangan = validateStringLength_(keterangan || '', 'Keterangan', STRING_LIMIT_KETERANGAN);

      if (isKasbonKategori_(kategori)) {
        throw new Error('Kasbon bukan Biaya Operasional. Silakan input dari menu Kasbon.');
      }

      ensureAuditColumns_(sheet);
      var lastRow = sheet.getLastRow();
      var newBiayaRow = lastRow + 1;
      var biayaId = generateTransactionId_('BO');
      var auditLayout = ensureAuditColumns_(sheet);
      var biayaColCount = Math.max(TX_ID_COL_.BIAYA_OPS, auditLayout.voidReasonCol + 1);
      var biayaRow = new Array(biayaColCount).fill('');
      biayaRow[0] = tanggalWrite;
      biayaRow[1] = kategori;
      biayaRow[2] = keterangan;
      biayaRow[3] = formatRupiahForSheet(jumlahNum);
      biayaRow[4] = formatSumberDanaForSheet_(pembayaranNorm);
      biayaRow[TX_ID_COL_.BIAYA_OPS - 1] = biayaId;
      sheet.getRange(newBiayaRow, 1, 1, biayaColCount).setValues([biayaRow]);
      applySheetNumberFormat_(sheet.getRange(newBiayaRow, 4), SHEET_FMT_RUPIAH);

      try {
        appendArusKasKeluarIntegrated_(
          tanggalWrite,
          pembayaranNorm,
          jumlahNum,
          buildBiayaOpsArusKasKeterangan_(kategori, keterangan),
          mapBiayaKategoriToArusKas_(kategori),
          biayaId,
          SOURCE_TYPE_.BIAYA_OPS
        );
      } catch (arusErr) {
        sheet.deleteRow(newBiayaRow);
        throw arusErr;
      }

      SpreadsheetApp.flush();

      return { status: 'success', id: biayaId, message: 'Data berhasil ditambahkan & tercatat di Arus Kas.' };
    });
  } catch (e) {
    logError_('handler', e);
    return respondError_(e);
  }
}

function voidBiayaOperasionalEntry_(idOrRowId, reason) {
  var sheet = getSheetByNames(['CATATAN BIAYA OPERASIONAL', 'CATATAN_OPERASIONAL']);
  if (!sheet) throw new Error("Sheet 'CATATAN BIAYA OPERASIONAL' tidak ditemukan.");

  var idx = findTransactionRowById_(sheet, TX_ID_COL_.BIAYA_OPS, idOrRowId);
  if (!idx) throw new Error('Data biaya operasional tidak ditemukan.');

  var colCount = Math.max(sheet.getLastColumn(), TX_ID_COL_.BIAYA_OPS);
  var rowData = sheet.getRange(idx, 1, 1, colCount).getValues()[0];
  var auditLayout = ensureAuditColumns_(sheet);
  if (isRowVoid_(rowData, auditLayout)) throw new Error('Transaksi biaya operasional sudah dibatalkan.');

  var biayaId = readRowStableId_(rowData, TX_ID_COL_.BIAYA_OPS, idx, 'BO');
  markRowVoid_(sheet, idx, reason || 'Batalkan biaya operasional', auditLayout);
  voidDerivedArusKasBySourceId_(biayaId, reason || 'Batalkan biaya operasional');

  SpreadsheetApp.flush();
  return {
    status: 'success',
    message: 'Transaksi biaya operasional berhasil dibatalkan. Arus Kas terkait juga dibatalkan.'
  };
}

function deleteBiayaOperasional(idOrRowId) {
  try {
    return runWithScriptLock_(function() {
      return voidBiayaOperasionalEntry_(idOrRowId, 'Batalkan biaya operasional');
    });
  } catch (e) {
    logError_('deleteBiayaOperasional', e);
    return respondError_(e);
  }
}

// ==========================================
// FITUR 9: KATEGORI DARI HELPER
// ==========================================

function getKategoriOperasional() {
  try {
    return runPublicRead_(function() {
    var sheet = getAppSpreadsheet_().getSheetByName('HELPER');
    if (!sheet) {
      return { status: 'success', data: [] };
    }
    var lastRow = sheet.getLastRow();
    if (lastRow < 2) {
      return { status: 'success', data: [] };
    }
    var data = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    var kategori = [];
    for (var i = 0; i < data.length; i++) {
      var val = data[i][0] ? data[i][0].toString().trim() : '';
      if (!val) continue;
      if (val.toUpperCase().indexOf('KATEGORI') >= 0) continue;
      if (val.charAt(0) === '(') continue;
      kategori.push(val);
    }
    return { status: 'success', data: kategori };
    });
  } catch (e) {
    logError_('getKategoriOperasional', e);
    return respondError_(e);
  }
}

// ==========================================
// FITUR 10: SATUAN DARI HELPER
// ==========================================

function getSatuanList() {
  try {
    return runPublicRead_(function() {
    var sheet = getAppSpreadsheet_().getSheetByName('HELPER');
    if (!sheet) {
      return { status: 'success', data: [] };
    }
    var lastRow = sheet.getLastRow();
    if (lastRow < 2) {
      return { status: 'success', data: [] };
    }
    var data = sheet.getRange(2, 2, lastRow - 1, 1).getValues();
    var satuan = [];
    var seen = {};
    for (var i = 0; i < data.length; i++) {
      var val = data[i][0] ? data[i][0].toString().trim() : '';
      if (!val) continue;
      if (val.toUpperCase() === 'SATUAN') continue;
      try {
        var norm = normalizeSatuanStock(val);
        if (!seen[norm]) {
          seen[norm] = true;
          satuan.push(norm);
        }
      } catch (ignore) {}
    }
    if (!satuan.length) {
      satuan = STOCK_SATUAN_ALLOWED.slice();
    }
    return { status: 'success', data: satuan };
    });
  } catch (e) {
    logError_('getSatuanList', e);
    return respondError_(e);
  }
}

// ==========================================
// FITUR 10b: BAHAN BAKU DARI JURNAL STOCK
// ==========================================

function getBahanBakuList() {
  try {
    return runPublicRead_(function() {
    var opnameSheet = getStockOpnameSheet();
    if (!opnameSheet) {
      return { status: 'error', message: "Sheet 'STOCK OPNAME' tidak ditemukan." };
    }

    var opData = opnameSheet.getDataRange().getValues();
    var seen = {};
    var list = [];
    for (var j = 1; j < opData.length; j++) {
      var oname = opData[j][0] ? opData[j][0].toString().trim() : '';
      if (!oname || oname.toUpperCase() === 'DAFTAR NAMA PRODUK' || seen[oname]) continue;
      seen[oname] = true;
      list.push(oname);
    }

    list.sort(function(a, b) { return a.localeCompare(b, 'id'); });
    return { status: 'success', data: list };
    });
  } catch (e) {
    logError_('getBahanBakuList', e);
    return respondError_(e);
  }
}

// ==========================================
// FITUR 11: PEMBELIAN BAHAN BAKU
// ==========================================

function normalizeMetodeBayar(metode) {
  if (!metode) return '';
  var s = metode.toString().trim().toLowerCase();
  if (s === 'whatsapp' || s === 'wa') return 'WhatsApp';
  if (s === 'marketplace' || s === 'market place') return 'Marketplace';
  if (s === 'offline') return 'Offline';
  var raw = metode.toString().trim();
  if (raw === 'WhatsApp' || raw === 'Marketplace' || raw === 'Offline') return raw;
  return raw;
}

function isValidMetodeBayar(metode) {
  return metode === 'WhatsApp' || metode === 'Marketplace' || metode === 'Offline';
}

function getColumnDataValidationValues_(sheet, column, sampleRow) {
  if (!sheet || !column) return null;
  var row = sampleRow || 2;
  if (row < 1) row = 1;
  var rule = sheet.getRange(row, column).getDataValidation();
  if (!rule) return null;

  var criteriaType = rule.getCriteriaType();
  var criteria = rule.getCriteriaValues();
  if (!criteria || !criteria.length) return null;

  if (criteriaType === SpreadsheetApp.DataValidationCriteria.VALUE_IN_LIST) {
    var list = criteria[0];
    if (!list || !list.length) return null;
    var out = [];
    for (var i = 0; i < list.length; i++) {
      if (list[i] !== null && list[i] !== undefined && list[i] !== '') {
        out.push(list[i].toString().trim());
      }
    }
    return out.length ? out : null;
  }

  if (criteriaType === SpreadsheetApp.DataValidationCriteria.VALUE_IN_RANGE) {
    var ref = criteria[0];
    if (ref && typeof ref.getValues === 'function') {
      var vals = ref.getValues();
      var rangeOut = [];
      for (var r = 0; r < vals.length; r++) {
        for (var c = 0; c < vals[r].length; c++) {
          if (vals[r][c] !== null && vals[r][c] !== undefined && vals[r][c] !== '') {
            rangeOut.push(vals[r][c].toString().trim());
          }
        }
      }
      return rangeOut.length ? rangeOut : null;
    }
  }

  return null;
}

function resolveValueAgainstValidationList_(value, allowedList, fieldLabel) {
  var input = value ? value.toString().trim() : '';
  if (!input) {
    throw new Error(fieldLabel + ' wajib diisi.');
  }
  if (!allowedList || !allowedList.length) {
    return input;
  }
  for (var i = 0; i < allowedList.length; i++) {
    var allowed = allowedList[i] ? allowedList[i].toString().trim() : '';
    if (!allowed) continue;
    if (allowed === input) return allowed;
    if (allowed.toLowerCase() === input.toLowerCase()) return allowed;
  }
  throw new Error(
    fieldLabel + " '" + input + "' tidak sesuai daftar validasi sheet. " +
    'Pastikan nama terdaftar di STOCK OPNAME atau pilih dari dropdown.'
  );
}

function getStockOpnameCanonicalName_(nama) {
  var sheet = getStockOpnameSheet();
  if (!sheet || !nama) return null;
  var rowIndex = findStockOpnameRowIndex_(sheet, nama);
  if (rowIndex <= 0) return null;
  var exact = sheet.getRange(rowIndex, 1).getValue();
  return exact ? exact.toString().trim() : null;
}

function resolveNamaBahanForPembelian_(pembelianSheet, nama) {
  var canonical = getStockOpnameCanonicalName_(nama);
  if (canonical) return canonical;

  var allowed = getColumnDataValidationValues_(pembelianSheet, 2);
  if (allowed && allowed.length) {
    return resolveValueAgainstValidationList_(nama, allowed, 'Nama bahan baku');
  }

  throw new Error(
    "Nama bahan '" + (nama || '') + "' belum terdaftar di STOCK OPNAME. " +
    'Tambahkan produk di Stock Opname terlebih dahulu.'
  );
}

function resolveSatuanForPembelian_(pembelianSheet, satuan, namaCanonical) {
  var satuanNorm = normalizeSatuanStock(satuan);
  var allowed = getColumnDataValidationValues_(pembelianSheet, 5);
  if (!allowed || !allowed.length) return satuanNorm;

  try {
    return resolveValueAgainstValidationList_(satuanNorm, allowed, 'Satuan');
  } catch (err) {
    var opSheet = getStockOpnameSheet();
    if (opSheet && namaCanonical) {
      var rowIndex = findStockOpnameRowIndex_(opSheet, namaCanonical);
      if (rowIndex > 0) {
        var opSatuan = opSheet.getRange(rowIndex, 3).getValue();
        if (opSatuan) {
          return resolveValueAgainstValidationList_(opSatuan, allowed, 'Satuan');
        }
      }
    }
    throw err;
  }
}

function resolveMetodeBayarForPembelian_(pembelianSheet, metodeNorm) {
  var allowed = getColumnDataValidationValues_(pembelianSheet, 10);
  if (!allowed || !allowed.length) return metodeNorm;
  return resolveValueAgainstValidationList_(metodeNorm, allowed, 'Metode bayar');
}

function resolvePembayaranForPembelian_(pembelianSheet, pembayaranNorm) {
  var formatted = formatSumberDanaForSheet_(pembayaranNorm);
  var allowed = getColumnDataValidationValues_(pembelianSheet, 9);
  if (!allowed || !allowed.length) return formatted;
  return resolveValueAgainstValidationList_(formatted, allowed, 'Sumber Dana');
}

function getPembelianBahanBaku(filterPayload) {
  try {
    return runPublicRead_(function() {
    var sheet = getSheetByNames(['CATATAN PEMBELIAN BAHAN BAKU', 'CATATAN_BAHAN_BAKU']);
    if (!sheet) {
      return { status: 'error', message: "Sheet 'CATATAN PEMBELIAN BAHAN BAKU' tidak ditemukan." };
    }

    var filter = normalizeServerListFilter_(filterPayload);
    ensureTransactionIdHeader_(sheet, TX_ID_COL_.PEMBELIAN_BB);
    backfillMissingTransactionIds_(sheet, TX_ID_COL_.PEMBELIAN_BB, 'PB');
    var auditLayout = ensureAuditColumns_(sheet);

    var data = sheet.getDataRange().getValues();
    if (data.length < 2) {
      return { status: 'success', data: [], supplierList: [] };
    }

    var supplierList = collectPembelianSupplierList_(sheet);
    var result = [];
    for (var i = 1; i < data.length; i++) {
      var row = data[i];
      if (isRowVoid_(row, auditLayout)) continue; // VOID / AUDIT
      var namaBahan = row[1] ? row[1].toString().trim() : '';
      if (!namaBahan) continue;

      var supplier = row[2] ? row[2].toString().trim() : '';
      var metodeBayar = row.length > 9 && row[9] ? normalizeMetodeBayar(row[9]) : '';
      if (filter.supplier !== 'ALL' && supplier !== filter.supplier) continue;
      if (filter.metodeBayar !== 'ALL' && metodeBayar !== filter.metodeBayar) continue;
      if (!matchesServerDateFilter_(row[0], filter)) continue;

      var rowDate = parseSheetDate(row[0]);
      result.push({
        id: readRowStableId_(row, TX_ID_COL_.PEMBELIAN_BB, i + 1, 'PB'),
        tanggal: rowDate ? formatDateIso(rowDate) : (row[0] ? row[0].toString().trim() : ''),
        namaBahan: namaBahan,
        supplier: supplier,
        jumlah: parseSheetNumber(row[3]),
        satuan: row[4] ? row[4].toString().trim() : '',
        hargaSatuan: parseSheetNumber(row[5]),
        total: parseSheetNumber(row[6]),
        catatan: row[7] ? row[7].toString().trim() : '',
        metodeBayar: metodeBayar,
        metodePembayaran: row.length > 8 && row[8] ? normalizeMetodePembayaranKas_(row[8]) : ''
      });
    }

    result.sort(function(a, b) {
      var cmp = compareSheetDatesDesc(a.tanggal, b.tanggal);
      return filter.sortAsc ? -cmp : cmp;
    });

    return { status: 'success', data: result, supplierList: supplierList };
    });
  } catch (e) {
    logError_('getPembelianBahanBaku', e);
    return respondError_(e);
  }
}

function addPembelianBahanBaku(tanggalStr, namaBahan, supplier, jumlah, satuan, hargaSatuan, total, catatan, metodeBayar, metodePembayaran, statusPembayaran, jumlahDp) {
  try {
    return runWithScriptLock_(function() {
      var sheet = getSheetByNames(['CATATAN PEMBELIAN BAHAN BAKU', 'CATATAN_BAHAN_BAKU']);
      if (!sheet) {
        throw new Error("Sheet 'CATATAN PEMBELIAN BAHAN BAKU' tidak ditemukan.");
      }

      // Normalize statusPembayaran — default to 'Lunas' for backward compatibility
      var statusPembayaranNorm = 'Lunas';
      if (statusPembayaran) {
        var spLower = statusPembayaran.toString().trim().toLowerCase();
        if (spLower === 'dp') statusPembayaranNorm = 'DP';
        else if (spLower === 'tempo') statusPembayaranNorm = 'Tempo';
        else statusPembayaranNorm = 'Lunas';
      }

      var metodeNorm = normalizeMetodeBayar(metodeBayar);
      if (!isValidMetodeBayar(metodeNorm)) {
        throw new Error('Pilih metode bayar: WhatsApp, Marketplace, atau Offline.');
      }

      // Sumber dana validation: required for Lunas and DP (since they create Arus Kas), optional for Tempo
      var pembayaranNorm = normalizeMetodePembayaranKas_(metodePembayaran);
      if (statusPembayaranNorm !== 'Tempo') {
        if (!isValidMetodePembayaranKas_(pembayaranNorm)) {
          throw new Error('Pilih sumber dana: Saldo Debit atau Petty Cash.');
        }
      }

      var nama = validateStringLength_(namaBahan ? namaBahan.toString().trim() : '', 'Nama bahan', STRING_LIMIT_NAMA);
      if (!nama) {
        throw new Error('Pilih nama bahan baku.');
      }
      nama = resolveNamaBahanForPembelian_(sheet, nama);

      var rowDate = parseSheetDate(tanggalStr) || parseSheetDate(tanggalStr + 'T00:00:00');
      var tanggalWrite = rowDate ? rowDate : tanggalStr;
      var jumlahNum = parseSheetNumber(jumlah);
      if (jumlahNum <= 0) {
        throw new Error('Jumlah harus lebih dari 0.');
      }

      var hargaNum = parseSheetNumber(hargaSatuan);
      var totalNum = parseSheetNumber(total);
      if (hargaNum <= 0 && totalNum <= 0) {
        throw new Error('Masukkan harga satuan atau total pembayaran.');
      }
      if (totalNum > 0) {
        hargaNum = totalNum / jumlahNum;
      } else if (hargaNum > 0) {
        totalNum = hargaNum * jumlahNum;
      }

      // DP validation: jumlahDp must be > 0 and < total
      var jumlahDpNum = 0;
      if (statusPembayaranNorm === 'DP') {
        jumlahDpNum = parseSheetNumber(jumlahDp);
        if (jumlahDpNum <= 0 || jumlahDpNum >= totalNum) {
          throw new Error('Jumlah DP harus lebih dari 0 dan kurang dari total pembelian.');
        }
      }

      var satuanNorm = '';
      if (satuan) {
        satuanNorm = normalizeSatuanStock(satuan);
      } else {
        var opSheet = getStockOpnameSheet();
        if (opSheet) {
          var opRow = findStockOpnameRowIndex_(opSheet, nama);
          if (opRow > 0) {
            var opSatuan = opSheet.getRange(opRow, 3).getValue();
            if (opSatuan) satuanNorm = normalizeSatuanStock(opSatuan);
          }
        }
      }
      if (!satuanNorm) {
        throw new Error('Pilih satuan yang valid (kg, pax, liter, roll, pcs, yard, meter).');
      }
      satuanNorm = resolveSatuanForPembelian_(sheet, satuanNorm, nama);
      metodeNorm = resolveMetodeBayarForPembelian_(sheet, metodeNorm);
      var sumberSheet = statusPembayaranNorm === 'Tempo' ? '' : resolvePembayaranForPembelian_(sheet, pembayaranNorm);

      var lastRow = sheet.getLastRow();
      var newPembelianRow = lastRow + 1;
      var pembelianId = generateTransactionId_('PB');
      supplier = validateStringLength_(supplier || '', 'Supplier', STRING_LIMIT_NAMA);
      catatan = validateStringLength_(catatan || '', 'Catatan', STRING_LIMIT_KETERANGAN);

      ensureAuditColumns_(sheet);
      var auditLayout = ensureAuditColumns_(sheet);
      var pbColCount = Math.max(11, auditLayout.voidReasonCol + 1);
      var pbRow = new Array(pbColCount).fill('');
      pbRow[0] = tanggalWrite;
      pbRow[1] = nama;
      pbRow[2] = supplier;
      pbRow[3] = formatDecimalForSheet(jumlahNum);
      pbRow[4] = satuanNorm;
      pbRow[5] = formatRupiahForSheet(hargaNum);
      pbRow[6] = formatRupiahForSheet(totalNum);
      pbRow[7] = catatan;
      pbRow[8] = sumberSheet;
      pbRow[9] = metodeNorm;
      pbRow[TX_ID_COL_.PEMBELIAN_BB - 1] = pembelianId;

      try {
        sheet.getRange(newPembelianRow, 1, 1, pbColCount).setValues([pbRow]);
      } catch (writeErr) {
        var wmsg = writeErr && writeErr.message ? writeErr.message : String(writeErr);
        if (wmsg.indexOf('validasi') >= 0 || wmsg.toLowerCase().indexOf('validation') >= 0) {
          throw new Error(
            'Data tidak sesuai aturan validasi sheet pembelian. ' +
            'Pastikan nama bahan ada di STOCK OPNAME, satuan/metode bayar/pembayaran sesuai dropdown.'
          );
        }
        throw writeErr;
      }
      applySheetNumberFormat_(sheet.getRange(newPembelianRow, 4), SHEET_FMT_DECIMAL);
      applySheetNumberFormat_(sheet.getRange(newPembelianRow, 6, 1, 2), SHEET_FMT_RUPIAH);

      // === Jurnal Stock + Stock Opname (always, regardless of payment status) ===
      var jsSheet = getJurnalStockSheet();
      var jsRowBefore = jsSheet ? jsSheet.getLastRow() : 0;
      try {
        appendJurnalStockEntry_(tanggalStr, nama, 'Pemasukan', jumlahNum, satuanNorm, true, pembelianId, 'Pembelian Bahan Baku', SOURCE_TYPE_.PEMBELIAN_BB);
      } catch (journalErr) {
        sheet.deleteRow(newPembelianRow);
        throw journalErr;
      }

      // === Arus Kas Keluar (depends on statusPembayaran) ===
      var arusKet = buildPembelianBbArusKasKeterangan_(nama, supplier, metodeNorm);
      var arusKasCreated = false;

      if (statusPembayaranNorm === 'Lunas') {
        // Full Arus Kas Keluar for total amount
        try {
          appendArusKasKeluarIntegrated_(
            rowDate ? formatDateIso(rowDate) : tanggalStr,
            pembayaranNorm,
            totalNum,
            arusKet,
            'Pembelian Bahan Baku',
            pembelianId,
            SOURCE_TYPE_.PEMBELIAN_BB
          );
          arusKasCreated = true;
        } catch (arusErr) {
          if (jsSheet && jsSheet.getLastRow() > jsRowBefore) {
            try { updateStockOpnameBalance_(nama, -jumlahNum, satuanNorm); } catch (ignore) {}
            jsSheet.deleteRow(jsSheet.getLastRow());
          }
          sheet.deleteRow(newPembelianRow);
          throw arusErr;
        }
      } else if (statusPembayaranNorm === 'DP') {
        // Partial Arus Kas Keluar for DP amount only
        try {
          var dpKet = arusKet + ' [DP]';
          appendArusKasKeluarIntegrated_(
            rowDate ? formatDateIso(rowDate) : tanggalStr,
            pembayaranNorm,
            jumlahDpNum,
            dpKet,
            'Pembelian Bahan Baku',
            pembelianId,
            SOURCE_TYPE_.PEMBELIAN_BB
          );
          arusKasCreated = true;
        } catch (arusErr) {
          if (jsSheet && jsSheet.getLastRow() > jsRowBefore) {
            try { updateStockOpnameBalance_(nama, -jumlahNum, satuanNorm); } catch (ignore) {}
            jsSheet.deleteRow(jsSheet.getLastRow());
          }
          sheet.deleteRow(newPembelianRow);
          throw arusErr;
        }
      }
      // Tempo: no Arus Kas entry created

      // === Hutang Supplier (for DP and Tempo) ===
      var hutangId = '';
      if (statusPembayaranNorm === 'DP' || statusPembayaranNorm === 'Tempo') {
        var hutangAmount = statusPembayaranNorm === 'DP' ? (totalNum - jumlahDpNum) : totalNum;
        try {
          hutangId = createHutangSupplierFromPembelian_(
            rowDate ? formatDateIso(rowDate) : tanggalStr,
            supplier,
            pembelianId,
            hutangAmount,
            statusPembayaranNorm,
            nama
          );
        } catch (hutangErr) {
          // Rollback: void Arus Kas if created, delete Jurnal Stock, delete Pembelian
          if (arusKasCreated) {
            try { voidDerivedArusKasBySourceId_(pembelianId, 'Rollback hutang gagal'); } catch (ignore) {}
          }
          if (jsSheet && jsSheet.getLastRow() > jsRowBefore) {
            try { updateStockOpnameBalance_(nama, -jumlahNum, satuanNorm); } catch (ignore) {}
            jsSheet.deleteRow(jsSheet.getLastRow());
          }
          sheet.deleteRow(newPembelianRow);
          throw hutangErr;
        }
      }

      SpreadsheetApp.flush();

      var successMsg = 'Data pembelian berhasil ditambahkan, stok diperbarui';
      if (statusPembayaranNorm === 'Lunas') {
        successMsg += ' & tercatat di Arus Kas.';
      } else if (statusPembayaranNorm === 'DP') {
        successMsg += ', DP tercatat di Arus Kas & sisa hutang dicatat.';
      } else {
        successMsg += ' & hutang supplier dicatat.';
      }

      var result = { status: 'success', id: pembelianId, message: successMsg };
      if (hutangId) result.hutangId = hutangId;
      return result;
    });
  } catch (e) {
    logError_('handler', e);
    return respondError_(e);
  }
}

function voidPembelianBahanBakuEntry_(idOrRowId, reason) {
  var sheet = getSheetByNames(['CATATAN PEMBELIAN BAHAN BAKU', 'CATATAN_BAHAN_BAKU', 'CATATAN PEMBELIAN BB']);
  if (!sheet) throw new Error("Sheet 'CATATAN PEMBELIAN BAHAN BAKU' tidak ditemukan.");

  var idx = findTransactionRowById_(sheet, TX_ID_COL_.PEMBELIAN_BB, idOrRowId);
  if (!idx) throw new Error('Data pembelian tidak ditemukan.');

  var colCount = Math.max(sheet.getLastColumn(), TX_ID_COL_.PEMBELIAN_BB);
  var rowData = sheet.getRange(idx, 1, 1, colCount).getValues()[0];
  var auditLayout = ensureAuditColumns_(sheet);
  if (isRowVoid_(rowData, auditLayout)) throw new Error('Transaksi pembelian sudah dibatalkan.');

  var pembelianId = readRowStableId_(rowData, TX_ID_COL_.PEMBELIAN_BB, idx, 'PB');
  var jumlahNum = parseSheetNumber(rowData[3]);
  var satuanNorm = rowData[4] ? normalizeSatuanStock(rowData[4]) : '';
  var namaBahan = rowData[1] ? rowData[1].toString().trim() : '';
  var tanggalIso = parseSheetDate(rowData[0]) ? formatDateIso(parseSheetDate(rowData[0])) : '';

  // --- Hutang Supplier Guard ---
  // Check if there's an associated hutang record before voiding
  // Req 4.8: If active payments exist → reject
  // Req 4.9: If active hutang with no payments → void hutang together
  voidHutangSupplierByPembelianId_(pembelianId, reason || 'Batalkan pembelian');

  markRowVoid_(sheet, idx, reason || 'Batalkan pembelian', auditLayout);
  voidDerivedArusKasBySourceId_(pembelianId, reason || 'Batalkan pembelian');
  voidDerivedJurnalStockBySourceId_(pembelianId, reason || 'Batalkan pembelian', {
    tanggalIso: tanggalIso,
    nama: namaBahan,
    jumlah: jumlahNum,
    satuan: satuanNorm
  });

  SpreadsheetApp.flush();
  return {
    status: 'success',
    message: 'Transaksi pembelian berhasil dibatalkan. Arus Kas & Jurnal Stock terkait dibatalkan, stok dikoreksi.'
  };
}

function deletePembelianBahanBaku(idOrRowId) {
  try {
    return runWithScriptLock_(function() {
      return voidPembelianBahanBakuEntry_(idOrRowId, 'Batalkan pembelian');
    });
  } catch (e) {
    logError_('deletePembelianBahanBaku', e);
    return respondError_(e);
  }
}

// ==========================================
// FITUR 11b: JURNAL STOCK & STOCK OPNAME
// ==========================================

function getJurnalStockSheet() {
  return getSheetByNames(['Jurnal Stock', 'JURNAL STOCK', 'Jurnal stock']);
}

function getStockOpnameSheet() {
  return getSheetByNames(['STOCK OPNAME', 'STOK OPNAME', 'Stock Opname', 'Stok Opname']);
}

var STOCK_SATUAN_ALLOWED = ['kg', 'pax', 'liter', 'roll', 'pcs', 'yard', 'meter'];

function normalizeSatuanStock(satuan) {
  if (satuan === null || satuan === undefined) return '';
  var s = satuan.toString().trim();
  if (!s) return '';

  var lower = s.toLowerCase();
  if (STOCK_SATUAN_ALLOWED.indexOf(lower) >= 0) return lower;

  var aliasMap = {
    'kg': ['kilogram', 'kilo', 'kilogram'],
    'pax': ['pak', 'paket', 'pack', 'packs', 'pcks'],
    'liter': ['l', 'lt', 'ltr', 'litre', 'liters'],
    'roll': ['rol', 'lembar', 'lmbr', 'gulung', 'glg', 'gul', 'gulungan'],
    'pcs': ['pc', 'piece', 'pieces', 'buah', 'unit', 'bh', 'pcs'],
    'yard': ['yd', 'yds', 'yards'],
    'meter': ['m', 'metre', 'mtr', 'meters', 'meter']
  };

  var key;
  for (key in aliasMap) {
    if (aliasMap[key].indexOf(lower) >= 0) return key;
  }

  for (var i = 0; i < STOCK_SATUAN_ALLOWED.length; i++) {
    var allowed = STOCK_SATUAN_ALLOWED[i];
    if (lower === allowed || lower.indexOf(allowed) >= 0 || allowed.indexOf(lower) >= 0) {
      return allowed;
    }
  }

  throw new Error(
    "Satuan '" + s + "' tidak valid untuk Jurnal Stock. " +
    'Gunakan salah satu: ' + STOCK_SATUAN_ALLOWED.join(', ') + '.'
  );
}

function normalizeJurnalStockType(type) {
  if (!type) return '';
  var s = type.toString().trim().toLowerCase();
  if (s === 'pemasukan' || s === 'masuk') return 'Pemasukan';
  if (s === 'pengurangan' || s === 'pengeluaran' || s === 'keluar') return 'Pengurangan';
  var raw = type.toString().trim();
  if (raw === 'Pemasukan' || raw === 'Pengurangan') return raw;
  return raw;
}

function findStockOpnameRowIndex_(sheet, namaProduk) {
  var nama = namaProduk ? namaProduk.toString().trim() : '';
  if (!nama) return -1;
  var data = sheet.getDataRange().getValues();
  var namaLower = nama.toLowerCase();
  for (var i = 1; i < data.length; i++) {
    var rowName = data[i][0] ? data[i][0].toString().trim() : '';
    if (rowName && rowName.toLowerCase() === namaLower) return i + 1;
  }
  return -1;
}

function updateStockOpnameBalance_(namaProduk, delta, satuan) {
  var sheet = getStockOpnameSheet();
  if (!sheet) {
    throw new Error("Sheet 'STOCK OPNAME' tidak ditemukan.");
  }

  var nama = namaProduk.toString().trim();
  var rowIndex = findStockOpnameRowIndex_(sheet, nama);
  if (rowIndex > 0) {
    var current = parseSheetNumber(sheet.getRange(rowIndex, 2).getValue());
    var newBal = current + delta;
    sheet.getRange(rowIndex, 2).setValue(formatDecimalForSheet(newBal));
    applySheetNumberFormat_(sheet.getRange(rowIndex, 2), SHEET_FMT_DECIMAL);
    if (satuan) {
      var existingSatuan = sheet.getRange(rowIndex, 3).getValue();
      if (!existingSatuan) sheet.getRange(rowIndex, 3).setValue(normalizeSatuanStock(satuan));
    }
    return newBal;
  }

  if (delta < 0) {
    throw new Error("Produk '" + nama + "' belum terdaftar di STOCK OPNAME.");
  }

  var lastRow = sheet.getLastRow();
  var satuanWrite = satuan ? normalizeSatuanStock(satuan) : '';
  var newOpnameRow = lastRow + 1;
  sheet.getRange(newOpnameRow, 1, 1, 3).setValues([[
    nama,
    formatDecimalForSheet(delta),
    satuanWrite
  ]]);
  applySheetNumberFormat_(sheet.getRange(newOpnameRow, 2), SHEET_FMT_DECIMAL);
  return delta;
}

function ensureJurnalStockHeaders_(sheet) {
  if (!sheet) return;
  var h0 = sheet.getRange(1, 1).getValue();
  if (!h0 || h0.toString().trim().toLowerCase() !== 'tanggal') {
    sheet.getRange(1, 1, 1, 5).setValues([['Tanggal', 'Nama Produk', 'Type', 'Jumlah', 'Satuan']]);
  }
  ensureColumnByHeader_(sheet, 'Movement Reason');
  ensureColumnByHeader_(sheet, 'Source Type');
  ensureColumnByHeader_(sheet, 'Source ID');
  ensureAuditColumns_(sheet);
}

function getJurnalStockExtendedLayout_(sheet) {
  if (!sheet) return { movementReasonCol: -1, sourceTypeCol: -1, sourceIdCol: -1, statusCol: -1, voidAtCol: -1, voidReasonCol: -1 };
  ensureJurnalStockHeaders_(sheet);
  var audit = ensureAuditColumns_(sheet);
  return {
    movementReasonCol: findColumnByHeader_(sheet, ['Movement Reason']) - 1,
    sourceTypeCol: findColumnByHeader_(sheet, ['Source Type']) - 1,
    sourceIdCol: findColumnByHeader_(sheet, ['Source ID']) - 1,
    statusCol: audit.statusCol,
    voidAtCol: audit.voidAtCol,
    voidReasonCol: audit.voidReasonCol
  };
}

/**
 * Append a Jurnal Stock entry with optional Movement Reason and Source Type.
 * Backward compatible: if movementReason/sourceType not passed, existing callers still work.
 * Validation only applies when movementReason is explicitly provided (manual entries).
 * @param {string} tanggalStr
 * @param {string} namaProduk
 * @param {string} type - Pemasukan / Pengurangan
 * @param {number} jumlah
 * @param {string} satuan
 * @param {boolean} updateOpname
 * @param {string} [sourceRefId] - Source ID (PB-xxx, PRD-xxx, etc.)
 * @param {string} [movementReason] - Movement Reason (required for new manual entries)
 * @param {string} [sourceType] - Source Type (MANUAL, PEMBELIAN_BB, PRODUKSI)
 * @param {string} [keterangan] - Keterangan (required if movementReason = Lain-lain)
 */
function appendJurnalStockEntry_(tanggalStr, namaProduk, type, jumlah, satuan, updateOpname, sourceRefId, movementReason, sourceType, keterangan) {
  var sheet = getJurnalStockSheet();
  if (!sheet) {
    throw new Error("Sheet 'Jurnal Stock' tidak ditemukan.");
  }
  ensureJurnalStockHeaders_(sheet);
  var jsLayout = getJurnalStockExtendedLayout_(sheet);

  var nama = namaProduk ? namaProduk.toString().trim() : '';
  if (!nama) throw new Error('Nama produk wajib diisi.');

  var typeNorm = normalizeJurnalStockType(type);
  if (typeNorm !== 'Pemasukan' && typeNorm !== 'Pengurangan') {
    throw new Error('Type harus Pemasukan atau Pengurangan.');
  }

  var jumlahNum = parseSheetNumber(jumlah);
  if (jumlahNum <= 0) throw new Error('Jumlah harus lebih dari 0.');

  // --- Movement Reason validation (only when explicitly provided, not for legacy callers) ---
  var reasonNorm = movementReason !== undefined && movementReason !== null
    ? movementReason.toString().trim() : '';
  var sourceTypeNorm = sourceType ? sourceType.toString().trim() : '';

  if (movementReason !== undefined) {
    // movementReason was explicitly passed — validate it
    if (!reasonNorm) {
      throw new Error('Alasan pergerakan stok (Movement Reason) wajib dipilih.');
    }
    // Check forbidden reasons — only for MANUAL source type (user-submitted entries)
    // Module-sourced entries (PEMBELIAN_BB, PRODUKSI) are allowed to use "Pembelian Bahan Baku"
    if (!sourceTypeNorm || sourceTypeNorm === SOURCE_TYPE_.MANUAL) {
      var reasonLower = reasonNorm.toLowerCase();
      for (var fr = 0; fr < FORBIDDEN_MOVEMENT_REASONS_.length; fr++) {
        if (reasonLower === FORBIDDEN_MOVEMENT_REASONS_[fr].toLowerCase()) {
          throw new Error('Pembelian harus dicatat melalui menu Pembelian Bahan Baku.');
        }
      }
    }
    // Check Lain-lain requires keterangan ≥ 3 chars
    if (reasonNorm === 'Lain-lain') {
      var ket = keterangan ? keterangan.toString().trim() : '';
      if (ket.length < 3) {
        throw new Error('Keterangan wajib diisi (minimal 3 karakter) jika Movement Reason = Lain-lain.');
      }
    }
  }

  var rowDate = parseSheetDate(tanggalStr) || parseSheetDate(tanggalStr + 'T00:00:00');
  var tanggalWrite = rowDate ? formatDateIndonesian(rowDate) : tanggalStr;
  var satuanWrite = satuan ? normalizeSatuanStock(satuan) : '';

  var lastRow = sheet.getLastRow();
  var newRow = lastRow + 1;
  var colCount = Math.max(sheet.getLastColumn(), jsLayout.voidReasonCol + 1, 9);
  var rowArr = new Array(colCount).fill('');
  rowArr[0] = tanggalWrite;
  rowArr[1] = nama;
  rowArr[2] = typeNorm;
  rowArr[3] = formatDecimalForSheet(jumlahNum);
  rowArr[4] = satuanWrite;
  if (reasonNorm && jsLayout.movementReasonCol >= 0) rowArr[jsLayout.movementReasonCol] = reasonNorm;
  if (sourceType && jsLayout.sourceTypeCol >= 0) rowArr[jsLayout.sourceTypeCol] = sourceType;
  if (sourceRefId && jsLayout.sourceIdCol >= 0) rowArr[jsLayout.sourceIdCol] = sourceRefId;
  sheet.getRange(newRow, 1, 1, colCount).setValues([rowArr]);
  applySheetNumberFormat_(sheet.getRange(newRow, 4), SHEET_FMT_DECIMAL);

  if (updateOpname !== false) {
    try {
      var delta = typeNorm === 'Pemasukan' ? jumlahNum : -jumlahNum;
      updateStockOpnameBalance_(nama, delta, satuanWrite);
    } catch (opnameErr) {
      sheet.deleteRow(newRow);
      throw opnameErr;
    }
  }

  return { status: 'success', rowIndex: newRow };
}

function getJurnalStock() {
  try {
    return runPublicRead_(function() {
    var sheet = getJurnalStockSheet();
    if (!sheet) {
      return { status: 'error', message: "Sheet 'Jurnal Stock' tidak ditemukan." };
    }

    var data = sheet.getDataRange().getValues();
    if (data.length < 2) {
      return { status: 'success', data: [] };
    }

    var jsLayout = getJurnalStockExtendedLayout_(sheet);
    var result = [];
    for (var i = 1; i < data.length; i++) {
      var row = data[i];
      if (isRowVoid_(row, jsLayout)) continue; // VOID / AUDIT
      var nama = row[1] ? row[1].toString().trim() : '';
      if (!nama) continue;

      var rowDate = parseSheetDate(row[0]);
      // Gracefully read Movement Reason, Source Type, Source ID — treat missing as empty (backward compat)
      var movementReason = (jsLayout.movementReasonCol >= 0 && row.length > jsLayout.movementReasonCol)
        ? (row[jsLayout.movementReasonCol] ? row[jsLayout.movementReasonCol].toString().trim() : '') : '';
      var sourceType = (jsLayout.sourceTypeCol >= 0 && row.length > jsLayout.sourceTypeCol)
        ? (row[jsLayout.sourceTypeCol] ? row[jsLayout.sourceTypeCol].toString().trim() : '') : '';
      var sourceId = (jsLayout.sourceIdCol >= 0 && row.length > jsLayout.sourceIdCol)
        ? (row[jsLayout.sourceIdCol] ? row[jsLayout.sourceIdCol].toString().trim() : '') : '';

      result.push({
        tanggal: rowDate ? formatDateIso(rowDate) : (row[0] ? row[0].toString().trim() : ''),
        namaProduk: nama,
        type: normalizeJurnalStockType(row[2]),
        jumlah: parseSheetNumber(row[3]),
        satuan: row[4] ? row[4].toString().trim() : '',
        movementReason: movementReason,
        sourceType: sourceType,
        sourceId: sourceId
      });
    }

    result.sort(function(a, b) {
      return compareSheetDatesDesc(a.tanggal, b.tanggal);
    });

    return { status: 'success', data: result };
    });
  } catch (e) {
    logError_('getJurnalStock', e);
    return respondError_(e);
  }
}

function addJurnalStockEntry(tanggalStr, namaProduk, type, jumlah, satuan, movementReason, keterangan) {
  try {
    return runWithScriptLock_(function() {
      // Manual entry: movementReason is required — pass it explicitly to trigger validation
      appendJurnalStockEntry_(tanggalStr, namaProduk, type, jumlah, satuan, true, null, movementReason, SOURCE_TYPE_.MANUAL, keterangan);
      SpreadsheetApp.flush();
      return { status: 'success', message: 'Jurnal stock berhasil ditambahkan dan balance diperbarui.' };
    });
  } catch (e) {
    logError_('handler', e);
    return respondError_(e);
  }
}

function getStockOpname() {
  try {
    return runPublicRead_(function() {
    var sheet = getStockOpnameSheet();
    if (!sheet) {
      return { status: 'error', message: "Sheet 'STOCK OPNAME' tidak ditemukan." };
    }

    var data = sheet.getDataRange().getValues();
    if (data.length < 2) {
      return { status: 'success', data: [] };
    }

    var result = [];
    for (var i = 1; i < data.length; i++) {
      var row = data[i];
      var nama = row[0] ? row[0].toString().trim() : '';
      if (!nama) continue;
      if (nama.toUpperCase() === 'DAFTAR NAMA PRODUK') continue;

      result.push({
        namaProduk: nama,
        balance: parseSheetNumber(row[1]),
        satuan: row[2] ? row[2].toString().trim() : ''
      });
    }

    result.sort(function(a, b) {
      return a.namaProduk.localeCompare(b.namaProduk, 'id');
    });

    return { status: 'success', data: result };
    });
  } catch (e) {
    logError_('getStockOpname', e);
    return respondError_(e);
  }
}

function addStockOpnameProduct(namaProduk, balance, satuan) {
  try {
    return runWithScriptLock_(function() {
      var sheet = getStockOpnameSheet();
      if (!sheet) {
        throw new Error("Sheet 'STOCK OPNAME' tidak ditemukan.");
      }

      var nama = namaProduk ? namaProduk.toString().trim() : '';
      if (!nama) throw new Error('Nama produk wajib diisi.');

      if (findStockOpnameRowIndex_(sheet, nama) > 0) {
        throw new Error("Produk '" + nama + "' sudah ada di STOCK OPNAME.");
      }

      var balanceNum = parseSheetNumber(balance);
      var satuanNorm = satuan ? normalizeSatuanStock(satuan) : '';
      var lastRow = sheet.getLastRow();
      sheet.getRange(lastRow + 1, 1, 1, 3).setValues([[
        nama,
        formatDecimalForSheet(balanceNum),
        satuanNorm
      ]]);
      applySheetNumberFormat_(sheet.getRange(lastRow + 1, 2), SHEET_FMT_DECIMAL);
      SpreadsheetApp.flush();

      return { status: 'success', message: 'Produk berhasil ditambahkan ke STOCK OPNAME.' };
    });
  } catch (e) {
    logError_('handler', e);
    return respondError_(e);
  }
}

function adjustStockOpname(namaProduk, stokFisik, tanggalStr) {
  try {
    return runWithScriptLock_(function() {
      var sheet = getStockOpnameSheet();
      if (!sheet) {
        throw new Error("Sheet 'STOCK OPNAME' tidak ditemukan.");
      }

      var nama = namaProduk ? namaProduk.toString().trim() : '';
      if (!nama) throw new Error('Pilih produk terlebih dahulu.');

      var rowIndex = findStockOpnameRowIndex_(sheet, nama);
      if (rowIndex < 0) {
        throw new Error("Produk '" + nama + "' tidak ditemukan di STOCK OPNAME.");
      }

      var stokFisikNum = parseSheetNumber(stokFisik);
      if (stokFisikNum < 0) throw new Error('Stok fisik tidak boleh negatif.');

      var current = parseSheetNumber(sheet.getRange(rowIndex, 2).getValue());
      var satuan = sheet.getRange(rowIndex, 3).getValue();
      satuan = satuan ? satuan.toString().trim() : '';
      var selisih = stokFisikNum - current;

      if (selisih !== 0) {
        var type = selisih > 0 ? 'Pemasukan' : 'Pengurangan';
        appendJurnalStockEntry_(tanggalStr, nama, type, Math.abs(selisih), satuan, false, null, 'Koreksi Opname', SOURCE_TYPE_.MANUAL);
      }

      sheet.getRange(rowIndex, 2).setValue(formatDecimalForSheet(stokFisikNum));
      applySheetNumberFormat_(sheet.getRange(rowIndex, 2), SHEET_FMT_DECIMAL);
      SpreadsheetApp.flush();

      var msg = selisih === 0
        ? 'Stok fisik sama dengan sistem. Tidak ada penyesuaian jurnal.'
        : 'Opname berhasil. Selisih ' + Math.abs(selisih) + ' dicatat sebagai ' + (selisih > 0 ? 'Pemasukan' : 'Pengurangan') + '.';

      return { status: 'success', message: msg, selisih: selisih };
    });
  } catch (e) {
    logError_('handler', e);
    return respondError_(e);
  }
}

// ==========================================
// FITUR 12: DASHBOARD
// ==========================================

function parseHppKelengkapan_(row) {
  if (row[2] === null || row[2] === undefined) return '';
  return row[2].toString().trim();
}

function buildHppDict_(dataHpp) {
  var dict = {};
  for (var i = 1; i < dataHpp.length; i++) {
    var row = dataHpp[i];
    var rawSku = row[0] ? row[0].toString().trim() : '';
    if (!rawSku) continue;
    var entry = {
      sku: rawSku,
      kainDibutuhkan: parseSheetNumber(row[1]),
      kelengkapan: parseHppKelengkapan_(row),
      hpp: parseSheetNumber(row[7]),
      profit: parseSheetNumber(row[11]),
      hargaKain: parseSheetNumber(row[2]),
      hargaDacron: parseSheetNumber(row[3]),
      hargaJahit: parseSheetNumber(row[4]),
      costLain: parseSheetNumber(row[5]),
      additional: parseSheetNumber(row[6])
    };
    var normKey = normalizeSkuKey_(rawSku);
    dict[normKey] = entry;
    if (!dict[rawSku]) dict[rawSku] = entry;
  }
  return dict;
}

function normalizePenjahitKey_(name) {
  return normalizeEmployeeNameKey_(name);
}

function sanitizeDashboardAmount_(val) {
  var n = Number(val);
  return (isFinite(n) && !isNaN(n)) ? n : 0;
}

function resolvePenjahitKey_(rawName, displayMap) {
  var trimmed = rawName ? rawName.toString().trim() : '';
  if (!trimmed) return '';
  var key = normalizeEmployeeNameKey_(trimmed);
  if (displayMap && Object.prototype.hasOwnProperty.call(displayMap, key)) return key;

  var keys = displayMap ? Object.keys(displayMap) : [];
  for (var i = 0; i < keys.length; i++) {
    if (personNamesMatch_(keys[i], trimmed)) return keys[i];
  }
  return key;
}

function getPenjahitNamesFromPersonil_() {
  var list = getPersonilData();
  var names = [];
  var seen = {};
  for (var i = 0; i < list.length; i++) {
    var nama = list[i].nama ? list[i].nama.toString().trim() : '';
    var jabatan = list[i].jabatan ? list[i].jabatan.toString().toLowerCase() : '';
    if (!nama || jabatan.indexOf('penjahit') < 0) continue;
    var key = normalizePenjahitKey_(nama);
    if (!key || seen[key]) continue;
    seen[key] = true;
    names.push(nama);
  }
  names.sort(function(a, b) { return a.localeCompare(b, 'id'); });
  return names;
}

function buildPendapatanPerPenjahitSeries_(pendapatanMap, displayMap) {
  var keys = Object.keys(pendapatanMap);
  keys.sort(function(a, b) {
    var la = (displayMap[a] || a).toString();
    var lb = (displayMap[b] || b).toString();
    return la.localeCompare(lb, 'id');
  });
  var labels = [];
  var values = [];
  var items = [];
  for (var i = 0; i < keys.length; i++) {
    var k = keys[i];
    var label = displayMap[k] || k;
    var amount = sanitizeDashboardAmount_(pendapatanMap[k]);
    labels.push(label);
    values.push(amount);
    items.push({ label: label, value: amount });
  }
  return { labels: labels, values: values, items: items };
}


function aggregateJahitDashboard_(dataJahit, dictHarga, dictHpp, startDate, endDate, penjahitNames) {
  var totalTransaksi = 0;
  var totalPendapatan = 0;
  var pendapatanPerPenjahit = {};
  var penjahitDisplayMap = {};
  for (var pi = 0; pi < penjahitNames.length; pi++) {
    var pNama = penjahitNames[pi];
    var pKey = normalizePenjahitKey_(pNama);
    if (!pKey) continue;
    pendapatanPerPenjahit[pKey] = 0;
    penjahitDisplayMap[pKey] = pNama;
  }
  var totalHppTerjual = 0;
  var totalProfitEstimasi = 0;
  var qtyPerSku = {};
  var komposisiHpp = { kain: 0, dacron: 0, jahit: 0, lainnya: 0, additional: 0 };
  for (var i = 1; i < dataJahit.length; i++) {
    var row = dataJahit[i];
    if (isEmptyJahitRow(row)) continue;
    var rowDateObj = parseSheetDate(row[0]);
    if (!rowDateObj || !isDateInRange(rowDateObj, startDate, endDate)) continue;
    var penjahit = row[5] ? row[5].toString().trim() : '';
    var sku = row[2] ? row[2].toString().trim() : '';
    var jumlah = parseSheetNumber(row[4]);
    var harga = (sku && dictHarga[sku]) ? dictHarga[sku].harga : 0;
    var total = sanitizeDashboardAmount_(harga * jumlah);
    totalTransaksi++;
    totalPendapatan += total;
    if (penjahit) {
      var penjahitKey = resolvePenjahitKey_(penjahit, penjahitDisplayMap);
      if (penjahitKey) {
        if (!penjahitDisplayMap[penjahitKey]) {
          penjahitDisplayMap[penjahitKey] = penjahit;
          pendapatanPerPenjahit[penjahitKey] = 0;
        }
        pendapatanPerPenjahit[penjahitKey] = sanitizeDashboardAmount_(
          (pendapatanPerPenjahit[penjahitKey] || 0) + total
        );
      }
    }
    if (sku && dictHpp[sku] && jumlah > 0) {
      var hppRow = dictHpp[sku];
      totalHppTerjual += hppRow.hpp * jumlah;
      totalProfitEstimasi += hppRow.profit * jumlah;
      qtyPerSku[sku] = (qtyPerSku[sku] || 0) + jumlah;
      komposisiHpp.kain += hppRow.hargaKain * jumlah;
      komposisiHpp.dacron += hppRow.hargaDacron * jumlah;
      komposisiHpp.jahit += hppRow.hargaJahit * jumlah;
      komposisiHpp.lainnya += hppRow.costLain * jumlah;
      komposisiHpp.additional += hppRow.additional * jumlah;
    }
  }
  return {
    totalTransaksi: totalTransaksi,
    totalPendapatan: totalPendapatan,
    pendapatanPerPenjahit: pendapatanPerPenjahit,
    penjahitDisplayMap: penjahitDisplayMap,
    totalHppTerjual: totalHppTerjual,
    totalProfitEstimasi: totalProfitEstimasi,
    qtyPerSku: qtyPerSku,
    komposisiHpp: komposisiHpp
  };
}

function aggregateBiayaDashboard_(sheetBiaya, startDate, endDate) {
  var totalBiaya = 0;
  var biayaPerKategori = {};
  if (!sheetBiaya) return { totalBiaya: 0, biayaPerKategori: biayaPerKategori };
  var auditLayout = ensureAuditColumns_(sheetBiaya);
  var dataBiaya = sheetBiaya.getDataRange().getValues();
  for (var j = 1; j < dataBiaya.length; j++) {
    var bRow = dataBiaya[j];
    if (isRowVoid_(bRow, auditLayout)) continue; // VOID / AUDIT
    var bDate = parseSheetDate(bRow[0]);
    if (!bDate || !isDateInRange(bDate, startDate, endDate)) continue;
    var bKategori = bRow[1] ? bRow[1].toString().trim() : 'Lainnya';
    var bJumlah = parseSheetNumber(bRow[3]);
    if (!bKategori && bJumlah === 0) continue;
    totalBiaya += bJumlah;
    biayaPerKategori[bKategori] = (biayaPerKategori[bKategori] || 0) + bJumlah;
  }
  return { totalBiaya: totalBiaya, biayaPerKategori: biayaPerKategori };
}

function aggregatePembelianDashboard_(sheetBahan, startDate, endDate) {
  var totalPembelian = 0;
  var pembelianPerNama = {};
  if (!sheetBahan) return { totalPembelian: 0, pembelianPerNama: pembelianPerNama };
  var auditLayout = ensureAuditColumns_(sheetBahan);
  var dataBahan = sheetBahan.getDataRange().getValues();
  for (var k = 1; k < dataBahan.length; k++) {
    var mRow = dataBahan[k];
    if (isRowVoid_(mRow, auditLayout)) continue; // VOID / AUDIT
    var mDate = parseSheetDate(mRow[0]);
    if (!mDate || !isDateInRange(mDate, startDate, endDate)) continue;
    var nama = mRow[1] ? mRow[1].toString().trim() : 'Lainnya';
    var mTotal = parseSheetNumber(mRow[6]);
    if (!nama) continue;
    totalPembelian += mTotal;
    pembelianPerNama[nama] = (pembelianPerNama[nama] || 0) + mTotal;
  }
  return { totalPembelian: totalPembelian, pembelianPerNama: pembelianPerNama };
}

function aggregateArusKasDashboard_(startDate, endDate) {
  var entries = getArusKasEntries_();
  var saldoDebit = 0;
  var saldoPettyCash = 0;
  var totalMasuk = 0;
  var totalKeluar = 0;
  var totalMasukDebit = 0;
  var totalKeluarDebit = 0;
  var totalMasukPetty = 0;
  var totalKeluarPetty = 0;
  var mutasiTransferInternal = 0;
  var keluarPerKategori = {};
  var endCutoff = endDate ? new Date(endDate.getTime()) : null;

  for (var i = 0; i < entries.length; i++) {
    var e = entries[i];
    var eDate = parseSheetDate(e.tanggal);
    if (!eDate) continue;
    var isMasuk = e.aksi === 'Masuk';
    var nominal = sanitizeDashboardAmount_(e.jumlah);

    // Transfer Internal tetap dihitung untuk saldo kas (perpindahan antar kas),
    // tapi TIDAK termasuk totalMasuk/totalKeluar (bukan revenue/expense).
    var isTransferInternal = (e.sourceType === SOURCE_TYPE_.TRANSFER_INTERNAL);

    if (endCutoff && eDate.getTime() <= endCutoff.getTime()) {
      if (e.jenis === 'Debit') {
        saldoDebit += isMasuk ? nominal : -nominal;
      } else {
        saldoPettyCash += isMasuk ? nominal : -nominal;
      }
    }

    if (!isDateInRange(eDate, startDate, endDate)) continue;

    // DASHBOARD REAL VS ESTIMATION — transfer internal tidak masuk uang masuk/keluar real
    if (isTransferInternal) {
      mutasiTransferInternal += nominal;
      continue;
    }

    if (isMasuk) {
      totalMasuk += nominal;
      if (e.jenis === 'Debit') totalMasukDebit += nominal;
      else totalMasukPetty += nominal;
    } else {
      totalKeluar += nominal;
      if (e.jenis === 'Debit') totalKeluarDebit += nominal;
      else totalKeluarPetty += nominal;
      var kat = e.kategori || 'Lain-lain';
      keluarPerKategori[kat] = (keluarPerKategori[kat] || 0) + nominal;
    }
  }

  var katKeys = Object.keys(keluarPerKategori);
  katKeys.sort(function(a, b) {
    var diff = keluarPerKategori[b] - keluarPerKategori[a];
    return diff !== 0 ? diff : a.localeCompare(b, 'id');
  });

  return {
    saldoDebit: saldoDebit,
    saldoPettyCash: saldoPettyCash,
    totalMasuk: totalMasuk,
    totalKeluar: totalKeluar,
    totalMasukDebit: totalMasukDebit,
    totalKeluarDebit: totalKeluarDebit,
    totalMasukPetty: totalMasukPetty,
    totalKeluarPetty: totalKeluarPetty,
    mutasiTransferInternal: mutasiTransferInternal,
    keluarPerKategori: {
      labels: katKeys,
      values: katKeys.map(function(k) { return keluarPerKategori[k]; })
    }
  };
}

function aggregateKasbonDashboard_(startDate, endDate) {
  var entries = getKasbonEntries_();
  var pinjamanPeriode = 0;
  var bayarPeriode = 0;

  for (var i = 0; i < entries.length; i++) {
    var e = entries[i];
    var eDate = parseSheetDate(e.tanggal);
    if (!eDate || !isDateInRange(eDate, startDate, endDate)) continue;
    if (e.aksi === 'Pinjaman') pinjamanPeriode += sanitizeDashboardAmount_(e.nominal);
    else bayarPeriode += sanitizeDashboardAmount_(e.nominal);
  }

  var ringkasan = buildKasbonRingkasan_(entries);
  var totalSisa = 0;
  var pegawaiHutang = 0;
  var keys = Object.keys(ringkasan);
  for (var j = 0; j < keys.length; j++) {
    var sisa = sanitizeDashboardAmount_(ringkasan[keys[j]].totalSisa);
    if (sisa > 0) {
      totalSisa += sisa;
      pegawaiHutang++;
    }
  }

  return {
    pinjamanPeriode: pinjamanPeriode,
    bayarPeriode: bayarPeriode,
    totalSisa: totalSisa,
    pegawaiHutang: pegawaiHutang
  };
}

function buildDashboardChartPayload_(jahitAgg, biayaAgg, pembelianAgg, arusKasAgg, kasbonAgg, dictHpp) {
  var marginPersen = jahitAgg.totalHppTerjual > 0
    ? Math.round((jahitAgg.totalProfitEstimasi / jahitAgg.totalHppTerjual) * 1000) / 10
    : 0;
  var profitPairs = [];
  for (var skuKey in jahitAgg.qtyPerSku) {
    if (dictHpp[skuKey]) {
      profitPairs.push({ sku: skuKey, profit: dictHpp[skuKey].profit * jahitAgg.qtyPerSku[skuKey] });
    }
  }
  profitPairs.sort(function(a, b) { return b.profit - a.profit; });
  var top10 = profitPairs.slice(0, 10);
  var komposisiLabels = [];
  var komposisiValues = [];
  var komposisiMap = [
    { key: 'kain', label: 'Kain' },
    { key: 'dacron', label: 'Dacron' },
    { key: 'jahit', label: 'Jahit' },
    { key: 'lainnya', label: 'Lainnya' },
    { key: 'additional', label: 'Additional' }
  ];
  for (var c = 0; c < komposisiMap.length; c++) {
    var comp = komposisiMap[c];
    var val = jahitAgg.komposisiHpp[comp.key] || 0;
    if (val > 0) {
      komposisiLabels.push(comp.label);
      komposisiValues.push(val);
    }
  }
  return {
    totalTransaksi: jahitAgg.totalTransaksi,
    totalPendapatan: jahitAgg.totalPendapatan,
    totalBiaya: biayaAgg.totalBiaya,
    totalPembelian: pembelianAgg.totalPembelian,
    pendapatanPerPenjahit: buildPendapatanPerPenjahitSeries_(jahitAgg.pendapatanPerPenjahit, jahitAgg.penjahitDisplayMap),
    biayaPerKategori: {
      labels: Object.keys(biayaAgg.biayaPerKategori),
      values: Object.keys(biayaAgg.biayaPerKategori).map(function(k) { return biayaAgg.biayaPerKategori[k]; })
    },
    pembelianPerKategori: {
      labels: Object.keys(pembelianAgg.pembelianPerNama),
      values: Object.keys(pembelianAgg.pembelianPerNama).map(function(k) { return pembelianAgg.pembelianPerNama[k]; })
    },
    totalHppTerjual: jahitAgg.totalHppTerjual,
    totalProfitEstimasi: jahitAgg.totalProfitEstimasi,
    marginPersen: marginPersen,
    profitTop10: {
      labels: top10.map(function(p) { return p.sku; }),
      values: top10.map(function(p) { return p.profit; })
    },
    komposisiHpp: { labels: komposisiLabels, values: komposisiValues },
    arusKas: {
      saldoDebit: arusKasAgg.saldoDebit,
      saldoPettyCash: arusKasAgg.saldoPettyCash,
      totalMasuk: arusKasAgg.totalMasuk,
      totalKeluar: arusKasAgg.totalKeluar,
      totalMasukDebit: arusKasAgg.totalMasukDebit,
      totalKeluarDebit: arusKasAgg.totalKeluarDebit,
      totalMasukPetty: arusKasAgg.totalMasukPetty,
      totalKeluarPetty: arusKasAgg.totalKeluarPetty
    },
    arusKasKeluarPerKategori: arusKasAgg.keluarPerKategori,
    kasbon: {
      pinjamanPeriode: kasbonAgg.pinjamanPeriode,
      bayarPeriode: kasbonAgg.bayarPeriode,
      totalSisa: kasbonAgg.totalSisa,
      pegawaiHutang: kasbonAgg.pegawaiHutang
    },
    // DASHBOARD REAL VS ESTIMATION — alias backward compatible
    // LEGACY COMPATIBILITY — totalPendapatan tetap ada sebagai alias nilaiProduksiEstimasi
    nilaiProduksiEstimasi: jahitAgg.totalPendapatan,
    uangMasukReal: arusKasAgg.totalMasuk,
    uangKeluarReal: arusKasAgg.totalKeluar,
    labaEstimasiProduksi: jahitAgg.totalProfitEstimasi,
    saldoKasReal: arusKasAgg.totalMasuk - arusKasAgg.totalKeluar,
    mutasiTransferInternal: arusKasAgg.mutasiTransferInternal || 0
  };
}

function getDashboardData(startDateStr, endDateStr) {
  try {
    return runPublicRead_(function() {
    var ss = getAppSpreadsheet_();
    var sheetJahit = ss.getSheetByName('DATA JAHIT');
    var sheetBiaya = getSheetByNames(['CATATAN BIAYA OPERASIONAL', 'CATATAN_OPERASIONAL']);
    var sheetBahan = getSheetByNames(['CATATAN PEMBELIAN BAHAN BAKU', 'CATATAN_BAHAN_BAKU']);

    var range = parsePayrollDateRange(startDateStr, endDateStr);
    if (!range) throw new Error('Format tanggal tidak valid.');
    if (range.endDate < range.startDate) {
      throw new Error('Tanggal akhir harus lebih besar atau sama dengan tanggal awal.');
    }
    var startDate = range.startDate;
    var endDate = range.endDate;

    var dataJahit = sheetJahit ? sheetJahit.getDataRange().getValues() : [];
    var dictHarga = buildProsesDict_(getDataProsesValues_());
    var dictHpp = buildHppDict_(getMasterHppValues_());
    var penjahitNames = getPenjahitNamesFromPersonil_();

    var jahitAgg = aggregateJahitDashboard_(dataJahit, dictHarga, dictHpp, startDate, endDate, penjahitNames);
    var biayaAgg = aggregateBiayaDashboard_(sheetBiaya, startDate, endDate);
    var pembelianAgg = aggregatePembelianDashboard_(sheetBahan, startDate, endDate);
    var arusKasAgg = aggregateArusKasDashboard_(startDate, endDate);
    var kasbonAgg = aggregateKasbonDashboard_(startDate, endDate);
    var chartPayload = buildDashboardChartPayload_(jahitAgg, biayaAgg, pembelianAgg, arusKasAgg, kasbonAgg, dictHpp);

    return { status: 'success', data: chartPayload };
    });
  } catch (e) {
    logError_('getDashboardData', e);
    return respondError_(e);
  }
}

// ==========================================
// FITUR: KONTAK (ALAMAT PENGIRIMAN)
// Kolom: ID | Nama Lengkap | Jalan | Kota | Kecamatan | Kode Pos | Telepon/WhatsApp | Email | Kategori | Keterangan | Nomor Rekening
// ==========================================

var KONTAK_KATEGORI_ALLOWED = ['team', 'supplier', 'pelanggan'];
var KONTAK_HEADERS_ = [
  'ID', 'Nama Lengkap', 'Jalan', 'Kota', 'Kecamatan', 'Kode Pos',
  'Telepon/WhatsApp', 'Email', 'Kategori', 'Keterangan', 'Nomor Rekening'
];
var KONTAK_NOMOR_REKENING_COL_ = 11;

function normalizeKontakKategori(val) {
  var k = val ? val.toString().trim().toLowerCase() : '';
  return KONTAK_KATEGORI_ALLOWED.indexOf(k) >= 0 ? k : '';
}

function ensureKontakSheetHeaders(sheet) {
  var currentCols = sheet.getMaxColumns();
  if (currentCols < KONTAK_HEADERS_.length) {
    sheet.insertColumnsAfter(currentCols, KONTAK_HEADERS_.length - currentCols);
  }
  sheet.getRange(1, 1, 1, KONTAK_HEADERS_.length).setValues([KONTAK_HEADERS_]);
  sheet.getRange(1, 1, 1, KONTAK_HEADERS_.length).setFontWeight('bold');
  sheet.getRange(1, KONTAK_NOMOR_REKENING_COL_, Math.max(1, sheet.getMaxRows()), 1).setNumberFormat('@');
  sheet.setFrozenRows(1);
}

function getKontakNomorRekeningPayload_(payload) {
  if (!payload) return '';
  var candidates = [
    payload.nomorRekening,
    payload.noRekening,
    payload.rekening,
    payload.nomor_rekening,
    payload['Nomor Rekening']
  ];
  for (var i = 0; i < candidates.length; i++) {
    if (candidates[i] !== '' && candidates[i] !== null && candidates[i] !== undefined) {
      return candidates[i].toString().trim();
    }
  }
  return '';
}

function getKontakSheet() {
  var ss = getAppSpreadsheet_();
  var sheet = getSheetByNames(['KONTAK', 'Kontak', 'kontak']);
  if (!sheet) {
    sheet = ss.insertSheet('KONTAK');
  }
  ensureKontakSheetHeaders(sheet);
  return sheet;
}

function rowToKontak(row) {
  return {
    id: row[0] !== '' && row[0] !== null && row[0] !== undefined ? String(row[0]) : '',
    namaLengkap: row[1] ? row[1].toString().trim() : '',
    jalan: row[2] ? row[2].toString().trim() : '',
    kota: row[3] ? row[3].toString().trim() : '',
    kecamatan: row[4] ? row[4].toString().trim() : '',
    kodePos: row[5] ? row[5].toString().trim() : '',
    telepon: row[6] ? row[6].toString().trim() : '',
    email: row[7] ? row[7].toString().trim() : '',
    kategori: normalizeKontakKategori(row[8]),
    keterangan: row[9] ? row[9].toString().trim() : '',
    nomorRekening: row[10] !== '' && row[10] !== null && row[10] !== undefined ? row[10].toString().trim() : ''
  };
}

function isKontakSeedRow_(item) {
  if (!item || item.id) return false;
  var nameAsCategory = normalizeKontakKategori(item.namaLengkap);
  if (!nameAsCategory) return false;
  var jalanIsSeed = !item.jalan || normalizeKontakKategori(item.jalan) === nameAsCategory;
  return jalanIsSeed && !item.telepon && !item.email && !item.kota &&
    !item.kecamatan && !item.kodePos && !item.keterangan && !item.nomorRekening;
}

function findKontakRowById(sheet, id) {
  var targetId = String(id);
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return -1;
  var ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  for (var i = 0; i < ids.length; i++) {
    if (String(ids[i][0]) === targetId) return i + 2;
  }
  return -1;
}

function getNextKontakId(sheet) {
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return 1;
  var ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  var maxId = 0;
  for (var i = 0; i < ids.length; i++) {
    var v = parseInt(ids[i][0], 10);
    if (!isNaN(v) && v > maxId) maxId = v;
  }
  return maxId + 1;
}

function getKontakList() {
  try {
    return runPublicRead_(function() {
    var sheet = getKontakSheet();
    var lastRow = sheet.getLastRow();
    if (lastRow < 2) {
      return { status: 'success', data: [] };
    }
    var values = sheet.getRange(2, 1, lastRow - 1, KONTAK_HEADERS_.length).getValues();
    var list = [];
    for (var i = 0; i < values.length; i++) {
      var item = rowToKontak(values[i]);
      if (isKontakSeedRow_(item)) continue;
      if (!item.namaLengkap && !item.telepon && !item.email) continue;
      list.push(item);
    }
    list.sort(function(a, b) {
      return a.namaLengkap.localeCompare(b.namaLengkap, 'id');
    });
    return { status: 'success', data: list };
    });
  } catch (e) {
    logError_('getKontakList', e);
    return respondError_(e);
  }
}

function saveKontak(payload) {
  try {
    return runWithScriptLock_(function() {
      if (!payload) throw new Error('Data kontak kosong.');
      var nama = validateStringLength_(payload.namaLengkap, 'Nama lengkap', STRING_LIMIT_NAMA);
      if (!nama) throw new Error('Nama lengkap wajib diisi.');
      var nomorRekening = validateStringLength_(
        getKontakNomorRekeningPayload_(payload),
        'Nomor rekening',
        80
      );

      var sheet = getKontakSheet();
      var rowData = [
        '',
        nama,
        validateStringLength_(payload.jalan, 'Jalan', STRING_LIMIT_ALAMAT),
        validateStringLength_(payload.kota, 'Kota', STRING_LIMIT_NAMA),
        validateStringLength_(payload.kecamatan, 'Kecamatan', STRING_LIMIT_NAMA),
        validateStringLength_(payload.kodePos, 'Kode pos', 20),
        validateStringLength_(payload.telepon, 'Telepon', 30),
        validateStringLength_(payload.email, 'Email', 100),
        normalizeKontakKategori(payload.kategori),
        validateStringLength_(payload.keterangan, 'Keterangan', STRING_LIMIT_KETERANGAN),
        nomorRekening
      ];

      var editId = payload.id ? String(payload.id).trim() : '';
      if (editId) {
        var rowIndex = findKontakRowById(sheet, editId);
        if (rowIndex < 0) throw new Error('Kontak tidak ditemukan.');
        rowData[0] = editId;
        sheet.getRange(rowIndex, KONTAK_NOMOR_REKENING_COL_).setNumberFormat('@');
        sheet.getRange(rowIndex, 1, 1, KONTAK_HEADERS_.length).setValues([rowData]);
        SpreadsheetApp.flush();
        return { status: 'success', message: 'Kontak berhasil diperbarui.', data: rowToKontak(rowData) };
      }

      var newId = getNextKontakId(sheet);
      rowData[0] = newId;
      var newRow = Math.max(sheet.getLastRow() + 1, 2);
      sheet.getRange(newRow, KONTAK_NOMOR_REKENING_COL_).setNumberFormat('@');
      sheet.getRange(newRow, 1, 1, KONTAK_HEADERS_.length).setValues([rowData]);
      SpreadsheetApp.flush();
      return { status: 'success', message: 'Kontak berhasil ditambahkan.', data: rowToKontak(rowData) };
    });
  } catch (e) {
    logError_('handler', e);
    return respondError_(e);
  }
}

function deleteKontak(id) {
  try {
    return runWithScriptLock_(function() {
      if (!id && id !== 0) throw new Error('ID kontak tidak valid.');
      var sheet = getKontakSheet();
      var rowIndex = findKontakRowById(sheet, id);
      if (rowIndex < 0) throw new Error('Kontak tidak ditemukan.');
      sheet.deleteRow(rowIndex);
      SpreadsheetApp.flush();
      return { status: 'success', message: 'Kontak berhasil dihapus.' };
    });
  } catch (e) {
    logError_('handler', e);
    return respondError_(e);
  }
}

// ==========================================
// FITUR: ARUS KAS (Saldo Debit & Petty Cash)
// Kolom sheet: A=Tanggal, B=Sumber Dana, C=Aksi, D=Jumlah, E=Keterangan, F=Dibuat, G=Kategori, H=ID
// ==========================================

var ARUS_KAS_JENIS_ALLOWED = ['Debit', 'Petty Cash'];
var ARUS_KAS_AKSI_ALLOWED = ['Masuk', 'Keluar'];
var ARUS_KAS_DEFAULT_KATEGORI_ = [
  'Inject', 'Kasbon', 'Pembelian Bahan Baku', 'Pembelian Peralatan',
  'Transportasi', 'Konsumsi', 'Ongkir Supplier', 'Admin', 'Ganti Rugi', 'Lain-lain'
];

function normalizeArusKasJenis_(jenis) {
  if (!jenis) return 'Debit';
  var s = jenis.toString().trim().toLowerCase();
  if (s.indexOf('petty') >= 0 || s.indexOf('cash') >= 0 || s.indexOf('kecil') >= 0 || s === 'tunai') return 'Petty Cash';
  if (s.indexOf('debit') >= 0 || s.indexOf('saldo') >= 0) return 'Debit';
  return 'Debit';
}

function normalizeArusKasAksi_(aksi) {
  if (!aksi) return 'Keluar';
  var s = aksi.toString().trim().toLowerCase();
  if (s === 'masuk' || s.indexOf('masuk') >= 0) return 'Masuk';
  if (s === 'keluar' || s.indexOf('keluar') >= 0) return 'Keluar';
  return 'Keluar';
}

function trimArusKasCell_(val) {
  return val !== null && val !== undefined && val !== '' ? val.toString().trim() : '';
}

function isIsoDateString_(val) {
  return /^\d{4}-\d{2}-\d{2}/.test(trimArusKasCell_(val));
}

function isArusKasHeaderRow_(row) {
  if (!row || !row[0]) return false;
  var first = row[0].toString().trim().toLowerCase();
  return first === 'tanggal';
}

function getArusKasHeaderLayout_(sheet) {
  var ext = getArusKasExtendedLayout_(sheet);
  return {
    hasKategori: ext.hasKategori,
    kategoriCol: ext.kategoriCol,
    dibuatCol: ext.dibuatCol,
    keteranganCol: ext.keteranganCol
  };
}

function getArusKasExtendedLayout_(sheet) {
  if (!sheet) {
    return {
      hasKategori: true, kategoriCol: 6, dibuatCol: 5, keteranganCol: 4,
      sourceTypeCol: -1, sourceIdCol: -1, statusCol: -1, voidAtCol: -1, voidReasonCol: -1
    };
  }
  ensureArusKasSheetHeaders_(sheet);
  var lastCol = Math.max(sheet.getLastColumn(), 8);
  var headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  function colIdx(names) {
    for (var c = 0; c < headers.length; c++) {
      var h = headers[c] ? headers[c].toString().trim().toLowerCase() : '';
      for (var n = 0; n < names.length; n++) {
        if (h === names[n].toLowerCase()) return c;
      }
    }
    return -1;
  }
  var h6 = headers[6] ? headers[6].toString().trim().toLowerCase() : '';
  var h4 = headers[4] ? headers[4].toString().trim().toLowerCase() : '';
  var base;
  if (h6 === 'kategori') {
    base = { hasKategori: true, kategoriCol: 6, dibuatCol: 5, keteranganCol: 4 };
  } else if (h4 === 'kategori') {
    base = { hasKategori: true, kategoriCol: 4, dibuatCol: -1, keteranganCol: 3 };
  } else {
    base = { hasKategori: false, kategoriCol: -1, dibuatCol: 5, keteranganCol: 4 };
  }
  var audit = ensureAuditColumns_(sheet);
  return {
    hasKategori: base.hasKategori,
    kategoriCol: base.kategoriCol,
    dibuatCol: base.dibuatCol,
    keteranganCol: base.keteranganCol,
    sourceTypeCol: colIdx(['Source Type', 'Sumber Type']),
    sourceIdCol: colIdx(['Source ID', 'Sumber ID']),
    statusCol: audit.statusCol,
    voidAtCol: audit.voidAtCol,
    voidReasonCol: audit.voidReasonCol
  };
}

function mapBiayaKategoriToArusKas_(kategori) {
  var trimmed = kategori ? kategori.toString().trim() : '';
  return trimmed || 'Lain-lain';
}

function inferArusKasKategoriFromKeterangan_(keterangan, aksi) {
  var ket = (keterangan || '').toLowerCase();
  if (ket.indexOf('kasbon') >= 0) return 'Kasbon';
  if (ket.indexOf('pembelian bb') >= 0) return 'Pembelian Bahan Baku';
  if (ket.indexOf('biaya ops') >= 0) {
    var match = (keterangan || '').match(/biaya ops\s*\[([^\]]+)\]/i);
    if (match && match[1]) return mapBiayaKategoriToArusKas_(match[1].trim());
    return 'Lain-lain';
  }
  if (ket.indexOf('inject') >= 0) return 'Inject';
  if (normalizeArusKasAksi_(aksi) === 'Masuk') return 'Inject';
  return 'Lain-lain';
}

function resolveArusKasKategori_(explicitKategori, keterangan, aksi) {
  var explicit = explicitKategori ? explicitKategori.toString().trim() : '';
  if (explicit) return explicit;
  return inferArusKasKategoriFromKeterangan_(keterangan, aksi);
}

function getArusKasSheetReadOnly_() {
  return getAppSpreadsheet_().getSheetByName('ARUS KAS');
}

function ensureArusKasSheet_() {
  var ss = getAppSpreadsheet_();
  var sheet = ss.getSheetByName('ARUS KAS');
  if (!sheet) {
    sheet = ss.insertSheet('ARUS KAS');
  }
  ensureArusKasSheetHeaders_(sheet);
  return sheet;
}

function ensureArusKasSheetHeaders_(sheet) {
  if (!sheet) return;
  var headers = sheet.getRange(1, 1, 1, Math.max(sheet.getLastColumn(), 8)).getValues()[0];
  var h0 = headers[0] ? headers[0].toString().trim() : '';
  if (!h0 || h0 !== 'Tanggal') {
    sheet.getRange(1, 1, 1, 8).setValues([[
      'Tanggal', 'Sumber Dana', 'Aksi', 'Jumlah', 'Keterangan', 'Dibuat', 'Kategori', 'ID'
    ]]);
  } else if (headers[6] && headers[6].toString().trim().toLowerCase() !== 'kategori') {
    sheet.getRange(1, 7).setValue('Kategori');
  }
  ensureTransactionIdHeader_(sheet, TX_ID_COL_.ARUS_KAS);
  ensureColumnByHeader_(sheet, 'Source Type');
  ensureColumnByHeader_(sheet, 'Source ID');
  ensureAuditColumns_(sheet);
}

function buildKasbonArusKasKeterangan_(aksi, pegawai, keterangan) {
  var label = aksi === 'Pinjaman' ? 'Kasbon Pinjaman' : 'Kasbon Bayar';
  return label + ' [' + pegawai + ']: ' + (keterangan || '-');
}

function buildBiayaOpsArusKasKeterangan_(kategori, keterangan) {
  return 'Biaya Ops [' + (kategori || 'Lain-lain') + ']: ' + (keterangan || '-');
}

function buildPembelianBbArusKasKeterangan_(nama, supplier, metodeBayar) {
  return 'Pembelian BB: ' + nama + (supplier ? ' (' + supplier + ')' : '') + ' · ' + metodeBayar;
}

function parseKasbonArusKasKeterangan_(keterangan) {
  var ket = keterangan ? keterangan.toString().trim() : '';
  var m = ket.match(/^Kasbon (Pinjaman|Bayar) \[([^\]]+)\]:\s*(.*)$/);
  if (!m) return null;
  return {
    aksi: m[1] === 'Pinjaman' ? 'Pinjaman' : 'Bayar',
    pegawai: m[2].trim(),
    keterangan: m[3]
  };
}

function parseBiayaOpsArusKasKeterangan_(keterangan) {
  var ket = keterangan ? keterangan.toString().trim() : '';
  var m = ket.match(/^Biaya Ops \[([^\]]+)\]:\s*(.*)$/);
  if (!m) return null;
  return { kategori: m[1].trim(), keterangan: m[2] };
}

function parsePembelianBbArusKasKeterangan_(keterangan) {
  var ket = keterangan ? keterangan.toString().trim() : '';
  var m = ket.match(/^Pembelian BB:\s*(.+?)(?:\s*\(([^)]*)\))?\s*·\s*(.+)$/);
  if (!m) return null;
  return { nama: m[1].trim(), supplier: m[2] ? m[2].trim() : '', metodeBayar: m[3].trim() };
}

function isKasbonFromBiayaOpsKeterangan_(keterangan) {
  return keterangan && keterangan.toString().indexOf('Dari Biaya Ops: ') === 0;
}

function extractBiayaOpsKeteranganFromKasbon_(kasbonKeterangan) {
  if (!isKasbonFromBiayaOpsKeterangan_(kasbonKeterangan)) return '';
  return kasbonKeterangan.toString().substring('Dari Biaya Ops: '.length).trim();
}

function amountsMatch_(a, b) {
  return Math.abs(parseSheetNumber(a) - parseSheetNumber(b)) < 0.005;
}

function datesMatchIso_(dateA, dateB) {
  var da = parseSheetDate(dateA);
  var db = parseSheetDate(dateB);
  if (da && db) return formatDateIso(da) === formatDateIso(db);
  return String(dateA || '').trim() === String(dateB || '').trim();
}

function deleteSheetRowAt_(sheet, rowIndex) {
  if (!sheet || !rowIndex || rowIndex < 2) return false;
  if (rowIndex > sheet.getLastRow()) return false;
  sheet.deleteRow(rowIndex);
  return true;
}

function findArusKasRowIndexByLinkedRef_(refId) {
  if (!refId) return 0;
  var sheet = getArusKasSheetReadOnly_();
  if (!sheet) return 0;
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return 0;
  var layout = getArusKasExtendedLayout_(sheet);
  var colCount = Math.max(sheet.getLastColumn(), TX_ID_COL_.ARUS_KAS);
  var data = sheet.getRange(1, 1, lastRow, colCount).getValues();
  var token = 'ref:' + refId;
  // Pass 1: Source ID column only (priority match)
  for (var i = data.length - 1; i >= 1; i--) {
    if (isArusKasHeaderRow_(data[i])) continue;
    if (isRowVoid_(data[i], layout)) continue;
    if (layout.sourceIdCol >= 0) {
      var srcId = data[i][layout.sourceIdCol];
      if (srcId && srcId.toString().trim() === refId) return i + 1;
    }
  }
  // Pass 2: Keterangan fallback (legacy ref token support)
  for (var i = data.length - 1; i >= 1; i--) {
    if (isArusKasHeaderRow_(data[i])) continue;
    if (isRowVoid_(data[i], layout)) continue;
    var rawKet = data[i][layout.keteranganCol];
    if (rawKet && rawKet.toString().indexOf(token) >= 0) return i + 1;
  }
  return 0;
}

function findArusKasRowBySourceId_(sourceId, layout) {
  if (!sourceId) return 0;
  return findArusKasRowIndexByLinkedRef_(sourceId);
}

// DERIVED JOURNAL — void Arus Kas dari sumber (satu arah)
function voidDerivedArusKasBySourceId_(sourceId, reason) {
  if (!sourceId) return false;
  var sheet = getArusKasSheetReadOnly_();
  if (!sheet) return false;
  var layout = getArusKasExtendedLayout_(sheet);
  var rowIdx = findArusKasRowBySourceId_(sourceId, layout);
  if (!rowIdx) return false;
  var rowData = sheet.getRange(rowIdx, 1, 1, Math.max(sheet.getLastColumn(), 8)).getValues()[0];
  if (isRowVoid_(rowData, layout)) return true;
  markRowVoid_(sheet, rowIdx, reason || 'Dibatalkan dari sumber', layout);
  return true;
}

function findJurnalStockRowBySourceId_(sourceId, layout) {
  if (!sourceId) return 0;
  var sheet = getJurnalStockSheet();
  if (!sheet) return 0;
  layout = layout || getJurnalStockExtendedLayout_(sheet);
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return 0;
  var colCount = Math.max(sheet.getLastColumn(), 5);
  var data = sheet.getRange(1, 1, lastRow, colCount).getValues();
  for (var i = data.length - 1; i >= 1; i--) {
    if (isRowVoid_(data[i], layout)) continue;
    if (layout.sourceIdCol >= 0) {
      var src = data[i][layout.sourceIdCol];
      if (src && src.toString().trim() === sourceId) return i + 1;
    }
  }
  return 0;
}

// DERIVED JOURNAL — void Jurnal Stock dari sumber pembelian (satu arah)
function voidDerivedJurnalStockBySourceId_(sourceId, reason, legacyHint) {
  var sheet = getJurnalStockSheet();
  if (!sheet) return false;
  var layout = getJurnalStockExtendedLayout_(sheet);
  var jsIdx = findJurnalStockRowBySourceId_(sourceId, layout);
  if (!jsIdx && legacyHint && legacyHint.nama) {
    // LEGACY REF SUPPORT — hanya jika tidak ada Source ID di jurnal
    jsIdx = findJurnalStockRowIndexByMatch_(
      legacyHint.tanggalIso,
      legacyHint.nama,
      'Pemasukan',
      legacyHint.jumlah
    );
    if (jsIdx) {
      var legacyRow = sheet.getRange(jsIdx, 1, 1, Math.max(sheet.getLastColumn(), 5)).getValues()[0];
      if (layout.sourceIdCol >= 0 && legacyRow[layout.sourceIdCol]) jsIdx = 0;
    }
  }
  if (!jsIdx) return false;

  var jsRow = sheet.getRange(jsIdx, 1, 1, Math.max(sheet.getLastColumn(), 5)).getValues()[0];
  if (isRowVoid_(jsRow, layout)) return true;

  var typeNorm = normalizeJurnalStockType(jsRow[2]);
  var jumlahNum = parseSheetNumber(jsRow[3]);
  var satuanNorm = jsRow[4] ? normalizeSatuanStock(jsRow[4]) : '';
  var nama = jsRow[1] ? jsRow[1].toString().trim() : '';

  if (typeNorm === 'Pemasukan' && jumlahNum > 0 && satuanNorm && nama) {
    try {
      updateStockOpnameBalance_(nama, -jumlahNum, satuanNorm);
    } catch (ignore) {}
  }

  markRowVoid_(sheet, jsIdx, reason || 'Dibatalkan dari pembelian', layout);
  return true;
}

function findArusKasRowIndexByMatch_(tanggalIso, aksi, jumlah, keteranganExact) {
  var sheet = getArusKasSheetReadOnly_();
  if (!sheet) return 0;
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return 0;
  var layout = getArusKasExtendedLayout_(sheet);
  var colCount = Math.max(sheet.getLastColumn(), TX_ID_COL_.ARUS_KAS);
  var data = sheet.getRange(1, 1, lastRow, colCount).getValues();
  var wantAksi = normalizeArusKasAksi_(aksi);
  var wantKet = keteranganExact ? keteranganExact.toString().trim() : '';
  for (var i = data.length - 1; i >= 1; i--) {
    if (isArusKasHeaderRow_(data[i])) continue;
    if (isRowVoid_(data[i], layout)) continue;
    var parsed = parseArusKasRow_(data[i], i + 1, layout);
    if (!parsed) continue;
    if (parsed.aksi !== wantAksi) continue;
    if (!amountsMatch_(parsed.jumlah, jumlah)) continue;
    if (wantKet && parsed.keterangan.trim() !== wantKet) continue;
    if (tanggalIso && !datesMatchIso_(parsed.tanggal, tanggalIso)) continue;
    return i + 1;
  }
  return 0;
}

function findJurnalStockRowIndexByMatch_(tanggalIso, nama, type, jumlah) {
  var sheet = getJurnalStockSheet();
  if (!sheet) return 0;
  var data = sheet.getDataRange().getValues();
  var wantType = normalizeJurnalStockType(type);
  var wantNama = nama ? nama.toString().trim().toLowerCase() : '';
  for (var i = data.length - 1; i >= 1; i--) {
    var row = data[i];
    var jsLayout = getJurnalStockExtendedLayout_(sheet);
    if (isRowVoid_(row, jsLayout)) continue;
    var rowNama = row[1] ? row[1].toString().trim().toLowerCase() : '';
    if (wantNama && rowNama !== wantNama) continue;
    var rowType = normalizeJurnalStockType(row[2]);
    if (rowType !== wantType) continue;
    if (!amountsMatch_(row[3], jumlah)) continue;
    if (tanggalIso && !datesMatchIso_(row[0], tanggalIso)) continue;
    return i + 1;
  }
  return 0;
}

// DERIVED JOURNAL — append Arus Kas dari transaksi sumber terintegrasi
function appendArusKasRowIntegrated_(tanggalWrite, metodePembayaran, aksi, jumlah, keterangan, kategori, sourceRefId, sourceType) {
  var jumlahNum = parseSheetNumber(jumlah);
  if (jumlahNum <= 0) throw new Error('Jumlah arus kas harus lebih dari 0.');

  var pembayaranNorm = normalizeMetodePembayaranKas_(metodePembayaran);
  if (!isValidMetodePembayaranKas_(pembayaranNorm)) {
    throw new Error('Pembayaran arus kas tidak valid (Saldo Debit / Petty Cash).');
  }

  var jenis = pembayaranNorm === 'Cash' ? 'Petty Cash' : 'Debit';
  var sumberSheet = formatArusKasSumberForSheet_(jenis);
  var ket = validateStringLength_(keterangan || '', 'Keterangan', STRING_LIMIT_KETERANGAN);
  if (sourceRefId) ket = validateStringLength_(appendLinkedRef_(ket, sourceRefId), 'Keterangan', STRING_LIMIT_KETERANGAN);
  var kat = validateStringLength_(
    resolveArusKasKategori_(kategori, ket, aksi),
    'Kategori',
    STRING_LIMIT_NAMA
  );

  var resolvedSourceType = sourceType || resolveSourceTypeFromRefId_(sourceRefId) || SOURCE_TYPE_.MANUAL;
  if (!sourceRefId) resolvedSourceType = SOURCE_TYPE_.MANUAL;

  var sheet = ensureArusKasSheet_();
  var extLayout = getArusKasExtendedLayout_(sheet);
  var newRow = sheet.getLastRow() + 1;
  var arusId = generateTransactionId_('AK');
  var colCount = Math.max(sheet.getLastColumn(), extLayout.voidReasonCol + 1, 11);
  var rowArr = new Array(colCount).fill('');
  rowArr[0] = tanggalWrite;
  rowArr[1] = sumberSheet;
  rowArr[2] = normalizeArusKasAksi_(aksi);
  rowArr[3] = formatRupiahForSheet(jumlahNum);
  rowArr[4] = ket;
  rowArr[5] = formatDateIso(new Date());
  rowArr[6] = kat;
  rowArr[TX_ID_COL_.ARUS_KAS - 1] = arusId;
  if (extLayout.sourceTypeCol >= 0) rowArr[extLayout.sourceTypeCol] = resolvedSourceType;
  if (extLayout.sourceIdCol >= 0 && sourceRefId) rowArr[extLayout.sourceIdCol] = sourceRefId;
  sheet.getRange(newRow, 1, 1, colCount).setValues([rowArr]);
  return arusId;
}

function appendArusKasKeluarIntegrated_(tanggalWrite, metodePembayaran, jumlah, keterangan, kategori, sourceRefId, sourceType) {
  return appendArusKasRowIntegrated_(tanggalWrite, metodePembayaran, 'Keluar', jumlah, keterangan, kategori, sourceRefId, sourceType);
}

function appendArusKasMasukIntegrated_(tanggalWrite, metodePembayaran, jumlah, keterangan, kategori, sourceRefId, sourceType) {
  return appendArusKasRowIntegrated_(tanggalWrite, metodePembayaran, 'Masuk', jumlah, keterangan, kategori, sourceRefId, sourceType);
}

function parseArusKasRow_(row, rowIndex, layout) {
  if (!row || isArusKasHeaderRow_(row)) return null;
  var nominal = parseSheetNumber(row[3]);
  if (nominal <= 0) return null;
  var jenisRaw = trimArusKasCell_(row[1]).toLowerCase();
  if (jenisRaw === 'jenis' || jenisRaw === 'sumber dana') return null;

  layout = layout || getArusKasExtendedLayout_(getArusKasSheetReadOnly_());
  if (isRowVoid_(row, layout)) return null; // VOID / AUDIT — diabaikan dari list/ringkasan

  var rowDate = parseSheetDate(row[0]);
  var aksi = normalizeArusKasAksi_(row[2]);
  var keterangan = trimArusKasCell_(row[layout.keteranganCol]);
  var dibuatDate = null;
  if (layout.dibuatCol >= 0) {
    dibuatDate = parseSheetDate(row[layout.dibuatCol]);
  }
  var kategori = '';
  if (layout.hasKategori && layout.kategoriCol >= 0) {
    kategori = trimArusKasCell_(row[layout.kategoriCol]);
  }
  kategori = resolveArusKasKategori_(kategori, keterangan, aksi);

  var sourceType = layout.sourceTypeCol >= 0 ? trimArusKasCell_(row[layout.sourceTypeCol]) : '';
  var sourceId = layout.sourceIdCol >= 0 ? trimArusKasCell_(row[layout.sourceIdCol]) : '';
  if (!sourceId) sourceId = extractLinkedRefId_(keterangan); // LEGACY REF SUPPORT
  if (!sourceType && sourceId) sourceType = resolveSourceTypeFromRefId_(sourceId);

  return {
    id: readRowStableId_(row, TX_ID_COL_.ARUS_KAS, rowIndex, 'AK'),
    rowIndex: rowIndex,
    tanggal: rowDate ? formatDateIso(rowDate) : trimArusKasCell_(row[0]),
    jenis: normalizeArusKasJenis_(row[1]),
    aksi: aksi,
    jumlah: nominal,
    keterangan: keterangan,
    kategori: kategori,
    dibuat: dibuatDate ? formatDateIso(dibuatDate) : '',
    sourceType: sourceType,
    sourceId: sourceId,
    status: AUDIT_STATUS_ACTIVE_
  };
}

function parseArusKasRowForVoid_(row, rowIndex, layout) {
  if (!row || isArusKasHeaderRow_(row)) return null;
  var nominal = parseSheetNumber(row[3]);
  if (nominal <= 0) return null;
  layout = layout || getArusKasExtendedLayout_(getArusKasSheetReadOnly_());
  var keteranganCol = layout.keteranganCol >= 0 ? layout.keteranganCol : 4;
  var keterangan = trimArusKasCell_(row[keteranganCol]);
  var sourceType = layout.sourceTypeCol >= 0 ? trimArusKasCell_(row[layout.sourceTypeCol]) : '';
  var sourceId = layout.sourceIdCol >= 0 ? trimArusKasCell_(row[layout.sourceIdCol]) : '';
  if (!sourceId) sourceId = extractLinkedRefId_(keterangan); // LEGACY REF SUPPORT
  if (!sourceType && sourceId) sourceType = resolveSourceTypeFromRefId_(sourceId);
  return {
    id: readRowStableId_(row, TX_ID_COL_.ARUS_KAS, rowIndex, 'AK'),
    keterangan: keterangan,
    sourceType: sourceType,
    sourceId: sourceId
  };
}

function getArusKasEntries_(filterPayload) {
  var sheet = getArusKasSheetReadOnly_();
  if (!sheet) return [];
  ensureTransactionIdHeader_(sheet, TX_ID_COL_.ARUS_KAS);
  backfillMissingTransactionIds_(sheet, TX_ID_COL_.ARUS_KAS, 'AK');
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  var filter = normalizeServerListFilter_(filterPayload);
  var layout = getArusKasExtendedLayout_(sheet);
  var colCount = Math.max(sheet.getLastColumn(), TX_ID_COL_.ARUS_KAS);
  var data = sheet.getRange(1, 1, lastRow, colCount).getValues();
  var entries = [];
  for (var i = 1; i < data.length; i++) {
    var parsed = parseArusKasRow_(data[i], i + 1, layout);
    if (!parsed) continue;
    if (filter.kategori !== 'ALL' && parsed.kategori !== filter.kategori) continue;
    if (filter.jenis !== 'ALL' && parsed.jenis !== filter.jenis) continue;
    if (!matchesServerDateFilter_(parsed.tanggal, filter)) continue;
    entries.push(parsed);
  }
  entries.sort(function(a, b) {
    return compareSheetDatesDesc(a.tanggal, b.tanggal);
  });
  return entries;
}

function getHelperArusKasKategoriList_() {
  var sheet = getAppSpreadsheet_().getSheetByName('HELPER');
  if (!sheet) return [];
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  var data = sheet.getRange(2, 9, lastRow - 1, 1).getValues();
  var list = [];
  var seen = {};
  for (var i = 0; i < data.length; i++) {
    var val = data[i][0] ? data[i][0].toString().trim() : '';
    if (!val) continue;
    if (val.toLowerCase() === 'kategori') continue;
    if (val.charAt(0) === '(') continue;
    var key = val.toLowerCase();
    if (seen[key]) continue;
    seen[key] = true;
    list.push(val);
  }
  return list;
}

function collectDistinctArusKasKategori_(entries) {
  var seen = {};
  var list = [];
  function addCat(val) {
    var t = val ? val.toString().trim() : '';
    if (!t) return;
    var key = t.toLowerCase();
    if (seen[key]) return;
    seen[key] = true;
    list.push(t);
  }
  var i;
  var helperCats = getHelperArusKasKategoriList_();
  for (i = 0; i < helperCats.length; i++) {
    addCat(helperCats[i]);
  }
  for (i = 0; i < ARUS_KAS_DEFAULT_KATEGORI_.length; i++) {
    addCat(ARUS_KAS_DEFAULT_KATEGORI_[i]);
  }
  entries = entries || [];
  for (i = 0; i < entries.length; i++) {
    addCat(entries[i].kategori);
  }
  list.sort(function(a, b) { return a.localeCompare(b, 'id'); });
  return list;
}

function buildArusKasRingkasan_(entries) {
  var ringkasan = {
    saldoDebit: 0,
    saldoPettyCash: 0,
    totalMasukDebit: 0,
    totalKeluarDebit: 0,
    totalMasukPetty: 0,
    totalKeluarPetty: 0,
    perKategori: {},
    perKategoriList: []
  };
  for (var i = 0; i < entries.length; i++) {
    var e = entries[i];
    var isMasuk = e.aksi === 'Masuk';
    if (e.jenis === 'Debit') {
      if (isMasuk) {
        ringkasan.totalMasukDebit += e.jumlah;
        ringkasan.saldoDebit += e.jumlah;
      } else {
        ringkasan.totalKeluarDebit += e.jumlah;
        ringkasan.saldoDebit -= e.jumlah;
      }
    } else {
      if (isMasuk) {
        ringkasan.totalMasukPetty += e.jumlah;
        ringkasan.saldoPettyCash += e.jumlah;
      } else {
        ringkasan.totalKeluarPetty += e.jumlah;
        ringkasan.saldoPettyCash -= e.jumlah;
      }
    }
    if (!isMasuk) {
      var kat = e.kategori || 'Lain-lain';
      ringkasan.perKategori[kat] = (ringkasan.perKategori[kat] || 0) + e.jumlah;
    }
  }
  var keys = Object.keys(ringkasan.perKategori);
  keys.sort(function(a, b) {
    var diff = ringkasan.perKategori[b] - ringkasan.perKategori[a];
    if (diff !== 0) return diff;
    return a.localeCompare(b, 'id');
  });
  ringkasan.perKategoriList = keys.map(function(k) {
    return { kategori: k, total: ringkasan.perKategori[k] };
  });
  return ringkasan;
}

function getKategoriArusKas() {
  try {
    return runPublicRead_(function() {
    var entries = getArusKasEntries_();
    return { status: 'success', data: collectDistinctArusKasKategori_(entries) };
    });
  } catch (e) {
    logError_('getKategoriArusKas', e);
    return respondError_(e);
  }
}

function getArusKasList(filterPayload) {
  try {
    return runPublicRead_(function() {
      var allEntries = getArusKasEntries_({});
      var entries = getArusKasEntries_(filterPayload);
      return {
        status: 'success',
        data: entries,
        kategoriList: collectDistinctArusKasKategori_(allEntries),
        ringkasan: buildArusKasRingkasan_(entries),
        saldoRealtime: buildArusKasRingkasan_(allEntries)
      };
    });
  } catch (e) {
    logError_('getArusKasList', e);
    return respondError_(e);
  }
}

function addArusKasEntry(payload) {
  try {
    return runWithScriptLock_(function() {
      payload = payload || {};
      var jenis = normalizeArusKasJenis_(payload.jenis);
      var aksi = normalizeArusKasAksi_(payload.aksi);
      var keterangan = validateStringLength_(payload.keterangan || '', 'Keterangan', STRING_LIMIT_KETERANGAN);
      var kategori = validateStringLength_(
        resolveArusKasKategori_(payload.kategori, keterangan, aksi),
        'Kategori',
        STRING_LIMIT_NAMA
      );
      var nominal = parseSheetNumber(payload.jumlah);
      if (nominal <= 0) throw new Error('Jumlah harus lebih dari 0.');

      // GUARD VALIDATOR — tolak entry manual yang termasuk modul lain
      var guardResult = validateManualArusKasPayload_({ kategori: kategori, keterangan: keterangan });
      if (!guardResult.valid) throw new Error(guardResult.message);

      var rowDate = parseSheetDate(payload.tanggal) || parseSheetDate((payload.tanggal || '') + 'T00:00:00');
      if (!rowDate) throw new Error('Tanggal tidak valid.');
      var tanggalWrite = formatDateIso(rowDate);

      var sheet = ensureArusKasSheet_();
      var extLayout = getArusKasExtendedLayout_(sheet);
      var newRow = sheet.getLastRow() + 1;
      var arusId = generateTransactionId_('AK');
      var colCount = Math.max(sheet.getLastColumn(), extLayout.voidReasonCol + 1, 11);
      var rowArr = new Array(colCount).fill('');
      rowArr[0] = tanggalWrite;
      rowArr[1] = formatArusKasSumberForSheet_(jenis);
      rowArr[2] = aksi;
      rowArr[3] = formatRupiahForSheet(nominal);
      rowArr[4] = keterangan;
      rowArr[5] = formatDateIso(new Date());
      rowArr[6] = kategori;
      rowArr[TX_ID_COL_.ARUS_KAS - 1] = arusId;
      if (extLayout.sourceTypeCol >= 0) rowArr[extLayout.sourceTypeCol] = SOURCE_TYPE_.MANUAL;
      sheet.getRange(newRow, 1, 1, colCount).setValues([rowArr]);
      SpreadsheetApp.flush();
      return { status: 'success', message: 'Transaksi arus kas berhasil disimpan.', id: arusId };
    });
  } catch (e) {
    logError_('addArusKasEntry', e);
    return respondError_(e);
  }
}

function deleteArusKasEntry(idOrRowId) {
  try {
    return runWithScriptLock_(function() {
      var sheet = getArusKasSheetReadOnly_();
      if (!sheet) throw new Error("Sheet 'ARUS KAS' tidak ditemukan.");

      var idx = findTransactionRowById_(sheet, TX_ID_COL_.ARUS_KAS, idOrRowId);
      if (!idx) throw new Error('Data arus kas tidak ditemukan.');

      var layout = getArusKasExtendedLayout_(sheet);
      var colCount = Math.max(sheet.getLastColumn(), TX_ID_COL_.ARUS_KAS);
      var rowData = sheet.getRange(idx, 1, 1, colCount).getValues()[0];
      if (isRowVoid_(rowData, layout)) throw new Error('Transaksi arus kas sudah dibatalkan.');

      var entry = parseArusKasRowForVoid_(rowData, idx, layout);
      if (entry && isIntegratedArusKasEntry_(entry)) {
        var label = resolveSourceTypeLabelForError_(entry.sourceType);
        throw new Error(
          'Transaksi ini berasal dari ' + label + '. Batalkan dari menu sumber agar data tetap konsisten.'
        );
      }

      markRowVoid_(sheet, idx, 'Batalkan arus kas manual', layout);
      SpreadsheetApp.flush();

      return { status: 'success', message: 'Transaksi arus kas manual berhasil dibatalkan.' };
    });
  } catch (e) {
    logError_('deleteArusKasEntry', e);
    return respondError_(e);
  }
}

// ==========================================
// FITUR: TRANSFER INTERNAL ANTAR KAS
// Transfer dana antara Saldo Debit ↔ Petty Cash
// ==========================================

/**
 * Build keterangan string for Transfer Internal Arus Kas rows.
 * Format: "Transfer dari {dariKas} ke {keKas}: {keterangan}"
 * @param {string} dariKas - Sumber kas (e.g., "Saldo Debit", "Petty Cash")
 * @param {string} keKas - Tujuan kas (e.g., "Saldo Debit", "Petty Cash")
 * @param {string} keterangan - Keterangan tambahan dari user
 * @returns {string}
 */
function buildTransferKasKeterangan_(dariKas, keKas, keterangan) {
  var ket = keterangan ? keterangan.toString().trim() : '';
  var base = 'Transfer dari ' + dariKas + ' ke ' + keKas;
  return ket ? (base + ': ' + ket) : base;
}

/**
 * Parse keterangan Transfer Internal untuk mengekstrak dariKas dan keKas.
 * @param {string} keterangan - Keterangan dari Arus Kas row
 * @returns {{ dariKas: string, keKas: string } | null}
 */
function parseTransferKasRef_(keterangan) {
  if (!keterangan) return null;
  var ket = keterangan.toString().trim();
  // Strip linked ref token if present (e.g., " · ref:TF-xxx")
  ket = stripLinkedRefFromKeterangan_(ket);
  var m = ket.match(/^Transfer dari (.+?) ke (.+?)(?::\s+(.*))?$/);
  if (!m) return null;
  return {
    dariKas: m[1].trim(),
    keKas: m[2].trim()
  };
}

/**
 * Normalisasi input kas (dariKas/keKas) ke format internal untuk appendArusKasRowIntegrated_.
 * Accepted: "Debit", "Saldo Debit", "Petty Cash", "Cash"
 * Returns normalized metode: 'Debit' or 'Cash'
 * @param {string} kasInput
 * @returns {string} 'Debit' atau 'Cash' atau '' jika tidak valid
 */
function normalizeKasForTransfer_(kasInput) {
  if (!kasInput) return '';
  var s = kasInput.toString().trim().toLowerCase();
  if (s === 'debit' || s === 'saldo debit') return 'Debit';
  if (s === 'petty cash' || s === 'cash' || s === 'tunai') return 'Cash';
  return '';
}

/**
 * Format label kas untuk display/keterangan.
 * @param {string} kasNorm - 'Debit' atau 'Cash'
 * @returns {string} 'Saldo Debit' atau 'Petty Cash'
 */
function formatKasLabel_(kasNorm) {
  if (kasNorm === 'Cash') return 'Petty Cash';
  return 'Saldo Debit';
}

/**
 * Transfer Internal — pindahkan dana antar kas (Debit ↔ Petty Cash).
 * Creates 2 Arus Kas rows atomically with the same TF-xxx Source ID.
 *
 * @param {object} payload - { tanggal, dariKas, keKas, jumlah, keterangan }
 * @returns {{ status: string, id: string, message: string }}
 */
function addTransferKasEntry(payload) {
  try {
    return runWithScriptLock_(function() {
      if (!payload) throw new Error('Data transfer kosong.');

      // Parse and validate tanggal
      var tanggalStr = payload.tanggal ? payload.tanggal.toString().trim() : '';
      var rowDate = parseSheetDate(tanggalStr) || parseSheetDate(tanggalStr + 'T00:00:00');
      if (!rowDate) throw new Error('Tanggal tidak valid.');
      var tanggalWrite = formatDateIso(rowDate);

      // Normalize and validate dariKas / keKas
      var dariKasNorm = normalizeKasForTransfer_(payload.dariKas);
      var keKasNorm = normalizeKasForTransfer_(payload.keKas);
      if (!dariKasNorm) throw new Error('Sumber kas (dariKas) tidak valid. Pilih Saldo Debit atau Petty Cash.');
      if (!keKasNorm) throw new Error('Tujuan kas (keKas) tidak valid. Pilih Saldo Debit atau Petty Cash.');

      // Validate: dariKas ≠ keKas
      if (dariKasNorm === keKasNorm) {
        throw new Error('Sumber dan tujuan transfer tidak boleh sama.');
      }

      // Validate: jumlah > 0
      var jumlah = parseSheetNumber(payload.jumlah);
      if (jumlah <= 0) {
        throw new Error('Jumlah transfer harus lebih dari 0.');
      }

      // Build keterangan
      var dariKasLabel = formatKasLabel_(dariKasNorm);
      var keKasLabel = formatKasLabel_(keKasNorm);
      var userKeterangan = payload.keterangan ? validateStringLength_(payload.keterangan.toString().trim(), 'Keterangan', STRING_LIMIT_KETERANGAN) : '';
      var keterangan = buildTransferKasKeterangan_(dariKasLabel, keKasLabel, userKeterangan);

      // Generate shared TF-xxx Source ID
      var transferId = generateTransactionId_('TF');

      // Create 2 Arus Kas rows atomically
      // Row 1: Keluar from dariKas
      var arusId1 = null;
      try {
        arusId1 = appendArusKasRowIntegrated_(
          tanggalWrite,
          dariKasNorm,
          'Keluar',
          jumlah,
          keterangan,
          'Transfer Internal',
          transferId,
          SOURCE_TYPE_.TRANSFER_INTERNAL
        );
      } catch (err1) {
        throw new Error('Gagal membuat transaksi keluar: ' + err1.message);
      }

      // Row 2: Masuk to keKas
      try {
        appendArusKasRowIntegrated_(
          tanggalWrite,
          keKasNorm,
          'Masuk',
          jumlah,
          keterangan,
          'Transfer Internal',
          transferId,
          SOURCE_TYPE_.TRANSFER_INTERNAL
        );
      } catch (err2) {
        // Rollback row 1 if row 2 fails
        try {
          voidDerivedArusKasBySourceId_(transferId, 'Rollback transfer gagal');
        } catch (ignore) {}
        throw new Error('Gagal membuat transaksi masuk: ' + err2.message);
      }

      SpreadsheetApp.flush();

      return {
        status: 'success',
        id: transferId,
        message: 'Transfer dari ' + dariKasLabel + ' ke ' + keKasLabel + ' berhasil dicatat.'
      };
    });
  } catch (e) {
    logError_('addTransferKasEntry', e);
    return respondError_(e);
  }
}

/**
 * Void Transfer Internal — batalkan kedua Arus Kas rows yang memiliki TF-xxx Source ID yang sama.
 * @param {string} transferId - TF-xxx Source ID
 * @param {string} reason - Alasan void
 * @returns {{ status: string, message: string }}
 */
function voidTransferKasEntry_(transferId, reason) {
  if (!transferId) throw new Error('Transfer ID tidak valid.');

  var sheet = getArusKasSheetReadOnly_();
  if (!sheet) throw new Error("Sheet 'ARUS KAS' tidak ditemukan.");

  var layout = getArusKasExtendedLayout_(sheet);
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) throw new Error('Data transfer tidak ditemukan.');

  var colCount = Math.max(sheet.getLastColumn(), TX_ID_COL_.ARUS_KAS);
  var data = sheet.getRange(1, 1, lastRow, colCount).getValues();

  // Find ALL rows with this TF-xxx Source ID
  var matchedRows = [];
  for (var i = data.length - 1; i >= 1; i--) {
    if (isArusKasHeaderRow_(data[i])) continue;
    var sourceId = '';
    if (layout.sourceIdCol >= 0) {
      sourceId = data[i][layout.sourceIdCol] ? data[i][layout.sourceIdCol].toString().trim() : '';
    }
    if (sourceId === transferId) {
      matchedRows.push(i + 1); // row index (1-based)
    }
  }

  if (matchedRows.length === 0) throw new Error('Data transfer tidak ditemukan.');

  // Check if already voided
  var allVoided = true;
  for (var j = 0; j < matchedRows.length; j++) {
    var rowData = data[matchedRows[j] - 1];
    if (!isRowVoid_(rowData, layout)) {
      allVoided = false;
      break;
    }
  }
  if (allVoided) throw new Error('Transfer sudah dibatalkan sebelumnya.');

  // Void all matched rows
  var voidReason = reason || 'Batalkan transfer internal';
  for (var k = 0; k < matchedRows.length; k++) {
    var rowIdx = matchedRows[k];
    var rd = data[rowIdx - 1];
    if (!isRowVoid_(rd, layout)) {
      markRowVoid_(sheet, rowIdx, voidReason, layout);
    }
  }

  SpreadsheetApp.flush();
  return {
    status: 'success',
    message: 'Transfer internal berhasil dibatalkan (' + matchedRows.length + ' baris Arus Kas di-void).'
  };
}

/**
 * Public endpoint — void Transfer Internal entry.
 * @param {string} transferId - TF-xxx Source ID
 * @param {string} reason - Alasan void (optional)
 * @returns {{ status: string, message: string }}
 */
function deleteTransferKasEntry(transferId, reason) {
  try {
    return runWithScriptLock_(function() {
      return voidTransferKasEntry_(transferId, reason);
    });
  } catch (e) {
    logError_('deleteTransferKasEntry', e);
    return respondError_(e);
  }
}

// ==========================================
// HUTANG SUPPLIER — Sheet Management
// ==========================================

/**
 * Lazy-creates the HUTANG_SUPPLIER sheet with all required column headers.
 * If the sheet already exists, returns it as-is without modification.
 * @returns {GoogleAppsScript.Spreadsheet.Sheet}
 */
function ensureHutangSupplierSheet_() {
  var ss = getAppSpreadsheet_();
  var sheet = ss.getSheetByName('HUTANG_SUPPLIER');
  if (sheet) return sheet;

  sheet = ss.insertSheet('HUTANG_SUPPLIER');
  sheet.getRange(1, 1, 1, 13).setValues([[
    'ID', 'Tanggal', 'Supplier', 'Ref Pembelian ID',
    'Total Hutang', 'Total Bayar', 'Sisa Hutang', 'Status',
    'Due Date', 'Keterangan', 'Status Audit', 'Void At', 'Void Reason'
  ]]);
  sheet.setFrozenRows(1);
  return sheet;
}

/**
 * Lazy-creates the PEMBAYARAN_SUPPLIER sheet with all required column headers.
 * If the sheet already exists, returns it as-is without modification.
 * @returns {GoogleAppsScript.Spreadsheet.Sheet}
 */
function ensurePembayaranSupplierSheet_() {
  var ss = getAppSpreadsheet_();
  var sheet = ss.getSheetByName('PEMBAYARAN_SUPPLIER');
  if (sheet) return sheet;

  sheet = ss.insertSheet('PEMBAYARAN_SUPPLIER');
  sheet.getRange(1, 1, 1, 11).setValues([[
    'ID', 'Tanggal', 'Supplier', 'Hutang ID', 'Ref Pembelian ID',
    'Jumlah Bayar', 'Sumber Dana', 'Keterangan', 'Status Audit', 'Void At', 'Void Reason'
  ]]);
  sheet.setFrozenRows(1);
  return sheet;
}

/**
 * Lazy-creates the PAYROLL_RUN sheet with all required column headers.
 * If the sheet already exists, returns it as-is without modification.
 * @returns {GoogleAppsScript.Spreadsheet.Sheet}
 */
function ensurePayrollRunSheet_() {
  var ss = getAppSpreadsheet_();
  var sheet = ss.getSheetByName('PAYROLL_RUN');
  if (sheet) {
    var lastCol = Math.max(sheet.getLastColumn(), 14);
    var header = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
    var updates = [];
    if (!header[12] || header[12].toString().trim() !== 'Scope') {
      updates.push({ col: 13, value: 'Scope' });
    }
    if (!header[13] || header[13].toString().trim() !== 'Nama Karyawan') {
      updates.push({ col: 14, value: 'Nama Karyawan' });
    }
    for (var i = 0; i < updates.length; i++) {
      sheet.getRange(1, updates[i].col).setValue(updates[i].value);
    }
    return sheet;
  }

  sheet = ss.insertSheet('PAYROLL_RUN');
  sheet.getRange(1, 1, 1, 14).setValues([[
    'Payroll ID', 'Tanggal Finalisasi', 'Periode Awal', 'Periode Akhir',
    'Tipe Payroll', 'Total Bruto', 'Total Kasbon', 'Total Netto',
    'Sumber Dana', 'Status', 'Void At', 'Void Reason',
    'Scope', 'Nama Karyawan'
  ]]);
  sheet.setFrozenRows(1);
  return sheet;
}

/**
 * Lazy-creates the PAYROLL_DETAIL sheet with all required column headers.
 * If the sheet already exists, returns it as-is without modification.
 * @returns {GoogleAppsScript.Spreadsheet.Sheet}
 */
function ensurePayrollDetailSheet_() {
  var ss = getAppSpreadsheet_();
  var sheet = ss.getSheetByName('PAYROLL_DETAIL');
  if (sheet) return sheet;

  sheet = ss.insertSheet('PAYROLL_DETAIL');
  sheet.getRange(1, 1, 1, 8).setValues([[
    'Payroll ID', 'Nama', 'Jabatan', 'Gaji Bruto',
    'Potongan Kasbon', 'Gaji Netto', 'Kasbon Payment ID', 'Keterangan'
  ]]);
  sheet.setFrozenRows(1);
  return sheet;
}

// ==========================================
// PAYROLL FINALIZATION — checkPayrollDuplicate_, finalizePayroll, getPayrollRunList
// postPayrollArusKas_, postPayrollKasbonPayments_
// ==========================================

/**
 * Checks if an active (non-VOID) Payroll Run already exists for the same period + type.
 * @param {string} periodeAwal - ISO date string (e.g. '2024-01-01')
 * @param {string} periodeAkhir - ISO date string (e.g. '2024-01-31')
 * @param {string} tipePayroll - 'PENJAHIT_BORONGAN' or 'KARYAWAN_TETAP'
 * @returns {boolean} true if duplicate exists
 */
function checkPayrollDuplicate_(periodeAwal, periodeAkhir, tipePayroll) {
  var sheet = ensurePayrollRunSheet_();
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return false;

  var data = sheet.getRange(2, 1, lastRow - 1, 12).getValues();
  var awal = (periodeAwal || '').toString().trim();
  var akhir = (periodeAkhir || '').toString().trim();
  var tipe = (tipePayroll || '').toString().trim().toUpperCase();

  for (var i = 0; i < data.length; i++) {
    var row = data[i];
    var rowAwal = row[2] ? row[2].toString().trim() : '';
    var rowAkhir = row[3] ? row[3].toString().trim() : '';
    var rowTipe = row[4] ? row[4].toString().trim().toUpperCase() : '';
    var rowStatus = row[9] ? row[9].toString().trim().toUpperCase() : '';

    if (rowStatus === AUDIT_STATUS_VOID_) continue;
    if (rowAwal === awal && rowAkhir === akhir && rowTipe === tipe) return true;
  }
  return false;
}

function checkPayrollEmployeeDuplicate_(periodeAwal, periodeAkhir, tipePayroll, employeeName) {
  if (!employeeName) return checkPayrollDuplicate_(periodeAwal, periodeAkhir, tipePayroll);
  var runSheet = ensurePayrollRunSheet_();
  var runLastRow = runSheet.getLastRow();
  if (runLastRow < 2) return false;

  var awal = (periodeAwal || '').toString().trim();
  var akhir = (periodeAkhir || '').toString().trim();
  var tipe = (tipePayroll || '').toString().trim().toUpperCase();
  var activePayrollIds = {};
  var runData = runSheet.getRange(2, 1, runLastRow - 1, 12).getValues();
  for (var i = 0; i < runData.length; i++) {
    var row = runData[i];
    var rowAwal = row[2] ? row[2].toString().trim() : '';
    var rowAkhir = row[3] ? row[3].toString().trim() : '';
    var rowTipe = row[4] ? row[4].toString().trim().toUpperCase() : '';
    var rowStatus = row[9] ? row[9].toString().trim().toUpperCase() : '';
    if (rowStatus === AUDIT_STATUS_VOID_) continue;
    if (rowAwal === awal && rowAkhir === akhir && rowTipe === tipe) {
      activePayrollIds[row[0] ? row[0].toString().trim() : ''] = true;
    }
  }

  var activeIds = Object.keys(activePayrollIds).filter(function(id) { return !!id; });
  if (!activeIds.length) return false;

  var detailSheet = ensurePayrollDetailSheet_();
  var detailLastRow = detailSheet.getLastRow();
  if (detailLastRow < 2) return false;
  var detailColCount = Math.max(detailSheet.getLastColumn(), 8);
  var detailData = detailSheet.getRange(2, 1, detailLastRow - 1, detailColCount).getValues();
  for (var d = 0; d < detailData.length; d++) {
    var payrollId = detailData[d][0] ? detailData[d][0].toString().trim() : '';
    if (!activePayrollIds[payrollId]) continue;
    var detailNama = detailData[d][1] ? detailData[d][1].toString().trim() : '';
    var detailStatus = detailData[d][8] ? detailData[d][8].toString().trim().toUpperCase() : '';
    if (detailStatus === AUDIT_STATUS_VOID_) continue;
    if (personNamesMatch_(detailNama, employeeName)) return true;
  }
  return false;
}

/**
 * Posts a single Arus Kas Keluar entry for the total netto of the payroll run.
 * @param {string} payrollId - PAY-xxx
 * @param {number} totalNetto - Total net salary amount
 * @param {string} tanggal - ISO date for the entry
 * @param {string} sumberDana - Normalized payment source ('Debit' or 'Cash')
 */
function postPayrollArusKas_(payrollId, totalNetto, tanggal, sumberDana) {
  if (totalNetto <= 0) return;
  var keterangan = 'Penggajian ' + payrollId;
  appendArusKasKeluarIntegrated_(tanggal, sumberDana, totalNetto, keterangan, 'Penggajian', payrollId, SOURCE_TYPE_.PENGGAJIAN);
}

/**
 * PAYROLL NON-CASH KASBON — catat pelunasan kasbon via potong gaji tanpa Arus Kas Masuk.
 * FIFO KASBON ALLOCATION — alokasi per Parent Loan ID.
 * @returns {Array} Array of { nama, kasbonPaymentId, kasbonPaymentIds, warnings }
 */
function postPayrollKasbonPayments_(payrollId, employees, kasbonMap, sumberDana, tanggal) {
  var results = [];
  var sheet = getKasbonSheet();
  if (!sheet) return results;
  ensureKasbonSheetHeaders(sheet);
  var metaLayout = getKasbonMetaLayout_(sheet);
  var allEntries = getKasbonEntries_();
  var sumberLabel = formatSumberDanaForSheet_(sumberDana);

  for (var i = 0; i < employees.length; i++) {
    var emp = employees[i];
    if (!emp.potonganKasbon || emp.potonganKasbon <= 0) continue;

    var potonganRequested = emp.potonganKasbon;
    var allocations = allocateKasbonPaymentFifo_(emp.nama, potonganRequested, allEntries);
    var totalAllocated = 0;
    for (var ai = 0; ai < allocations.length; ai++) {
      totalAllocated += allocations[ai].amountApplied;
    }

    var empWarnings = [];
    if (totalAllocated < potonganRequested) {
      empWarnings.push(
        emp.nama + ': potongan dikurangi dari ' + potonganRequested +
        ' menjadi ' + totalAllocated + ' (sisa kasbon tidak cukup)'
      );
    }

    var paymentIds = [];
    var keteranganBase = 'Pelunasan kasbon via potong gaji payroll ' + payrollId + ' - non-cash';

    if (allocations.length > 0) {
      for (var j = 0; j < allocations.length; j++) {
        var alloc = allocations[j];
        if (alloc.amountApplied <= 0) continue;
        var kasbonId = generateTransactionId_('KB');
        writeKasbonBayarRow_(sheet, metaLayout, {
          pegawai: emp.nama,
          tanggal: tanggal,
          nominal: alloc.amountApplied,
          keterangan: keteranganBase,
          tipe: 'Jangka Panjang',
          kasbonId: kasbonId,
          sumberLabel: sumberLabel,
          parentLoanId: alloc.loanId,
          allocationMethod: 'FIFO_PAYROLL',
          sourceType: 'PAYROLL',
          sourceId: payrollId,
          paymentMethod: 'POTONG_GAJI',
          postToArusKas: false
        });
        paymentIds.push(kasbonId);
        allEntries.push({
          pegawai: emp.nama,
          aksi: 'Bayar',
          nominal: alloc.amountApplied,
          parentLoanId: alloc.loanId,
          allocationMethod: 'FIFO_PAYROLL',
          tanggal: tanggal,
          postToArusKas: false
        });
      }
    } else if (potonganRequested > 0) {
      // LEGACY COMPATIBILITY — tidak ada Loan ID, satu baris LEGACY_AGGREGATE
      var kbInfo = kasbonMap[emp.nama] || {};
      var legacySisa = kbInfo.sisa || 0;
      var legacyAmount = Math.min(potonganRequested, legacySisa);
      if (legacyAmount < potonganRequested) {
        empWarnings.push(
          emp.nama + ': potongan dikurangi dari ' + potonganRequested +
          ' menjadi ' + legacyAmount + ' (sisa kasbon tidak cukup)'
        );
      }
      if (legacyAmount > 0) {
        var legacyKasbonId = generateTransactionId_('KB');
        writeKasbonBayarRow_(sheet, metaLayout, {
          pegawai: emp.nama,
          tanggal: tanggal,
          nominal: legacyAmount,
          keterangan: keteranganBase,
          tipe: 'Jangka Panjang',
          kasbonId: legacyKasbonId,
          sumberLabel: sumberLabel,
          parentLoanId: '',
          allocationMethod: 'LEGACY_AGGREGATE',
          sourceType: 'PAYROLL',
          sourceId: payrollId,
          paymentMethod: 'POTONG_GAJI',
          postToArusKas: false
        });
        paymentIds.push(legacyKasbonId);
      }
    }

    if (paymentIds.length > 0) {
      results.push({
        nama: emp.nama,
        kasbonPaymentId: paymentIds.join(','),
        kasbonPaymentIds: paymentIds,
        warnings: empWarnings
      });
    }
  }
  return results;
}

/**
 * Finalize Payroll — creates PAYROLL_RUN + PAYROLL_DETAIL + Arus Kas Keluar + Kasbon Bayar entries.
 * Wrapped in runWithScriptLock_ for atomicity.
 * @param {object} payload - { periodeAwal, periodeAkhir, tipePayroll, sumberDana, employeeName? }
 * @returns {{ status: string, id?: string, message: string }}
 */
function finalizePayroll(payload) {
  try {
    return runWithScriptLock_(function() {
      if (!payload) throw new Error('Payload finalisasi gaji kosong.');

      var periodeAwal = payload.periodeAwal ? payload.periodeAwal.toString().trim() : '';
      var periodeAkhir = payload.periodeAkhir ? payload.periodeAkhir.toString().trim() : '';
      var tipePayroll = payload.tipePayroll ? payload.tipePayroll.toString().trim().toUpperCase() : 'PENJAHIT_BORONGAN';
      var sumberDanaRaw = payload.sumberDana ? payload.sumberDana.toString().trim() : '';
      var employeeName = payload.employeeName ? payload.employeeName.toString().trim() : '';

      // Validate inputs
      if (!periodeAwal || !periodeAkhir) throw new Error('Periode awal dan akhir wajib diisi.');
      // Default tipePayroll if invalid
      if (tipePayroll !== 'PENJAHIT_BORONGAN' && tipePayroll !== 'KARYAWAN_TETAP') {
        tipePayroll = 'PENJAHIT_BORONGAN';
      }

      var sumberDana = normalizeMetodePembayaranKas_(sumberDanaRaw);
      if (!isValidMetodePembayaranKas_(sumberDana)) {
        throw new Error('Pilih sumber dana: Petty Cash atau Saldo Debit.');
      }

      // Check for duplicate
      if (employeeName) {
        if (checkPayrollEmployeeDuplicate_(periodeAwal, periodeAkhir, tipePayroll, employeeName)) {
          throw new Error('Payroll untuk ' + employeeName + ' periode ' + periodeAwal + '\u2013' + periodeAkhir + ' sudah ada.');
        }
      } else if (checkPayrollDuplicate_(periodeAwal, periodeAkhir, tipePayroll)) {
        throw new Error('Payroll untuk periode ' + periodeAwal + '\u2013' + periodeAkhir + ' sudah ada.');
      }

      // Call existing payroll calculation to get preview data
      var calcResult;
      if (tipePayroll === 'PENJAHIT_BORONGAN') {
        calcResult = getPenggajian(periodeAwal, periodeAkhir);
      } else {
        calcResult = getGajiKaryawan(periodeAwal, periodeAkhir);
      }

      if (!calcResult || calcResult.status !== 'success' || !calcResult.data || calcResult.data.length === 0) {
        throw new Error('Tidak ada data karyawan untuk periode dan tipe yang dipilih.');
      }

      var employees = calcResult.data;
      if (employeeName) {
        employees = employees.filter(function(emp) {
          var namaEmp = tipePayroll === 'PENJAHIT_BORONGAN' ? emp.penjahit : emp.nama;
          return personNamesMatch_(namaEmp, employeeName);
        });
        if (!employees.length) {
          throw new Error('Data gaji untuk ' + employeeName + ' tidak ditemukan pada periode ini.');
        }
      }
      var kasbonMap = calcResult.kasbon || {};
      var payrollWarnings = [];

      // Build employee list with bruto/kasbon/netto
      var empList = [];
      var totalBruto = 0;
      var totalKasbon = 0;
      var totalNetto = 0;

      for (var i = 0; i < employees.length; i++) {
        var emp = employees[i];
        var nama, jabatan, gajiBruto, potonganKasbon;

        if (tipePayroll === 'PENJAHIT_BORONGAN') {
          nama = emp.penjahit;
          jabatan = emp.jabatan || 'Penjahit Borongan';
          gajiBruto = emp.totalGajiBruto || 0;
          // Resolve kasbon from kasbonMap
          var kbInfo = kasbonMap[nama] || {};
          potonganKasbon = kbInfo.bayar || kbInfo.autoBayar || 0;
        } else {
          nama = emp.nama;
          jabatan = emp.jabatan || '';
          gajiBruto = emp.totalGaji || 0;
          potonganKasbon = emp.kasbonBayar || 0;
        }

        var gajiNetto = Math.max(0, gajiBruto - potonganKasbon);
        empList.push({
          nama: nama,
          jabatan: jabatan,
          gajiBruto: gajiBruto,
          potonganKasbon: potonganKasbon,
          gajiNetto: gajiNetto
        });
        totalBruto += gajiBruto;
        totalKasbon += potonganKasbon;
        totalNetto += gajiNetto;
      }

      // PAYROLL NON-CASH KASBON — pastikan potongan tidak melebihi sisa kasbon (FIFO cap)
      var kasbonEntriesPreview = getKasbonEntries_();
      totalKasbon = 0;
      totalNetto = 0;
      for (var capIdx = 0; capIdx < empList.length; capIdx++) {
        var capEmp = empList[capIdx];
        if (capEmp.potonganKasbon > 0) {
          var capAlloc = allocateKasbonPaymentFifo_(capEmp.nama, capEmp.potonganKasbon, kasbonEntriesPreview);
          var capActual = 0;
          for (var cai = 0; cai < capAlloc.length; cai++) {
            capActual += capAlloc[cai].amountApplied;
          }
          if (capActual === 0) {
            var capKb = kasbonMap[capEmp.nama] || {};
            capActual = Math.min(capEmp.potonganKasbon, capKb.sisa || 0);
          }
          if (capActual < capEmp.potonganKasbon) {
            payrollWarnings.push(
              capEmp.nama + ': potongan dikurangi dari ' + capEmp.potonganKasbon +
              ' menjadi ' + capActual + ' (sisa kasbon tidak cukup)'
            );
          }
          capEmp.potonganKasbon = capActual;
        }
        capEmp.gajiNetto = Math.max(0, capEmp.gajiBruto - capEmp.potonganKasbon);
        totalKasbon += capEmp.potonganKasbon;
        totalNetto += capEmp.gajiNetto;
      }

      // Generate payroll ID
      var payrollId = generateTransactionId_('PAY');
      var tanggalFinalisasi = formatDateIso(new Date());

      // Track what we've written for rollback purposes
      var payrollRunRowWritten = false;
      var payrollDetailRowsWritten = 0;
      var arusKasWritten = false;
      var kasbonPaymentIds = [];

      try {
        // Step 1: Write PAYROLL_RUN record
        var runSheet = ensurePayrollRunSheet_();
        var runRow = runSheet.getLastRow() + 1;
        runSheet.getRange(runRow, 1, 1, 14).setValues([[
          payrollId,
          tanggalFinalisasi,
          periodeAwal,
          periodeAkhir,
          tipePayroll,
          formatRupiahForSheet(totalBruto),
          formatRupiahForSheet(totalKasbon),
          formatRupiahForSheet(totalNetto),
          formatSumberDanaForSheet_(sumberDana),
          AUDIT_STATUS_ACTIVE_,
          '',
          '',
          employeeName ? 'PER_ORANG' : 'PERIODE',
          employeeName
        ]]);
        payrollRunRowWritten = true;

        // Step 2: Write PAYROLL_DETAIL records per employee
        var detailSheet = ensurePayrollDetailSheet_();
        for (var j = 0; j < empList.length; j++) {
	      var detail = empList[j];
	      var detailRow = detailSheet.getLastRow() + 1;
	      var detailKeterangan = employeeName ? 'Finalisasi per orang' : '';
	      detailSheet.getRange(detailRow, 1, 1, 8).setValues([[
	        payrollId,
	        detail.nama,
	        detail.jabatan,
	        formatRupiahForSheet(detail.gajiBruto),
	        formatRupiahForSheet(detail.potonganKasbon),
	        formatRupiahForSheet(detail.gajiNetto),
	        '', // Kasbon Payment ID (filled later if applicable)
	        detailKeterangan
	      ]]);
          payrollDetailRowsWritten++;
        }

        // Step 3: Post Arus Kas Keluar for total netto
        if (totalNetto > 0) {
          postPayrollArusKas_(payrollId, totalNetto, tanggalFinalisasi, sumberDana);
          arusKasWritten = true;
        }

        // Step 4: Post Kasbon Bayar for employees with deductions
        var empWithKasbon = empList.filter(function(e) { return e.potonganKasbon > 0; });
        if (empWithKasbon.length > 0) {
          var kasbonResults = postPayrollKasbonPayments_(payrollId, empWithKasbon, kasbonMap, sumberDana, tanggalFinalisasi);

          // Update PAYROLL_DETAIL with Kasbon Payment IDs
          if (kasbonResults && kasbonResults.length > 0) {
            for (var k = 0; k < kasbonResults.length; k++) {
              var resultIds = kasbonResults[k].kasbonPaymentIds || [];
              if (!resultIds.length && kasbonResults[k].kasbonPaymentId) {
                resultIds = kasbonResults[k].kasbonPaymentId.toString().split(',');
              }
              for (var kid = 0; kid < resultIds.length; kid++) {
                var pid = resultIds[kid] ? resultIds[kid].toString().trim() : '';
                if (pid) kasbonPaymentIds.push(pid);
              }
              if (kasbonResults[k].warnings && kasbonResults[k].warnings.length) {
                payrollWarnings = payrollWarnings.concat(kasbonResults[k].warnings);
              }
            }
            // Find and update matching detail rows
            var detailData = detailSheet.getRange(2, 1, detailSheet.getLastRow() - 1, 8).getValues();
            for (var m = 0; m < detailData.length; m++) {
              if (detailData[m][0] !== payrollId) continue;
              var detailNama = detailData[m][1] ? detailData[m][1].toString().trim() : '';
              for (var n = 0; n < kasbonResults.length; n++) {
                if (personNamesMatch_(detailNama, kasbonResults[n].nama)) {
                  detailSheet.getRange(m + 2, 7).setValue(kasbonResults[n].kasbonPaymentId);
                  break;
                }
              }
            }
          }
        }

        SpreadsheetApp.flush();

        var sumberMsg = sumberDana === 'Debit' ? 'Saldo Debit' : 'Petty Cash';
        var successMsg = 'Finalisasi gaji berhasil (' + empList.length + ' karyawan). Sumber dana: ' + sumberMsg + '.';
        if (payrollWarnings.length > 0) {
          successMsg += ' Peringatan: ' + payrollWarnings.join('; ');
        }
        return {
          status: 'success',
          id: payrollId,
          message: successMsg
        };

      } catch (writeErr) {
        // ROLLBACK: void all entries written so far
        try {
          if (arusKasWritten) {
            voidDerivedArusKasBySourceId_(payrollId, 'Rollback finalisasi gaji');
          }
          if (kasbonPaymentIds.length > 0) {
            for (var r = 0; r < kasbonPaymentIds.length; r++) {
              try { voidKasbonEntry_(kasbonPaymentIds[r], 'Rollback finalisasi gaji'); } catch (ignore) {}
            }
          }
          if (payrollRunRowWritten) {
            var runSheetRb = ensurePayrollRunSheet_();
            var runAudit = ensureAuditColumns_(runSheetRb);
            var rbLastRow = runSheetRb.getLastRow();
            for (var ri = rbLastRow; ri >= 2; ri--) {
              var rRow = runSheetRb.getRange(ri, 1).getValue();
              if (rRow && rRow.toString().trim() === payrollId) {
                markRowVoid_(runSheetRb, ri, 'Rollback finalisasi gaji', runAudit);
                break;
              }
            }
          }
          if (payrollDetailRowsWritten > 0) {
            var detSheetRb = ensurePayrollDetailSheet_();
            var detAudit = ensureAuditColumns_(detSheetRb);
            var detLastRow = detSheetRb.getLastRow();
            for (var di = detLastRow; di >= 2; di--) {
              var dRow = detSheetRb.getRange(di, 1).getValue();
              if (dRow && dRow.toString().trim() === payrollId) {
                markRowVoid_(detSheetRb, di, 'Rollback finalisasi gaji', detAudit);
              }
            }
          }
        } catch (rollbackErr) {
          logError_('finalizePayroll_rollback', rollbackErr);
        }

        throw new Error('Finalisasi gaji gagal dan telah di-rollback: ' + (writeErr.message || writeErr));
      }
    });
  } catch (e) {
    logError_('finalizePayroll', e);
    return respondError_(e);
  }
}

/**
 * Retrieves the list of Payroll Runs with optional filtering.
 * @param {object} filterPayload - Optional filter: { startDate, endDate, tipePayroll }
 * @returns {{ status: string, data: Array }}
 */
function getPayrollRunList(filterPayload) {
  try {
    return runPublicRead_(function() {
      var sheet = ensurePayrollRunSheet_();
      var lastRow = sheet.getLastRow();
      if (lastRow < 2) return { status: 'success', data: [] };

      var filter = normalizeServerListFilter_(filterPayload);
      var tipeFilter = '';
      if (filterPayload && filterPayload.tipePayroll) {
        tipeFilter = filterPayload.tipePayroll.toString().trim().toUpperCase();
      }

      var colCount = Math.max(sheet.getLastColumn(), 14);
      var data = sheet.getRange(2, 1, lastRow - 1, colCount).getValues();
      var auditLayout = ensureAuditColumns_(sheet);
      var results = [];

      for (var i = 0; i < data.length; i++) {
        var row = data[i];
        if (isRowVoid_(row, auditLayout)) continue;

        // Date filter on Tanggal Finalisasi (column B / index 1)
        if (!matchesServerDateFilter_(row[1], filter)) continue;

        // Tipe Payroll filter
        if (tipeFilter) {
          var rowTipe = row[4] ? row[4].toString().trim().toUpperCase() : '';
          if (rowTipe !== tipeFilter) continue;
        }

        results.push({
          payrollId: row[0] ? row[0].toString().trim() : '',
          tanggalFinalisasi: row[1] ? row[1].toString().trim() : '',
          periodeAwal: row[2] ? row[2].toString().trim() : '',
          periodeAkhir: row[3] ? row[3].toString().trim() : '',
          tipePayroll: row[4] ? row[4].toString().trim() : '',
          totalBruto: parseSheetNumber(row[5]),
          totalKasbon: parseSheetNumber(row[6]),
	          totalNetto: parseSheetNumber(row[7]),
	          sumberDana: row[8] ? row[8].toString().trim() : '',
	          status: row[9] ? row[9].toString().trim() : '',
	          scope: row[12] ? row[12].toString().trim() : '',
	          employeeName: row[13] ? row[13].toString().trim() : ''
	        });
      }

      // Sort by tanggalFinalisasi descending
      results.sort(function(a, b) {
        return compareSheetDatesDesc(a.tanggalFinalisasi, b.tanggalFinalisasi);
      });

      return { status: 'success', data: results };
    });
  } catch (e) {
    logError_('getPayrollRunList', e);
    return respondError_(e);
  }
}

/**
 * Void a Payroll Run with full cascade:
 * 1. Mark the PAYROLL_RUN record as VOID
 * 2. Mark all associated PAYROLL_DETAIL records as VOID
 * 3. Void the linked Arus Kas Keluar entry by Source ID (PAY-xxx)
 * 4. Void all linked Kasbon Bayar entries by their Kasbon Payment IDs (from PAYROLL_DETAIL col G)
 *
 * Wrapped in runWithScriptLock_ for atomicity.
 * @param {string} payrollId - PAY-xxx Payroll ID to void
 * @param {string} [reason] - Void reason (defaults to 'Dibatalkan')
 * @returns {{ status: string, message: string }}
 */
function voidPayrollRun(payrollId, reason) {
  try {
    return runWithScriptLock_(function() {
      if (!payrollId || !payrollId.toString().trim()) {
        throw new Error('Payroll ID wajib diisi.');
      }
      var pid = payrollId.toString().trim();
      var voidReason = reason ? reason.toString().trim() : 'Dibatalkan';

      // Step 1: Find the PAYROLL_RUN record and verify it's not already VOID
      var runSheet = ensurePayrollRunSheet_();
      var runLastRow = runSheet.getLastRow();
      if (runLastRow < 2) throw new Error("Payroll Run '" + pid + "' tidak ditemukan.");

      var runData = runSheet.getRange(2, 1, runLastRow - 1, 12).getValues();
      var runRowIndex = 0;
      for (var i = 0; i < runData.length; i++) {
        var rowId = runData[i][0] ? runData[i][0].toString().trim() : '';
        if (rowId === pid) {
          runRowIndex = i + 2; // 1-based sheet row (header is row 1)
          break;
        }
      }
      if (!runRowIndex) throw new Error("Payroll Run '" + pid + "' tidak ditemukan.");

      // Check if already VOID (Status is col J, index 9)
      var runStatus = runData[runRowIndex - 2][9] ? runData[runRowIndex - 2][9].toString().trim().toUpperCase() : '';
      if (runStatus === AUDIT_STATUS_VOID_) {
        throw new Error("Payroll Run '" + pid + "' sudah dibatalkan.");
      }

      // Step 2: Find all PAYROLL_DETAIL records and collect Kasbon Payment IDs
      var detailSheet = ensurePayrollDetailSheet_();
      var detLastRow = detailSheet.getLastRow();
      var kasbonPaymentIds = [];
      var detailRowIndexes = [];

      if (detLastRow >= 2) {
        var detColCount = Math.max(detailSheet.getLastColumn(), 8);
        var detData = detailSheet.getRange(2, 1, detLastRow - 1, detColCount).getValues();
        for (var d = 0; d < detData.length; d++) {
          var detPayrollId = detData[d][0] ? detData[d][0].toString().trim() : '';
          if (detPayrollId !== pid) continue;
          detailRowIndexes.push(d + 2); // 1-based sheet row

          // Col G (index 6) = Kasbon Payment ID
          var kasbonPmtId = detData[d][6] ? detData[d][6].toString().trim() : '';
          if (kasbonPmtId) {
            var pmtIds = kasbonPmtId.indexOf(',') >= 0 ? kasbonPmtId.split(',') : [kasbonPmtId];
            for (var pmi = 0; pmi < pmtIds.length; pmi++) {
              var singlePmt = pmtIds[pmi] ? pmtIds[pmi].toString().trim() : '';
              if (singlePmt) kasbonPaymentIds.push(singlePmt);
            }
          }
        }
      }

      // Step 3: Void linked Arus Kas entry by PAY-xxx Source ID
      voidDerivedArusKasBySourceId_(pid, voidReason);

      // Step 4: Void all linked Kasbon Bayar entries by their Kasbon Payment IDs
      for (var k = 0; k < kasbonPaymentIds.length; k++) {
        try {
          voidKasbonEntry_(kasbonPaymentIds[k], voidReason);
        } catch (ignore) {
          // Best-effort: kasbon entry may already be voided or not found
        }
      }

      // Step 5: Mark all PAYROLL_DETAIL records as VOID
      if (detailRowIndexes.length > 0) {
        var detAuditLayout = ensureAuditColumns_(detailSheet);
        for (var di = 0; di < detailRowIndexes.length; di++) {
          markRowVoid_(detailSheet, detailRowIndexes[di], voidReason, detAuditLayout);
        }
      }

      // Step 6: Mark the PAYROLL_RUN record as VOID (col J=Status, K=Void At, L=Void Reason)
      var tz = Session.getScriptTimeZone();
      var now = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss');
      runSheet.getRange(runRowIndex, 10).setValue(AUDIT_STATUS_VOID_);
      runSheet.getRange(runRowIndex, 11).setValue(now);
      runSheet.getRange(runRowIndex, 12).setValue(voidReason);

      SpreadsheetApp.flush();

      return {
        status: 'success',
        message: 'Payroll Run ' + pid + ' berhasil dibatalkan beserta semua entri terkait.'
      };
    });
  } catch (e) {
    logError_('voidPayrollRun', e);
    return respondError_(e);
  }
}

/**
 * Creates a Hutang Supplier record from a Pembelian BB transaction (DP or Tempo).
 * @param {string} tanggal - ISO date or date string
 * @param {string} supplier - Supplier name
 * @param {string} pembelianId - PB-xxx reference ID
 * @param {number} hutangAmount - Amount owed
 * @param {string} statusPembayaran - 'DP' or 'Tempo'
 * @param {string} namaBahan - Material name (for keterangan)
 * @returns {string} hutangId - The generated HS-xxx ID
 */
function createHutangSupplierFromPembelian_(tanggal, supplier, pembelianId, hutangAmount, statusPembayaran, namaBahan) {
  var hsSheet = ensureHutangSupplierSheet_();
  var hutangId = generateTransactionId_('HS');

  var keterangan = 'Hutang dari pembelian ' + (namaBahan || '') +
    (statusPembayaran === 'DP' ? ' (sisa DP)' : ' (tempo)') +
    ' · ref:' + pembelianId;

  var newRow = hsSheet.getLastRow() + 1;
  hsSheet.getRange(newRow, 1, 1, 13).setValues([[
    hutangId,           // A: ID
    tanggal,            // B: Tanggal
    supplier || '',     // C: Supplier
    pembelianId,        // D: Ref Pembelian ID
    hutangAmount,       // E: Total Hutang
    0,                  // F: Total Bayar
    hutangAmount,       // G: Sisa Hutang
    'BELUM LUNAS',      // H: Status
    '',                 // I: Due Date
    keterangan,         // J: Keterangan
    AUDIT_STATUS_ACTIVE_, // K: Status Audit
    '',                 // L: Void At
    ''                  // M: Void Reason
  ]]);

  return hutangId;
}



// ==========================================
// PEMBAYARAN SUPPLIER & HUTANG SUPPLIER LIST
// ==========================================

/**
 * Updates the Hutang Supplier balance after a payment.
 * Reduces Sisa Hutang and increases Total Bayar.
 * If Sisa Hutang reaches 0, sets Status to LUNAS.
 *
 * @param {string} hutangId - HS-xxx ID of the hutang record
 * @param {number} jumlahBayar - Amount paid
 */
function updateHutangSupplierBalance_(hutangId, jumlahBayar) {
  var hsSheet = ensureHutangSupplierSheet_();
  var lastRow = hsSheet.getLastRow();
  if (lastRow < 2) throw new Error('Data hutang tidak ditemukan.');

  var data = hsSheet.getRange(2, 1, lastRow - 1, 13).getValues();
  var targetRow = 0;
  for (var i = 0; i < data.length; i++) {
    if (data[i][0] && data[i][0].toString().trim() === hutangId) {
      targetRow = i + 2;
      break;
    }
  }
  if (!targetRow) throw new Error('Hutang ID ' + hutangId + ' tidak ditemukan.');

  var rowData = data[targetRow - 2];
  var currentTotalBayar = parseSheetNumber(rowData[5]);
  var currentSisaHutang = parseSheetNumber(rowData[6]);

  var newTotalBayar = currentTotalBayar + jumlahBayar;
  var newSisaHutang = currentSisaHutang - jumlahBayar;
  if (newSisaHutang < 0) newSisaHutang = 0;

  // Update Total Bayar (col F = 6)
  hsSheet.getRange(targetRow, 6).setValue(newTotalBayar);
  // Update Sisa Hutang (col G = 7)
  hsSheet.getRange(targetRow, 7).setValue(newSisaHutang);

  // If Sisa Hutang reaches 0, set Status = LUNAS
  if (newSisaHutang === 0) {
    hsSheet.getRange(targetRow, 8).setValue('LUNAS');
  }
}

/**
 * Pembayaran Supplier — record a payment against an existing Hutang Supplier.
 * Validates hutang exists and is payable, creates PEMBAYARAN_SUPPLIER record,
 * creates Arus Kas Keluar entry, and updates hutang balance.
 *
 * @param {object} payload - { tanggal, supplier, hutangId, jumlahBayar, sumberDana, keterangan }
 * @returns {{ status: string, id: string, message: string }}
 */
function addPembayaranSupplier(payload) {
  try {
    return runWithScriptLock_(function() {
      if (!payload) throw new Error('Data pembayaran kosong.');

      // Parse and validate tanggal
      var tanggalStr = payload.tanggal ? payload.tanggal.toString().trim() : '';
      var rowDate = parseSheetDate(tanggalStr) || parseSheetDate(tanggalStr + 'T00:00:00');
      if (!rowDate) throw new Error('Tanggal tidak valid.');
      var tanggalWrite = formatDateIso(rowDate);

      // Validate hutangId
      var hutangId = payload.hutangId ? payload.hutangId.toString().trim() : '';
      if (!hutangId) throw new Error('Hutang ID wajib diisi.');

      // Find and validate hutang record
      var hsSheet = ensureHutangSupplierSheet_();
      var lastRow = hsSheet.getLastRow();
      if (lastRow < 2) {
        throw new Error('Hutang sudah lunas atau dibatalkan, tidak dapat menerima pembayaran.');
      }

      var data = hsSheet.getRange(2, 1, lastRow - 1, 13).getValues();
      var hutangRow = null;
      for (var i = 0; i < data.length; i++) {
        if (data[i][0] && data[i][0].toString().trim() === hutangId) {
          hutangRow = data[i];
          break;
        }
      }

      if (!hutangRow) {
        throw new Error('Hutang sudah lunas atau dibatalkan, tidak dapat menerima pembayaran.');
      }

      // Check status: reject if LUNAS or VOID
      var hutangStatus = hutangRow[7] ? hutangRow[7].toString().trim().toUpperCase() : '';
      var hutangAudit = hutangRow[10] ? hutangRow[10].toString().trim().toUpperCase() : '';
      if (hutangStatus === 'LUNAS' || hutangAudit === AUDIT_STATUS_VOID_) {
        throw new Error('Hutang sudah lunas atau dibatalkan, tidak dapat menerima pembayaran.');
      }

      // Validate jumlahBayar
      var jumlahBayar = parseSheetNumber(payload.jumlahBayar);
      if (jumlahBayar <= 0) throw new Error('Jumlah bayar harus lebih dari 0.');

      // Check jumlahBayar does not exceed Sisa Hutang
      var sisaHutang = parseSheetNumber(hutangRow[6]);
      if (jumlahBayar > sisaHutang) {
        throw new Error('Jumlah bayar melebihi sisa hutang (Rp ' + Math.round(sisaHutang) + ').');
      }

      // Validate sumber dana
      var sumberDanaNorm = normalizeMetodePembayaranKas_(payload.sumberDana || '');
      if (!isValidMetodePembayaranKas_(sumberDanaNorm)) {
        throw new Error('Pilih sumber dana: Petty Cash atau Saldo Debit.');
      }
      var sumberDanaLabel = formatSumberDanaForSheet_(sumberDanaNorm);

      // Get supplier from hutang record (use hutang row supplier as canonical)
      var supplier = hutangRow[2] ? hutangRow[2].toString().trim() : '';
      if (!supplier && payload.supplier) {
        supplier = payload.supplier.toString().trim();
      }

      // Get Ref Pembelian ID from hutang record
      var refPembelianId = hutangRow[3] ? hutangRow[3].toString().trim() : '';

      // Validate keterangan
      var keterangan = payload.keterangan ? validateStringLength_(payload.keterangan.toString().trim(), 'Keterangan', STRING_LIMIT_KETERANGAN) : '';

      // Generate PS-xxx ID
      var pembayaranId = generateTransactionId_('PS');

      // Step 1: Create PEMBAYARAN_SUPPLIER record
      var psSheet = ensurePembayaranSupplierSheet_();
      var newRow = psSheet.getLastRow() + 1;
      psSheet.getRange(newRow, 1, 1, 11).setValues([[
        pembayaranId,         // A: ID
        tanggalWrite,         // B: Tanggal
        supplier,             // C: Supplier
        hutangId,             // D: Hutang ID
        refPembelianId,       // E: Ref Pembelian ID
        jumlahBayar,          // F: Jumlah Bayar
        sumberDanaLabel,      // G: Sumber Dana
        keterangan,           // H: Keterangan
        AUDIT_STATUS_ACTIVE_, // I: Status Audit
        '',                   // J: Void At
        ''                    // K: Void Reason
      ]]);

      // Step 2: Create Arus Kas Keluar with Source Type = PEMBAYARAN_SUPPLIER
      var arusKet = 'Pembayaran hutang supplier ' + supplier;
      if (keterangan) arusKet += ' - ' + keterangan;
      try {
        appendArusKasKeluarIntegrated_(
          tanggalWrite,
          sumberDanaNorm,
          jumlahBayar,
          arusKet,
          'Pembayaran Supplier',
          pembayaranId,
          SOURCE_TYPE_.PEMBAYARAN_SUPPLIER
        );
      } catch (arusErr) {
        // Rollback: delete PEMBAYARAN_SUPPLIER record
        try {
          psSheet.deleteRow(newRow);
        } catch (ignore) {}
        throw new Error('Gagal mencatat arus kas: ' + arusErr.message);
      }

      // Step 3: Update Hutang Supplier balance
      try {
        updateHutangSupplierBalance_(hutangId, jumlahBayar);
      } catch (balErr) {
        // Rollback: void the arus kas entry and delete pembayaran record
        try {
          voidDerivedArusKasBySourceId_(pembayaranId, 'Rollback pembayaran gagal');
        } catch (ignore) {}
        try {
          psSheet.deleteRow(newRow);
        } catch (ignore) {}
        throw new Error('Gagal memperbarui saldo hutang: ' + balErr.message);
      }

      SpreadsheetApp.flush();

      return {
        status: 'success',
        id: pembayaranId,
        message: 'Pembayaran supplier ' + supplier + ' sebesar Rp ' + Math.round(jumlahBayar) + ' berhasil dicatat.'
      };
    });
  } catch (e) {
    logError_('addPembayaranSupplier', e);
    return respondError_(e);
  }
}

/**
 * Get list of Hutang Supplier records with optional filtering.
 * Supports filters: supplier, status (BELUM LUNAS / LUNAS), date range.
 *
 * @param {object|string} filterPayload - { supplier, status, startDate, endDate, sortAsc }
 * @returns {{ status: string, data: Array }}
 */
function getHutangSupplierList(filterPayload) {
  try {
    return runPublicRead_(function() {
      var filter = normalizeServerListFilter_(filterPayload);
      var hsSheet = ensureHutangSupplierSheet_();
      var lastRow = hsSheet.getLastRow();
      if (lastRow < 2) return respondSuccess_([]);

      var data = hsSheet.getRange(2, 1, lastRow - 1, 13).getValues();
      var results = [];

      // Parse status filter from filterPayload
      var rawFilter = filterPayload;
      if (typeof rawFilter === 'string') {
        try { rawFilter = JSON.parse(rawFilter); } catch (e) { rawFilter = {}; }
      }
      rawFilter = rawFilter || {};
      var statusFilter = rawFilter.status ? rawFilter.status.toString().trim().toUpperCase() : 'ALL';

      for (var i = 0; i < data.length; i++) {
        var row = data[i];
        var id = row[0] ? row[0].toString().trim() : '';
        if (!id) continue;

        // Skip VOID entries
        var auditStatus = row[10] ? row[10].toString().trim().toUpperCase() : '';
        if (auditStatus === AUDIT_STATUS_VOID_) continue;

        // Filter by supplier
        var supplierVal = row[2] ? row[2].toString().trim() : '';
        if (filter.supplier !== 'ALL' && supplierVal !== filter.supplier) continue;

        // Filter by status (BELUM LUNAS / LUNAS)
        var status = row[7] ? row[7].toString().trim().toUpperCase() : '';
        if (statusFilter !== 'ALL' && status !== statusFilter) continue;

        // Filter by date
        if (!matchesServerDateFilter_(row[1], filter)) continue;

        results.push({
          id: id,
          tanggal: row[1] ? row[1].toString().trim() : '',
          supplier: supplierVal,
          refPembelianId: row[3] ? row[3].toString().trim() : '',
          totalHutang: parseSheetNumber(row[4]),
          totalBayar: parseSheetNumber(row[5]),
          sisaHutang: parseSheetNumber(row[6]),
          status: row[7] ? row[7].toString().trim() : '',
          dueDate: row[8] ? row[8].toString().trim() : '',
          keterangan: row[9] ? row[9].toString().trim() : ''
        });
      }

      // Sort by date
      results.sort(function(a, b) {
        var da = parseSheetDate(a.tanggal);
        var db = parseSheetDate(b.tanggal);
        if (!da && !db) return 0;
        if (!da) return 1;
        if (!db) return -1;
        return filter.sortAsc ? (da - db) : (db - da);
      });

      return respondSuccess_(results);
    });
  } catch (e) {
    logError_('getHutangSupplierList', e);
    return respondError_(e);
  }
}

/**
 * Get list of Pembayaran Supplier records with optional filtering.
 * Supports filters: supplier, date range.
 *
 * @param {object|string} filterPayload - { supplier, startDate, endDate, sortAsc }
 * @returns {{ status: string, data: Array }}
 */
function getPembayaranSupplierList(filterPayload) {
  try {
    return runPublicRead_(function() {
      var filter = normalizeServerListFilter_(filterPayload);
      var psSheet = ensurePembayaranSupplierSheet_();
      var lastRow = psSheet.getLastRow();
      if (lastRow < 2) return respondSuccess_([]);

      var data = psSheet.getRange(2, 1, lastRow - 1, 11).getValues();
      var results = [];

      for (var i = 0; i < data.length; i++) {
        var row = data[i];
        var id = row[0] ? row[0].toString().trim() : '';
        if (!id) continue;

        // Skip VOID entries
        var auditStatus = row[8] ? row[8].toString().trim().toUpperCase() : '';
        if (auditStatus === AUDIT_STATUS_VOID_) continue;

        // Filter by supplier
        var supplierVal = row[2] ? row[2].toString().trim() : '';
        if (filter.supplier !== 'ALL' && supplierVal !== filter.supplier) continue;

        // Filter by date
        if (!matchesServerDateFilter_(row[1], filter)) continue;

        results.push({
          id: id,
          tanggal: row[1] ? row[1].toString().trim() : '',
          supplier: supplierVal,
          hutangId: row[3] ? row[3].toString().trim() : '',
          refPembelianId: row[4] ? row[4].toString().trim() : '',
          jumlahBayar: parseSheetNumber(row[5]),
          sumberDana: row[6] ? row[6].toString().trim() : '',
          keterangan: row[7] ? row[7].toString().trim() : ''
        });
      }

      // Sort by date
      results.sort(function(a, b) {
        var da = parseSheetDate(a.tanggal);
        var db = parseSheetDate(b.tanggal);
        if (!da && !db) return 0;
        if (!da) return 1;
        if (!db) return -1;
        return filter.sortAsc ? (da - db) : (db - da);
      });

      return respondSuccess_(results);
    });
  } catch (e) {
    logError_('getPembayaranSupplierList', e);
    return respondError_(e);
  }
}

// ==========================================
// VOID LOGIC: HUTANG SUPPLIER & PEMBAYARAN SUPPLIER
// ==========================================

/**
 * Voids a Pembayaran Supplier entry and restores the associated Hutang Supplier balance.
 * - Marks PEMBAYARAN_SUPPLIER record as VOID (Status Audit, Void At, Void Reason)
 * - Restores Sisa Hutang: reduces Total Bayar and increases Sisa Hutang by voided payment amount
 * - If hutang was LUNAS, changes back to BELUM LUNAS
 * - Voids the associated Arus Kas entry (by PS-xxx Source ID)
 *
 * @param {string|number} idOrRowIndex - PS-xxx ID or row index of the payment to void
 * @param {string} reason - Reason for voiding
 * @returns {{ status: string, message: string }}
 */
function voidPembayaranSupplierEntry_(idOrRowIndex, reason) {
  var psSheet = ensurePembayaranSupplierSheet_();
  var lastRow = psSheet.getLastRow();
  if (lastRow < 2) throw new Error('Data pembayaran supplier tidak ditemukan.');

  // Find the payment row
  var targetRow = 0;
  var target = String(idOrRowIndex).trim();

  // Try as numeric row index first
  if (/^\d+$/.test(target)) {
    var numIdx = parseInt(target, 10);
    if (numIdx >= 2 && numIdx <= lastRow) targetRow = numIdx;
  }

  // Try by ID column (col A)
  if (!targetRow) {
    var data = psSheet.getRange(2, 1, lastRow - 1, 1).getValues();
    for (var i = 0; i < data.length; i++) {
      if (data[i][0] && data[i][0].toString().trim() === target) {
        targetRow = i + 2;
        break;
      }
    }
  }

  if (!targetRow) throw new Error('Data pembayaran supplier tidak ditemukan.');

  // Read the full row (11 columns)
  var rowData = psSheet.getRange(targetRow, 1, 1, 11).getValues()[0];

  // Check if already VOID
  var auditStatus = rowData[8] ? rowData[8].toString().trim().toUpperCase() : '';
  if (auditStatus === AUDIT_STATUS_VOID_) {
    throw new Error('Pembayaran supplier sudah dibatalkan sebelumnya.');
  }

  var pembayaranId = rowData[0] ? rowData[0].toString().trim() : '';
  var hutangId = rowData[3] ? rowData[3].toString().trim() : '';
  var jumlahBayar = parseSheetNumber(rowData[5]);

  // Step 1: Mark pembayaran as VOID
  var tz = Session.getScriptTimeZone();
  var now = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss');
  psSheet.getRange(targetRow, 9).setValue(AUDIT_STATUS_VOID_);   // I: Status Audit
  psSheet.getRange(targetRow, 10).setValue(now);                   // J: Void At
  psSheet.getRange(targetRow, 11).setValue(reason || 'Dibatalkan'); // K: Void Reason

  // Step 2: Restore Hutang Supplier balance
  if (hutangId && jumlahBayar > 0) {
    var hsSheet = ensureHutangSupplierSheet_();
    var hsLastRow = hsSheet.getLastRow();
    if (hsLastRow >= 2) {
      var hsData = hsSheet.getRange(2, 1, hsLastRow - 1, 13).getValues();
      for (var h = 0; h < hsData.length; h++) {
        if (hsData[h][0] && hsData[h][0].toString().trim() === hutangId) {
          var hutangRow = h + 2;
          var currentTotalBayar = parseSheetNumber(hsData[h][5]);
          var currentSisaHutang = parseSheetNumber(hsData[h][6]);
          var currentStatus = hsData[h][7] ? hsData[h][7].toString().trim().toUpperCase() : '';

          // Restore balance
          var newTotalBayar = currentTotalBayar - jumlahBayar;
          if (newTotalBayar < 0) newTotalBayar = 0;
          var newSisaHutang = currentSisaHutang + jumlahBayar;

          hsSheet.getRange(hutangRow, 6).setValue(newTotalBayar);   // F: Total Bayar
          hsSheet.getRange(hutangRow, 7).setValue(newSisaHutang);   // G: Sisa Hutang

          // If hutang was LUNAS, change back to BELUM LUNAS
          if (currentStatus === 'LUNAS') {
            hsSheet.getRange(hutangRow, 8).setValue('BELUM LUNAS');  // H: Status
          }
          break;
        }
      }
    }
  }

  // Step 3: Void the associated Arus Kas entry (by PS-xxx Source ID)
  if (pembayaranId) {
    voidDerivedArusKasBySourceId_(pembayaranId, reason || 'Batalkan pembayaran supplier');
  }

  SpreadsheetApp.flush();
  return {
    status: 'success',
    message: 'Pembayaran supplier berhasil dibatalkan. Sisa hutang dipulihkan.'
  };
}

/**
 * Voids a Hutang Supplier record associated with a Pembelian BB.
 * Only voids if no active (non-VOID) payments exist for that hutang.
 * If active payments exist, throws an error.
 *
 * @param {string} pembelianId - PB-xxx ID of the associated pembelian
 * @param {string} reason - Reason for voiding
 * @returns {{ status: string, message: string }}
 */
function voidHutangSupplierByPembelianId_(pembelianId, reason) {
  if (!pembelianId) throw new Error('Pembelian ID wajib diisi.');

  var hsSheet = ensureHutangSupplierSheet_();
  var hsLastRow = hsSheet.getLastRow();
  if (hsLastRow < 2) {
    return { status: 'success', message: 'Tidak ada hutang supplier terkait.' };
  }

  var hsData = hsSheet.getRange(2, 1, hsLastRow - 1, 13).getValues();
  var hutangRow = 0;
  var hutangId = '';

  // Find hutang record where Ref Pembelian ID = pembelianId and is not VOID
  for (var i = 0; i < hsData.length; i++) {
    var refPB = hsData[i][3] ? hsData[i][3].toString().trim() : '';
    var auditStatus = hsData[i][10] ? hsData[i][10].toString().trim().toUpperCase() : '';
    if (refPB === pembelianId && auditStatus !== AUDIT_STATUS_VOID_) {
      hutangRow = i + 2;
      hutangId = hsData[i][0] ? hsData[i][0].toString().trim() : '';
      break;
    }
  }

  if (!hutangRow) {
    return { status: 'success', message: 'Tidak ada hutang supplier terkait.' };
  }

  // Check if active payments exist for this hutang
  var psSheet = ensurePembayaranSupplierSheet_();
  var psLastRow = psSheet.getLastRow();
  if (psLastRow >= 2) {
    var psData = psSheet.getRange(2, 1, psLastRow - 1, 11).getValues();
    for (var j = 0; j < psData.length; j++) {
      var psHutangId = psData[j][3] ? psData[j][3].toString().trim() : '';
      var psAudit = psData[j][8] ? psData[j][8].toString().trim().toUpperCase() : '';
      if (psHutangId === hutangId && psAudit !== AUDIT_STATUS_VOID_) {
        throw new Error('Batalkan semua pembayaran supplier terlebih dahulu sebelum membatalkan pembelian.');
      }
    }
  }

  // No active payments — void the hutang record
  var tz = Session.getScriptTimeZone();
  var now = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss');
  hsSheet.getRange(hutangRow, 11).setValue(AUDIT_STATUS_VOID_);    // K: Status Audit
  hsSheet.getRange(hutangRow, 12).setValue(now);                     // L: Void At
  hsSheet.getRange(hutangRow, 13).setValue(reason || 'Dibatalkan');  // M: Void Reason

  return {
    status: 'success',
    message: 'Hutang supplier ' + hutangId + ' berhasil dibatalkan.'
  };
}

// ==========================================
// FITUR: PRODUCTION MATERIAL CONSUMPTION (BOM)
// ==========================================

/**
 * Reads BOM (Bill of Materials) data for a given SKU from the BOM master sheet.
 * Returns an array of materials required per unit of production.
 * Case-insensitive SKU matching. Returns empty array if sheet doesn't exist or no BOM found.
 *
 * @param {string} sku - The product SKU to look up
 * @returns {Array<{namaBahan: string, jumlahPerUnit: number, satuan: string}>}
 */
function getBomForSku_(sku) {
  if (!sku) return [];
  var skuNorm = sku.toString().trim().toLowerCase();
  if (!skuNorm) return [];

  var sheet = getSheetByNames(['BOM', 'BILL_OF_MATERIAL', 'Bill of Material', 'Bill Of Material']);
  if (!sheet) return [];

  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  var data = sheet.getDataRange().getValues();
  var results = [];

  // BOM sheet columns: SKU/Produk (A), Nama Bahan (B), Jumlah Per Unit (C), Satuan (D)
  for (var i = 1; i < data.length; i++) {
    var rowSku = data[i][0] ? data[i][0].toString().trim() : '';
    if (!rowSku) continue;
    if (rowSku.toLowerCase() !== skuNorm) continue;

    var namaBahan = data[i][1] ? data[i][1].toString().trim() : '';
    var jumlahPerUnit = parseSheetNumber(data[i][2]);
    var satuan = data[i][3] ? data[i][3].toString().trim() : '';

    // Requirement 6.1: BOM valid if nama bahan, jumlah per unit, and satuan all non-empty
    if (namaBahan && jumlahPerUnit > 0 && satuan) {
      results.push({
        namaBahan: namaBahan,
        jumlahPerUnit: jumlahPerUnit,
        satuan: satuan
      });
    }
  }

  return results;
}

/**
 * Validates whether current Stock Opname balances are sufficient for the required materials.
 * Takes an array of materials with TOTAL needed quantities (already multiplied by production qty).
 *
 * @param {Array<{nama: string, jumlah: number, satuan: string}>} materials - Materials needed (total quantities)
 * @returns {{ cukup: boolean, kekurangan: Array<{nama: string, kurang: number, dibutuhkan: number, tersedia: number}> }}
 */
function validateBahanCukup_(materials) {
  if (!materials || !materials.length) {
    return { cukup: true, kekurangan: [] };
  }

  var sheet = getStockOpnameSheet();
  if (!sheet) {
    // If no Stock Opname sheet, all materials are insufficient
    var allShort = [];
    for (var k = 0; k < materials.length; k++) {
      var mat = materials[k];
      var nama = mat.nama ? mat.nama.toString().trim() : '';
      var jumlah = parseSheetNumber(mat.jumlah);
      if (nama && jumlah > 0) {
        allShort.push({
          nama: nama,
          kurang: jumlah,
          dibutuhkan: jumlah,
          tersedia: 0
        });
      }
    }
    return { cukup: allShort.length === 0, kekurangan: allShort };
  }

  // Read all Stock Opname data into a lookup map (case-insensitive)
  var data = sheet.getDataRange().getValues();
  var stockMap = {};
  for (var i = 1; i < data.length; i++) {
    var prodName = data[i][0] ? data[i][0].toString().trim() : '';
    if (!prodName) continue;
    stockMap[prodName.toLowerCase()] = {
      nama: prodName,
      balance: parseSheetNumber(data[i][1])
    };
  }

  var kekurangan = [];
  for (var j = 0; j < materials.length; j++) {
    var m = materials[j];
    var namaBahan = m.nama ? m.nama.toString().trim() : '';
    if (!namaBahan) continue;

    var jumlahDibutuhkan = parseSheetNumber(m.jumlah);
    if (jumlahDibutuhkan <= 0) continue;

    var stockEntry = stockMap[namaBahan.toLowerCase()];
    var tersedia = stockEntry ? stockEntry.balance : 0;

    if (tersedia < jumlahDibutuhkan) {
      kekurangan.push({
        nama: namaBahan,
        kurang: jumlahDibutuhkan - tersedia,
        dibutuhkan: jumlahDibutuhkan,
        tersedia: tersedia
      });
    }
  }

  return {
    cukup: kekurangan.length === 0,
    kekurangan: kekurangan
  };
}

/**
 * Generates a unique Production Source ID with prefix PRD-.
 * @returns {string} e.g. "PRD-m1abc2d-3ef45"
 */
function buildProduksiSourceId_() {
  return generateTransactionId_('PRD');
}

/**
 * Creates N Jurnal Stock reduction entries for production material consumption.
 * All entries share the same PRD-xxx Source ID, Source Type = PRODUKSI,
 * Movement Reason = "Pemakaian Produksi", and updateOpname = true.
 * If any entry fails, rollback all previously written entries.
 *
 * @param {string} tanggal - Date string for the entries
 * @param {Array<{nama: string, jumlah: number, satuan: string}>} materials - Materials to deduct (total quantities)
 * @param {string} sourceId - Shared PRD-xxx Source ID
 */
function postPemakaianBahanProduksi_(tanggal, materials, sourceId) {
  if (!materials || !materials.length) return;

  var jsSheet = getJurnalStockSheet();
  if (!jsSheet) throw new Error("Sheet 'Jurnal Stock' tidak ditemukan.");

  var writtenRows = []; // Track rows written for rollback
  var opnameUpdates = []; // Track Stock Opname changes for rollback

  for (var i = 0; i < materials.length; i++) {
    var mat = materials[i];
    var nama = mat.nama ? mat.nama.toString().trim() : '';
    var jumlah = parseSheetNumber(mat.jumlah);
    var satuan = mat.satuan ? mat.satuan.toString().trim() : '';

    if (!nama || jumlah <= 0) continue;

    try {
      var result = appendJurnalStockEntry_(
        tanggal,
        nama,
        'Pengurangan',
        jumlah,
        satuan,
        true, // updateOpname
        sourceId,
        'Pemakaian Produksi',
        SOURCE_TYPE_.PRODUKSI
      );
      writtenRows.push(result.rowIndex);
      opnameUpdates.push({ nama: nama, jumlah: jumlah, satuan: satuan });
    } catch (entryErr) {
      // Rollback all previously written entries
      for (var r = writtenRows.length - 1; r >= 0; r--) {
        try {
          // Restore Stock Opname balance
          updateStockOpnameBalance_(opnameUpdates[r].nama, opnameUpdates[r].jumlah, opnameUpdates[r].satuan);
        } catch (ignore) {}
        try {
          // Delete the Jurnal Stock row
          jsSheet.deleteRow(writtenRows[r]);
          // Adjust remaining row indices after deletion
          for (var adj = 0; adj < r; adj++) {
            if (writtenRows[adj] > writtenRows[r]) {
              writtenRows[adj]--;
            }
          }
        } catch (ignore) {}
      }
      throw entryErr;
    }
  }
}

/**
 * Public entry point for recording production material consumption.
 * Validates stock availability, then creates N Jurnal Stock reduction entries.
 *
 * @param {object} payload - { tanggal, sku, jumlahProduksi, bahanDipakai: [{nama, jumlah, satuan}], keterangan }
 * @returns {{ status: string, id: string, message: string }}
 */
function addPemakaianBahanProduksi(payload) {
  try {
    return runWithScriptLock_(function() {
      payload = payload || {};

      var tanggal = payload.tanggal ? payload.tanggal.toString().trim() : '';
      if (!tanggal) throw new Error('Tanggal wajib diisi.');

      var sku = payload.sku ? payload.sku.toString().trim() : '';
      if (!sku) throw new Error('SKU/Produk wajib diisi.');

      var jumlahProduksi = parseSheetNumber(payload.jumlahProduksi);
      if (jumlahProduksi <= 0) throw new Error('Jumlah produksi harus lebih dari 0.');

      var bahanDipakai = payload.bahanDipakai;
      if (!bahanDipakai || !bahanDipakai.length) {
        throw new Error('Bahan yang dipakai wajib diisi (minimal 1 material).');
      }

      var keterangan = payload.keterangan ? validateStringLength_(payload.keterangan.toString().trim(), 'Keterangan', STRING_LIMIT_KETERANGAN) : '';

      // Normalize bahanDipakai array — payload contains total quantities (not per-unit)
      var materials = [];
      for (var i = 0; i < bahanDipakai.length; i++) {
        var item = bahanDipakai[i];
        var nama = item.nama ? item.nama.toString().trim() : '';
        var jumlah = parseSheetNumber(item.jumlah);
        var satuan = item.satuan ? item.satuan.toString().trim() : '';
        if (!nama) throw new Error('Nama bahan pada item ke-' + (i + 1) + ' wajib diisi.');
        if (jumlah <= 0) throw new Error('Jumlah bahan "' + nama + '" harus lebih dari 0.');
        materials.push({ nama: nama, jumlah: jumlah, satuan: satuan });
      }

      // Validate stock availability
      var validation = validateBahanCukup_(materials);
      if (!validation.cukup) {
        var shortItem = validation.kekurangan[0];
        throw new Error(
          'Stok ' + shortItem.nama + ' tidak cukup. Dibutuhkan ' + shortItem.dibutuhkan +
          ', tersedia ' + shortItem.tersedia + ' (kurang ' + shortItem.kurang + ').'
        );
      }

      // Generate shared PRD-xxx Source ID
      var sourceId = buildProduksiSourceId_();

      // Create N Jurnal Stock reduction entries with rollback on failure
      postPemakaianBahanProduksi_(tanggal, materials, sourceId);

      SpreadsheetApp.flush();

      return {
        status: 'success',
        id: sourceId,
        message: 'Pemakaian bahan produksi berhasil dicatat (' + materials.length + ' material).'
      };
    });
  } catch (e) {
    logError_('addPemakaianBahanProduksi', e);
    return respondError_(e);
  }
}

/**
 * Void all Jurnal Stock reduction entries for a production event (PRD-xxx Source ID)
 * and restore the corresponding Stock Opname balances.
 *
 * @param {string} sourceId - The PRD-xxx Source ID to void
 * @param {string} [reason] - Void reason (defaults to 'Dibatalkan')
 * @throws {Error} if no matching entries found
 */
function voidPemakaianBahanProduksi_(sourceId, reason) {
  if (!sourceId) throw new Error('Source ID wajib diisi untuk void pemakaian bahan produksi.');

  var sheet = getJurnalStockSheet();
  if (!sheet) throw new Error("Sheet 'Jurnal Stock' tidak ditemukan.");

  var layout = getJurnalStockExtendedLayout_(sheet);
  if (layout.sourceIdCol < 0) throw new Error('Kolom Source ID tidak ditemukan di Jurnal Stock.');

  var lastRow = sheet.getLastRow();
  if (lastRow < 2) throw new Error("Tidak ditemukan entri Jurnal Stock dengan Source ID '" + sourceId + "'.");

  var colCount = Math.max(sheet.getLastColumn(), 5);
  var data = sheet.getRange(1, 1, lastRow, colCount).getValues();

  // Collect all matching rows (not already voided)
  var matchingRows = [];
  for (var i = 1; i < data.length; i++) {
    var row = data[i];
    var rowSourceId = layout.sourceIdCol >= 0 && row[layout.sourceIdCol]
      ? row[layout.sourceIdCol].toString().trim()
      : '';
    if (rowSourceId !== sourceId) continue;
    if (isRowVoid_(row, layout)) continue;

    var nama = row[1] ? row[1].toString().trim() : '';
    var jumlah = parseSheetNumber(row[3]);
    var satuan = row[4] ? normalizeSatuanStock(row[4]) : '';
    var typeNorm = normalizeJurnalStockType(row[2]);

    matchingRows.push({
      rowIndex: i + 1, // 1-based sheet row
      nama: nama,
      jumlah: jumlah,
      satuan: satuan,
      type: typeNorm
    });
  }

  if (matchingRows.length === 0) {
    throw new Error("Tidak ditemukan entri Jurnal Stock aktif dengan Source ID '" + sourceId + "'.");
  }

  var voidReason = reason || 'Dibatalkan';

  // Void each matching row and restore Stock Opname balance
  for (var j = 0; j < matchingRows.length; j++) {
    var entry = matchingRows[j];

    // Mark the row as VOID
    markRowVoid_(sheet, entry.rowIndex, voidReason, layout);

    // Restore Stock Opname balance (Pengurangan entries: add back the quantity)
    if (entry.type === 'Pengurangan' && entry.jumlah > 0 && entry.nama) {
      try {
        updateStockOpnameBalance_(entry.nama, entry.jumlah, entry.satuan);
      } catch (ignore) {
        // Best-effort restoration — log but don't fail the void
      }
    }
  }
}
