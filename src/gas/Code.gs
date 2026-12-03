/**
 * ============================================================================
 * APLIKASI MONITORING SALDO ATM & CRM KANTOR
 * File: Code.gs (Backend Google Apps Script + Auto-Generate Database Sheets)
 * Bank Didukung: BNI, BSI, DANAMON, BTN, MEGA
 * ============================================================================
 */

var APP_CONFIG = {
  SHEETS: {
    USERS: 'Users',
    MASTER_ATM: 'Master_ATM',
    SALDO_LOG: 'Saldo_Perjam',
    PENGISIAN_DENOM: 'Pengisian_Denom',
    ACTIVITY_LOG: 'Log_Aktivitas'
  },
  BANKS: ['BNI', 'BSI', 'DANAMON', 'BTN', 'MEGA'],
  URGENT_THRESHOLD_PERCENT: 20,
  WARNING_THRESHOLD_PERCENT: 35
};

/**
 * Menu kustom di Google Spreadsheet saat file dibuka
 */
function onOpen() {
  try {
    SpreadsheetApp.getUi()
      .createMenu('Monitoring ATM & CRM')
      .addItem('Setup / Inisialisasi Database', 'menuSetupDatabase')
      .addItem('Cek Status Web App', 'menuInfoWebApp')
      .addToUi();
  } catch (e) {
    // Abaikan jika dijalankan di luar konteks UI Spreadsheet
  }
}

function menuSetupDatabase() {
  var result = ensureDatabaseSetup_(true);
  SpreadsheetApp.getUi().alert(
    'Database Siap!\n\n' +
    'Sheet yang diverifikasi:\n- ' + APP_CONFIG.SHEETS.USERS +
    '\n- ' + APP_CONFIG.SHEETS.MASTER_ATM +
    '\n- ' + APP_CONFIG.SHEETS.SALDO_LOG +
    '\n- ' + APP_CONFIG.SHEETS.PENGISIAN_DENOM +
    '\n- ' + APP_CONFIG.SHEETS.ACTIVITY_LOG +
    '\n\nStatus: ' + result.message
  );
}

function menuInfoWebApp() {
  var url = ScriptApp.getService().getUrl();
  SpreadsheetApp.getUi().alert(
    url
      ? 'Web App URL aktif:\n' + url
      : 'Web App belum di-deploy. Klik Deploy > New deployment > Web app.'
  );
}

/**
 * Entry point HTML Service
 */
function doGet(e) {
  ensureDatabaseSetup_(false);
  var template = HtmlService.createTemplateFromFile('Index');
  return template
    .evaluate()
    .setTitle('Monitoring Saldo ATM & CRM Kantor')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * Helper include jika diperlukan pemisahan HTML partial di masa depan
 */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

/* ============================================================================
 * 1. AUTO-GENERATE DATABASE DI GOOGLE SPREADSHEET
 * ============================================================================ */

function getSpreadsheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) {
    throw new Error(
      'Script harus terikat (container-bound) di dalam Google Spreadsheet. ' +
      'Buka Spreadsheet Anda lalu pilih Extensions > Apps Script.'
    );
  }
  return ss;
}

function hashPassword_(plain) {
  var bytes = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    String(plain || ''),
    Utilities.Charset.UTF_8
  );
  return bytes
    .map(function (b) {
      var v = (b < 0 ? b + 256 : b).toString(16);
      return v.length === 1 ? '0' + v : v;
    })
    .join('');
}

function ensureDatabaseSetup_(forceFormat) {
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var ss = getSpreadsheet_();
    var tz = ss.getSpreadsheetTimeZone() || 'Asia/Jakarta';
    var nowStr = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss');
    var todayStr = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');

    // 1. Sheet Users
    var userSheet = ss.getSheetByName(APP_CONFIG.SHEETS.USERS);
    if (!userSheet) {
      userSheet = ss.insertSheet(APP_CONFIG.SHEETS.USERS);
      var userHeaders = [[
        'ID_User', 'Username', 'Password_Hash', 'Nama_Lengkap',
        'Role', 'Akses_Bank', 'Status', 'Dibuat_Pada', 'Diperbarui_Pada'
      ]];
      userSheet.getRange(1, 1, 1, 9).setValues(userHeaders);
      formatHeaderRow_(userSheet, 9);
      userSheet.getRange('A:I').setNumberFormat('@');

      var defaultUsers = [
        ['USR-001', 'admin', hashPassword_('admin123'), 'Administrator Kantor', 'Admin', 'SEMUA', 'Aktif', nowStr, nowStr],
        ['USR-002', 'supervisor', hashPassword_('spv123'), 'Supervisor Kas ATM', 'Supervisor', 'SEMUA', 'Aktif', nowStr, nowStr],
        ['USR-003', 'operator', hashPassword_('op123'), 'Petugas Monitoring', 'Operator', 'BNI,BSI,DANAMON,BTN,MEGA', 'Aktif', nowStr, nowStr]
      ];
      userSheet.getRange(2, 1, defaultUsers.length, 9).setValues(defaultUsers);
    }

    // 2. Sheet Master_ATM
    var masterSheet = ss.getSheetByName(APP_CONFIG.SHEETS.MASTER_ATM);
    if (!masterSheet) {
      masterSheet = ss.insertSheet(APP_CONFIG.SHEETS.MASTER_ATM);
      var masterHeaders = [[
        'ID_ATM', 'Bank', 'Tipe_Mesin', 'Lokasi',
        'Kapasitas_Max', 'Batas_Urgent_Persen', 'Status_Mesin', 'Keterangan', 'Diperbarui_Pada'
      ]];
      masterSheet.getRange(1, 1, 1, 9).setValues(masterHeaders);
      formatHeaderRow_(masterSheet, 9);

      var defaultAtms = [
        ['BNI-ATM-001', 'BNI', 'ATM', 'Lobby Utama Kantor Pusat', 800000000, 20, 'Aktif', 'Unit utama lantai 1', nowStr],
        ['BNI-CRM-002', 'BNI', 'CRM', 'Drive Thru Barat', 1200000000, 20, 'Aktif', 'Setor tarik tunai', nowStr],
        ['BSI-ATM-001', 'BSI', 'ATM', 'Area Pelayanan Syariah', 800000000, 20, 'Aktif', 'Pecahan 50rb & 100rb', nowStr],
        ['BSI-CRM-002', 'BSI', 'CRM', 'Gedung Annex Timur', 1000000000, 20, 'Aktif', 'Setor tarik tunai', nowStr],
        ['DMN-ATM-001', 'DANAMON', 'ATM', 'Kantin & Plaza Selatan', 600000000, 20, 'Aktif', 'Area publik karyawan', nowStr],
        ['DMN-CRM-002', 'DANAMON', 'CRM', 'Cabang Pembantu Utara', 1000000000, 20, 'Aktif', 'CRM prioritas', nowStr],
        ['BTN-ATM-001', 'BTN', 'ATM', 'Loket Kredit KPR', 700000000, 20, 'Aktif', 'Pecahan 100rb', nowStr],
        ['BTN-CRM-002', 'BTN', 'CRM', 'Gerbang Utama Timur', 1000000000, 20, 'Aktif', 'CRM 24 jam', nowStr],
        ['MGA-ATM-001', 'MEGA', 'ATM', 'Lobby Tower B', 600000000, 20, 'Aktif', 'Area perkantoran', nowStr],
        ['MGA-CRM-002', 'MEGA', 'CRM', 'Galeri ATM Sentral', 1000000000, 20, 'Aktif', 'CRM utama', nowStr]
      ];
      masterSheet.getRange(2, 1, defaultAtms.length, 9).setValues(defaultAtms);
      masterSheet.getRange('E2:E').setNumberFormat('#,##0');
      masterSheet.getRange('F2:F').setNumberFormat('0');
    }

    // 3. Sheet Saldo_Perjam
    var saldoSheet = ss.getSheetByName(APP_CONFIG.SHEETS.SALDO_LOG);
    if (!saldoSheet) {
      saldoSheet = ss.insertSheet(APP_CONFIG.SHEETS.SALDO_LOG);
      var saldoHeaders = [[
        'ID_Log', 'Tanggal', 'Jam', 'ID_ATM', 'Bank', 'Tipe_Mesin', 'Lokasi',
        'Kapasitas_Max', 'Saldo_Sebelumnya', 'Saldo_Sekarang', 'Penurunan_Saldo',
        'Persen_Saldo', 'Status_Saldo', 'Status_Penurunan', 'Sumber_Input',
        'Diinput_Oleh', 'Waktu_Input'
      ]];
      saldoSheet.getRange(1, 1, 1, 17).setValues(saldoHeaders);
      formatHeaderRow_(saldoSheet, 17);
      saldoSheet.getRange('B:C').setNumberFormat('@');

      var seedSaldo = buildInitialSaldoSeed_(todayStr, nowStr);
      if (seedSaldo.length > 0) {
        saldoSheet.getRange(2, 1, seedSaldo.length, 17).setValues(seedSaldo);
      }
      saldoSheet.getRange('H2:K').setNumberFormat('#,##0');
      saldoSheet.getRange('L2:L').setNumberFormat('0.00');
    }

    // 4. Sheet Pengisian_Denom (20.000, 50.000, 100.000)
    var pengisianSheet = ss.getSheetByName(APP_CONFIG.SHEETS.PENGISIAN_DENOM);
    if (!pengisianSheet) {
      pengisianSheet = ss.insertSheet(APP_CONFIG.SHEETS.PENGISIAN_DENOM);
      var pengisianHeaders = [[
        'ID_Pengisian', 'Tanggal', 'Jam', 'ID_ATM', 'Bank', 'Tipe_Mesin', 'Lokasi',
        'Lembar_20000', 'Lembar_50000', 'Lembar_100000', 'Total_Nominal',
        'Keterangan', 'Diinput_Oleh', 'Waktu_Input'
      ]];
      pengisianSheet.getRange(1, 1, 1, 14).setValues(pengisianHeaders);
      formatHeaderRow_(pengisianSheet, 14);
      pengisianSheet.getRange('B:C').setNumberFormat('@');

      var seedPengisian = buildInitialPengisianSeed_(todayStr, nowStr);
      if (seedPengisian.length > 0) {
        pengisianSheet.getRange(2, 1, seedPengisian.length, 14).setValues(seedPengisian);
      }
      pengisianSheet.getRange('H2:J').setNumberFormat('#,##0');
      pengisianSheet.getRange('K2:K').setNumberFormat('#,##0');
    }

    // 5. Sheet Log_Aktivitas
    var actSheet = ss.getSheetByName(APP_CONFIG.SHEETS.ACTIVITY_LOG);
    if (!actSheet) {
      actSheet = ss.insertSheet(APP_CONFIG.SHEETS.ACTIVITY_LOG);
      actSheet.getRange(1, 1, 1, 4).setValues([['Waktu', 'Username', 'Aksi', 'Detail']]);
      formatHeaderRow_(actSheet, 4);
      actSheet.appendRow([nowStr, 'SYSTEM', 'INIT_DB', 'Database spreadsheet otomatis dibuat']);
    }

    // Hapus Sheet1 bawaan kosong jika semua sheet database sudah dibuat
    var defaultSheet1 = ss.getSheetByName('Sheet1');
    if (defaultSheet1 && ss.getSheets().length > 1 && defaultSheet1.getLastRow() === 0) {
      ss.deleteSheet(defaultSheet1);
    }

    if (forceFormat) {
      [userSheet, masterSheet, saldoSheet, pengisianSheet, actSheet].forEach(function (sh) {
        sh.autoResizeColumns(1, sh.getLastColumn());
      });
    }

    return { success: true, message: 'Database siap digunakan.' };
  } finally {
    lock.releaseLock();
  }
}

function formatHeaderRow_(sheet, colCount) {
  var range = sheet.getRange(1, 1, 1, colCount);
  range.setBackground('#0F172A');
  range.setFontColor('#FFFFFF');
  range.setFontWeight('bold');
  range.setVerticalAlignment('middle');
  sheet.setFrozenRows(1);
  sheet.setRowHeight(1, 30);
}

function shiftDateStr_(baseDateStr, offsetDays, tz) {
  var parts = String(baseDateStr || '').split('-');
  var d = parts.length === 3
    ? new Date(Number(parts[0]), Number(parts[1]) - 1, Number(parts[2]), 12, 0, 0)
    : new Date();
  d.setDate(d.getDate() + offsetDays);
  return Utilities.formatDate(d, tz || 'Asia/Jakarta', 'yyyy-MM-dd');
}

function buildInitialSaldoSeed_(todayStr, nowStr) {
  var tz = getSpreadsheet_().getSpreadsheetTimeZone() || 'Asia/Jakarta';
  var yesterdayStr = shiftDateStr_(todayStr, -1, tz);
  var twoDaysAgoStr = shiftDateStr_(todayStr, -2, tz);
  var rows = [];

  var dailyConfigs = [
    {
      date: twoDaysAgoStr,
      samples: [
        ['BNI-ATM-001', 'BNI', 'ATM', 'Lobby Utama Kantor Pusat', 800000000, [540000000, 485000000, 430000000]],
        ['BNI-CRM-002', 'BNI', 'CRM', 'Drive Thru Barat', 1200000000, [980000000, 920000000, 865000000]],
        ['BSI-ATM-001', 'BSI', 'ATM', 'Area Pelayanan Syariah', 800000000, [460000000, 410000000, 355000000]],
        ['BSI-CRM-002', 'BSI', 'CRM', 'Gedung Annex Timur', 1000000000, [780000000, 725000000, 690000000]],
        ['DMN-ATM-001', 'DANAMON', 'ATM', 'Kantin & Plaza Selatan', 600000000, [190000000, 145000000, 105000000]],
        ['DMN-CRM-002', 'DANAMON', 'CRM', 'Cabang Pembantu Utara', 1000000000, [520000000, 470000000, 415000000]],
        ['BTN-ATM-001', 'BTN', 'ATM', 'Loket Kredit KPR', 700000000, [560000000, 560000000, 560000000]],
        ['BTN-CRM-002', 'BTN', 'CRM', 'Gerbang Utama Timur', 1000000000, [720000000, 675000000, 635000000]],
        ['MGA-ATM-001', 'MEGA', 'ATM', 'Lobby Tower B', 600000000, [390000000, 340000000, 295000000]],
        ['MGA-CRM-002', 'MEGA', 'CRM', 'Galeri ATM Sentral', 1000000000, [850000000, 800000000, 760000000]]
      ]
    },
    {
      date: yesterdayStr,
      samples: [
        ['BNI-ATM-001', 'BNI', 'ATM', 'Lobby Utama Kantor Pusat', 800000000, [415000000, 365000000, 325000000]],
        ['BNI-CRM-002', 'BNI', 'CRM', 'Drive Thru Barat', 1200000000, [840000000, 790000000, 750000000]],
        ['BSI-ATM-001', 'BSI', 'ATM', 'Area Pelayanan Syariah', 800000000, [340000000, 295000000, 240000000]],
        ['BSI-CRM-002', 'BSI', 'CRM', 'Gedung Annex Timur', 1000000000, [675000000, 650000000, 650000000]],
        ['DMN-ATM-001', 'DANAMON', 'ATM', 'Kantin & Plaza Selatan', 600000000, [490000000, 430000000, 385000000]],
        ['DMN-CRM-002', 'DANAMON', 'CRM', 'Cabang Pembantu Utara', 1000000000, [395000000, 315000000, 230000000]],
        ['BTN-ATM-001', 'BTN', 'ATM', 'Loket Kredit KPR', 700000000, [540000000, 515000000, 495000000]],
        ['BTN-CRM-002', 'BTN', 'CRM', 'Gerbang Utama Timur', 1000000000, [610000000, 185000000, 165000000]],
        ['MGA-ATM-001', 'MEGA', 'ATM', 'Lobby Tower B', 600000000, [280000000, 230000000, 185000000]],
        ['MGA-CRM-002', 'MEGA', 'CRM', 'Galeri ATM Sentral', 1000000000, [745000000, 745000000, 745000000]]
      ]
    },
    {
      date: todayStr,
      samples: [
        ['BNI-ATM-001', 'BNI', 'ATM', 'Lobby Utama Kantor Pusat', 800000000, [310000000, 240000000, 145000000]],
        ['BNI-CRM-002', 'BNI', 'CRM', 'Drive Thru Barat', 1200000000, [820000000, 760000000, 710000000]],
        ['BSI-ATM-001', 'BSI', 'ATM', 'Area Pelayanan Syariah', 800000000, [220000000, 150000000, 120000000]],
        ['BSI-CRM-002', 'BSI', 'CRM', 'Gedung Annex Timur', 1000000000, [640000000, 640000000, 640000000]],
        ['DMN-ATM-001', 'DANAMON', 'ATM', 'Kantin & Plaza Selatan', 600000000, [340000000, 290000000, 255000000]],
        ['DMN-CRM-002', 'DANAMON', 'CRM', 'Cabang Pembantu Utara', 1000000000, [210000000, 190000000, 175000000]],
        ['BTN-ATM-001', 'BTN', 'ATM', 'Loket Kredit KPR', 700000000, [480000000, 480000000, 480000000]],
        ['BTN-CRM-002', 'BTN', 'CRM', 'Gerbang Utama Timur', 1000000000, [580000000, 520000000, 470000000]],
        ['MGA-ATM-001', 'MEGA', 'ATM', 'Lobby Tower B', 600000000, [160000000, 125000000, 95000000]],
        ['MGA-CRM-002', 'MEGA', 'CRM', 'Galeri ATM Sentral', 1000000000, [710000000, 665000000, 620000000]]
      ]
    }
  ];

  var hours = ['08:00', '09:00', '10:00'];
  var seq = 1;
  var prevCloseMap = {};

  for (var d = 0; d < dailyConfigs.length; d++) {
    var cfg = dailyConfigs[d];
    for (var h = 0; h < hours.length; h++) {
      for (var i = 0; i < cfg.samples.length; i++) {
        var s = cfg.samples[i];
        var cap = s[4];
        var cur = s[5][h];
        var prev = (h === 0) ? (prevCloseMap[s[0]] !== undefined ? prevCloseMap[s[0]] : cur) : s[5][h - 1];
        var drop = (h === 0 && d === 0) ? 0 : (prev - cur);
        var pct = Number(((cur / cap) * 100).toFixed(2));
        var statusSaldo = pct < 20 ? 'URGENT' : (pct < 35 ? 'PERINGATAN' : 'AMAN');
        var statusDrop = (h === 0 && d === 0)
          ? 'Data Awal'
          : (drop > 0 ? 'Ada Penurunan' : (drop === 0 ? 'Tidak Ada Penurunan Saldo' : 'Pengisian / Naik'));

        rows.push([
          'LOG-' + String(seq++).padStart(4, '0'),
          cfg.date,
          hours[h],
          s[0],
          s[1],
          s[2],
          s[3],
          cap,
          prev,
          cur,
          drop,
          pct,
          statusSaldo,
          statusDrop,
          'Seed Sistem',
          'admin',
          nowStr
        ]);
        if (h === hours.length - 1) prevCloseMap[s[0]] = cur;
      }
    }
  }
  return rows;
}

function buildInitialPengisianSeed_(todayStr, nowStr) {
  var tz = getSpreadsheet_().getSpreadsheetTimeZone() || 'Asia/Jakarta';
  var yesterdayStr = shiftDateStr_(todayStr, -1, tz);
  var twoDaysAgoStr = shiftDateStr_(todayStr, -2, tz);
  var items = [
    ['FIL-0001', twoDaysAgoStr, '07:30', 'BNI-ATM-001', 'BNI', 'ATM', 'Lobby Utama Kantor Pusat', 400, 1800, 2200, 'Pengisian pagi H-2'],
    ['FIL-0002', twoDaysAgoStr, '11:00', 'DMN-ATM-001', 'DANAMON', 'ATM', 'Kantin & Plaza Selatan', 500, 2000, 2800, 'Top-up urgent H-2'],
    ['FIL-0003', yesterdayStr, '07:40', 'BNI-CRM-002', 'BNI', 'CRM', 'Drive Thru Barat', 600, 2200, 3000, 'Replenish harian kemarin'],
    ['FIL-0004', yesterdayStr, '08:00', 'BSI-ATM-001', 'BSI', 'ATM', 'Area Pelayanan Syariah', 0, 2000, 2400, 'Pengisian pecahan 50k/100k'],
    ['FIL-0005', yesterdayStr, '11:15', 'BTN-CRM-002', 'BTN', 'CRM', 'Gerbang Utama Timur', 300, 1600, 3200, 'Pengisian darurat urgent H-1'],
    ['FIL-0006', todayStr, '07:30', 'BNI-CRM-002', 'BNI', 'CRM', 'Drive Thru Barat', 500, 2000, 3500, 'Pengisian pagi kaset 1-3'],
    ['FIL-0007', todayStr, '07:45', 'BSI-CRM-002', 'BSI', 'CRM', 'Gedung Annex Timur', 0, 2400, 2800, 'Pengisian awal operasional'],
    ['FIL-0008', todayStr, '08:15', 'DMN-ATM-001', 'DANAMON', 'ATM', 'Kantin & Plaza Selatan', 500, 1600, 1500, 'Replenish rutin pagi'],
    ['FIL-0009', todayStr, '08:30', 'BTN-CRM-002', 'BTN', 'CRM', 'Gerbang Utama Timur', 250, 1500, 3000, 'Pengisian kas terjadwal'],
    ['FIL-0010', todayStr, '09:10', 'MGA-CRM-002', 'MEGA', 'CRM', 'Galeri ATM Sentral', 400, 1800, 2600, 'Top-up kaset CRM sentral']
  ];
  return items.map(function (it) {
    var total = (it[7] * 20000) + (it[8] * 50000) + (it[9] * 100000);
    return [it[0], it[1], it[2], it[3], it[4], it[5], it[6], it[7], it[8], it[9], total, it[10], 'admin', nowStr];
  });
}

/* ============================================================================
 * 2. UTILITAS FORMAT & KONVERSI DATA (AMAN UNTUK google.script.run)
 * ============================================================================ */

function fmtDate_(val, tz) {
  if (!val) return '';
  if (Object.prototype.toString.call(val) === '[object Date]') {
    return Utilities.formatDate(val, tz, 'yyyy-MM-dd');
  }
  return String(val).trim();
}

function fmtTime_(val, tz) {
  if (!val) return '';
  if (Object.prototype.toString.call(val) === '[object Date]') {
    return Utilities.formatDate(val, tz, 'HH:mm');
  }
  var str = String(val).trim();
  // Normalisasi format "9:00" -> "09:00" atau "09:00:00" -> "09:00"
  var match = str.match(/^(\d{1,2})[:.](\d{2})/);
  if (match) {
    return ('0' + match[1]).slice(-2) + ':' + match[2];
  }
  return str;
}

function fmtDateTime_(val, tz) {
  if (!val) return '';
  if (Object.prototype.toString.call(val) === '[object Date]') {
    return Utilities.formatDate(val, tz, 'yyyy-MM-dd HH:mm:ss');
  }
  return String(val).trim();
}

function toNumber_(val) {
  if (typeof val === 'number') return isNaN(val) ? 0 : val;
  if (!val) return 0;
  var cleaned = String(val).replace(/[^0-9.-]/g, '');
  var num = parseFloat(cleaned);
  return isNaN(num) ? 0 : num;
}

function logActivity_(username, aksi, detail) {
  try {
    var ss = getSpreadsheet_();
    var tz = ss.getSpreadsheetTimeZone() || 'Asia/Jakarta';
    var sh = ss.getSheetByName(APP_CONFIG.SHEETS.ACTIVITY_LOG);
    if (sh) {
      sh.appendRow([
        Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss'),
        username || 'SYSTEM',
        aksi,
        detail
      ]);
    }
  } catch (e) {
    // Non-blocking
  }
}

function verifyActor_(username) {
  if (!username) throw new Error('Sesi tidak valid. Silakan login kembali.');
  var ss = getSpreadsheet_();
  var sh = ss.getSheetByName(APP_CONFIG.SHEETS.USERS);
  var data = sh.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][1]).toLowerCase() === String(username).toLowerCase()) {
      if (String(data[i][6]) !== 'Aktif') {
        throw new Error('Akun Anda berstatus Nonaktif.');
      }
      return {
        id: String(data[i][0]),
        username: String(data[i][1]),
        namaLengkap: String(data[i][3]),
        role: String(data[i][4]),
        aksesBank: String(data[i][5]),
        status: String(data[i][6])
      };
    }
  }
  throw new Error('User tidak ditemukan di database.');
}

function getAllowedBanks_(actor) {
  if (!actor || !actor.aksesBank || actor.aksesBank.toUpperCase() === 'SEMUA') {
    return APP_CONFIG.BANKS.slice();
  }
  return actor.aksesBank.split(',').map(function (b) { return b.trim().toUpperCase(); });
}

/* ============================================================================
 * 3. AUTENTIKASI LOGIN
 * ============================================================================ */

function loginUser(username, password) {
  ensureDatabaseSetup_(false);
  var uname = String(username || '').trim();
  var pass = String(password || '');
  if (!uname || !pass) {
    return { success: false, message: 'Username dan password wajib diisi.' };
  }

  var ss = getSpreadsheet_();
  var sh = ss.getSheetByName(APP_CONFIG.SHEETS.USERS);
  var rows = sh.getDataRange().getValues();
  var hashed = hashPassword_(pass);

  for (var i = 1; i < rows.length; i++) {
    var rowUser = String(rows[i][1]).trim();
    var rowHash = String(rows[i][2]).trim();
    var rowStatus = String(rows[i][6]).trim();

    if (rowUser.toLowerCase() === uname.toLowerCase()) {
      if (rowStatus !== 'Aktif') {
        return { success: false, message: 'Akun Anda sedang dinonaktifkan oleh Admin.' };
      }
      if (rowHash === hashed || rowHash === pass) {
        var userObj = {
          id: String(rows[i][0]),
          username: rowUser,
          namaLengkap: String(rows[i][3]),
          role: String(rows[i][4]),
          aksesBank: String(rows[i][5]),
          status: rowStatus
        };
        logActivity_(rowUser, 'LOGIN', 'Berhasil login sebagai ' + userObj.role);
        return { success: true, user: userObj };
      } else {
        return { success: false, message: 'Password salah. Periksa kembali password Anda.' };
      }
    }
  }
  return { success: false, message: 'Username tidak terdaftar.' };
}

/* ============================================================================
 * 4. DASHBOARD INTERAKTIF & ANALITIK SALDO PER BANK / PER JAM
 * ============================================================================ */

function getDashboardData(actorUsername, filterDate) {
  ensureDatabaseSetup_(false);
  var actor = verifyActor_(actorUsername);
  var allowedBanks = getAllowedBanks_(actor);

  var ss = getSpreadsheet_();
  var tz = ss.getSpreadsheetTimeZone() || 'Asia/Jakarta';
  var targetDate = filterDate || Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');

  var masterList = readMasterAtmsInternal_().filter(function (m) {
    return allowedBanks.indexOf(m.bank) !== -1 && m.statusMesin === 'Aktif';
  });

  var allLogs = readSaldoLogsInternal_().filter(function (l) {
    return allowedBanks.indexOf(l.bank) !== -1;
  });

  // Ambil log pada tanggal terpilih (atau tanggal terbaru jika filterDate kosong/tidak ada data)
  var logsOnDate = allLogs.filter(function (l) { return l.tanggal === targetDate; });
  if (logsOnDate.length === 0 && !filterDate && allLogs.length > 0) {
    // Fallback ke tanggal log terakhir yang tersedia
    var dates = allLogs.map(function (l) { return l.tanggal; }).sort();
    targetDate = dates[dates.length - 1];
    logsOnDate = allLogs.filter(function (l) { return l.tanggal === targetDate; });
  }

  // Sortir log berdasarkan tanggal & jam menaik
  logsOnDate.sort(function (a, b) {
    return (a.tanggal + ' ' + a.jam).localeCompare(b.tanggal + ' ' + b.jam);
  });

  // Snapshot kondisi terakhir tiap mesin pada tanggal tersebut
  var latestByAtm = {};
  logsOnDate.forEach(function (l) {
    latestByAtm[l.idAtm] = l;
  });

  var latestSnapshots = Object.keys(latestByAtm).map(function (k) { return latestByAtm[k]; });
  var totalSaldo = 0;
  var totalKapasitas = 0;
  var urgentUnits = [];
  var noDropUnits = [];
  var dropUnitsCount = 0;
  var totalPenurunanTerakhir = 0;

  // Agregasi per bank
  var bankSummaryMap = {};
  APP_CONFIG.BANKS.forEach(function (bank) {
    if (allowedBanks.indexOf(bank) !== -1) {
      bankSummaryMap[bank] = {
        bank: bank,
        totalSaldo: 0,
        totalKapasitas: 0,
        persenRata: 0,
        jumlahUnit: 0,
        jumlahUrgent: 0,
        jumlahNoDrop: 0,
        penurunanTerakhir: 0
      };
    }
  });

  latestSnapshots.forEach(function (item) {
    totalSaldo += item.saldoSekarang;
    totalKapasitas += item.kapasitasMax;
    if (item.penurunanSaldo > 0) {
      dropUnitsCount++;
      totalPenurunanTerakhir += item.penurunanSaldo;
    }
    if (item.persenSaldo < APP_CONFIG.URGENT_THRESHOLD_PERCENT) {
      urgentUnits.push(item);
    }
    if (item.statusPenurunan === 'Tidak Ada Penurunan Saldo') {
      noDropUnits.push(item);
    }
    if (bankSummaryMap[item.bank]) {
      var b = bankSummaryMap[item.bank];
      b.totalSaldo += item.saldoSekarang;
      b.totalKapasitas += item.kapasitasMax;
      b.jumlahUnit += 1;
      if (item.persenSaldo < APP_CONFIG.URGENT_THRESHOLD_PERCENT) b.jumlahUrgent += 1;
      if (item.statusPenurunan === 'Tidak Ada Penurunan Saldo') b.jumlahNoDrop += 1;
      if (item.penurunanSaldo > 0) b.penurunanTerakhir += item.penurunanSaldo;
    }
  });

  var bankSummary = Object.keys(bankSummaryMap).map(function (k) {
    var b = bankSummaryMap[k];
    b.persenRata = b.totalKapasitas > 0 ? Number(((b.totalSaldo / b.totalKapasitas) * 100).toFixed(2)) : 0;
    return b;
  });

  // Tren per jam untuk grafik garis
  var hoursMap = {};
  logsOnDate.forEach(function (l) {
    if (!hoursMap[l.jam]) {
      hoursMap[l.jam] = { jam: l.jam, totalSaldo: 0, totalPenurunan: 0, byBank: {} };
    }
    hoursMap[l.jam].totalSaldo += l.saldoSekarang;
    if (l.penurunanSaldo > 0) {
      hoursMap[l.jam].totalPenurunan += l.penurunanSaldo;
    }
    hoursMap[l.jam].byBank[l.bank] = (hoursMap[l.jam].byBank[l.bank] || 0) + l.saldoSekarang;
  });

  var hourlyTrend = Object.keys(hoursMap).sort().map(function (h) { return hoursMap[h]; });

  var allPengisianPermitted = readPengisianDenomInternal_().filter(function (p) {
    return allowedBanks.indexOf(p.bank) !== -1;
  });

  var dateSet = {};
  allLogs.forEach(function (l) { if (l.tanggal) dateSet[l.tanggal] = true; });
  allPengisianPermitted.forEach(function (p) { if (p.tanggal) dateSet[p.tanggal] = true; });
  var availableDates = Object.keys(dateSet).sort().reverse();

  var pengisianOnDate = allPengisianPermitted.filter(function (p) {
    return p.tanggal === targetDate;
  });

  return {
    targetDate: targetDate,
    availableDates: availableDates,
    kpis: {
      totalUnitAktif: masterList.length,
      totalUnitTermonitor: latestSnapshots.length,
      totalSaldo: totalSaldo,
      totalKapasitas: totalKapasitas,
      rataPersenSaldo: totalKapasitas > 0 ? Number(((totalSaldo / totalKapasitas) * 100).toFixed(2)) : 0,
      jumlahUrgent: urgentUnits.length,
      jumlahAdaPenurunan: dropUnitsCount,
      jumlahTanpaPenurunan: noDropUnits.length,
      totalPenurunanTerakhir: totalPenurunanTerakhir
    },
    bankSummary: bankSummary,
    hourlyTrend: hourlyTrend,
    urgentUnits: urgentUnits.sort(function (a, b) { return a.persenSaldo - b.persenSaldo; }),
    noDropUnits: noDropUnits,
    latestSnapshots: latestSnapshots.sort(function (a, b) { return a.persenSaldo - b.persenSaldo; }),
    pengisianList: pengisianOnDate
  };
}

/* ============================================================================
 * 5. CRUD MASTER ATM & CRM
 * ============================================================================ */

function readMasterAtmsInternal_() {
  var ss = getSpreadsheet_();
  var tz = ss.getSpreadsheetTimeZone() || 'Asia/Jakarta';
  var sh = ss.getSheetByName(APP_CONFIG.SHEETS.MASTER_ATM);
  var rows = sh.getDataRange().getValues();
  var list = [];
  for (var i = 1; i < rows.length; i++) {
    if (!rows[i][0]) continue;
    list.push({
      rowIndex: i + 1,
      idAtm: String(rows[i][0]).trim(),
      bank: String(rows[i][1]).trim().toUpperCase(),
      tipeMesin: String(rows[i][2]).trim().toUpperCase(),
      lokasi: String(rows[i][3]).trim(),
      kapasitasMax: toNumber_(rows[i][4]),
      batasUrgent: toNumber_(rows[i][5]) || 20,
      statusMesin: String(rows[i][6]).trim() || 'Aktif',
      keterangan: String(rows[i][7] || '').trim(),
      diperbaruiPada: fmtDateTime_(rows[i][8], tz)
    });
  }
  return list;
}

function getMasterAtms(actorUsername) {
  ensureDatabaseSetup_(false);
  var actor = verifyActor_(actorUsername);
  var allowedBanks = getAllowedBanks_(actor);
  return readMasterAtmsInternal_().filter(function (m) {
    return allowedBanks.indexOf(m.bank) !== -1;
  });
}

function createMasterAtm(actorUsername, payload) {
  ensureDatabaseSetup_(false);
  var actor = verifyActor_(actorUsername);
  var ss = getSpreadsheet_();
  var tz = ss.getSpreadsheetTimeZone() || 'Asia/Jakarta';
  var sh = ss.getSheetByName(APP_CONFIG.SHEETS.MASTER_ATM);

  var idAtm = String(payload.idAtm || '').trim().toUpperCase();
  var bank = String(payload.bank || '').trim().toUpperCase();
  if (!idAtm || !bank) throw new Error('ID ATM/CRM dan Bank wajib diisi.');
  if (APP_CONFIG.BANKS.indexOf(bank) === -1) throw new Error('Bank tidak valid.');

  var existing = readMasterAtmsInternal_();
  if (existing.some(function (m) { return m.idAtm === idAtm; })) {
    throw new Error('ID ATM/CRM "' + idAtm + '" sudah terdaftar.');
  }

  var nowStr = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss');
  var row = [
    idAtm,
    bank,
    String(payload.tipeMesin || 'ATM').toUpperCase(),
    String(payload.lokasi || '-').trim(),
    toNumber_(payload.kapasitasMax) || 800000000,
    toNumber_(payload.batasUrgent) || 20,
    String(payload.statusMesin || 'Aktif'),
    String(payload.keterangan || '').trim(),
    nowStr
  ];
  sh.appendRow(row);
  logActivity_(actor.username, 'CREATE_ATM', 'Menambah unit ' + idAtm + ' (' + bank + ')');
  return { success: true, message: 'Unit ATM/CRM berhasil ditambahkan.' };
}

function updateMasterAtm(actorUsername, payload) {
  ensureDatabaseSetup_(false);
  var actor = verifyActor_(actorUsername);
  var ss = getSpreadsheet_();
  var tz = ss.getSpreadsheetTimeZone() || 'Asia/Jakarta';
  var sh = ss.getSheetByName(APP_CONFIG.SHEETS.MASTER_ATM);

  var existing = readMasterAtmsInternal_();
  var target = existing.filter(function (m) { return m.idAtm === String(payload.originalIdAtm || payload.idAtm).trim().toUpperCase(); })[0];
  if (!target) throw new Error('Unit ATM/CRM tidak ditemukan.');

  var nowStr = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss');
  sh.getRange(target.rowIndex, 1, 1, 9).setValues([[
    String(payload.idAtm || target.idAtm).trim().toUpperCase(),
    String(payload.bank || target.bank).trim().toUpperCase(),
    String(payload.tipeMesin || target.tipeMesin).trim().toUpperCase(),
    String(payload.lokasi || target.lokasi).trim(),
    toNumber_(payload.kapasitasMax) || target.kapasitasMax,
    toNumber_(payload.batasUrgent) || 20,
    String(payload.statusMesin || target.statusMesin),
    String(payload.keterangan || '').trim(),
    nowStr
  ]]);

  logActivity_(actor.username, 'UPDATE_ATM', 'Mengubah unit ' + target.idAtm);
  return { success: true, message: 'Unit ATM/CRM berhasil diperbarui.' };
}

function deleteMasterAtm(actorUsername, idAtm) {
  ensureDatabaseSetup_(false);
  var actor = verifyActor_(actorUsername);
  var sh = getSpreadsheet_().getSheetByName(APP_CONFIG.SHEETS.MASTER_ATM);
  var existing = readMasterAtmsInternal_();
  var target = existing.filter(function (m) { return m.idAtm === String(idAtm).trim().toUpperCase(); })[0];
  if (!target) throw new Error('Unit ATM/CRM tidak ditemukan.');

  sh.deleteRow(target.rowIndex);
  logActivity_(actor.username, 'DELETE_ATM', 'Menghapus unit ' + target.idAtm);
  return { success: true, message: 'Unit ATM/CRM berhasil dihapus.' };
}

/* ============================================================================
 * 6. CRUD INPUT SALDO PERJAM & IMPORT DATA EXCEL (BNI, BSI, DANAMON, BTN, MEGA)
 * ============================================================================ */

function readSaldoLogsInternal_() {
  var ss = getSpreadsheet_();
  var tz = ss.getSpreadsheetTimeZone() || 'Asia/Jakarta';
  var sh = ss.getSheetByName(APP_CONFIG.SHEETS.SALDO_LOG);
  var rows = sh.getDataRange().getValues();
  var list = [];
  for (var i = 1; i < rows.length; i++) {
    if (!rows[i][0]) continue;
    list.push({
      rowIndex: i + 1,
      idLog: String(rows[i][0]).trim(),
      tanggal: fmtDate_(rows[i][1], tz),
      jam: fmtTime_(rows[i][2], tz),
      idAtm: String(rows[i][3]).trim().toUpperCase(),
      bank: String(rows[i][4]).trim().toUpperCase(),
      tipeMesin: String(rows[i][5]).trim().toUpperCase(),
      lokasi: String(rows[i][6]).trim(),
      kapasitasMax: toNumber_(rows[i][7]),
      saldoSebelumnya: toNumber_(rows[i][8]),
      saldoSekarang: toNumber_(rows[i][9]),
      penurunanSaldo: toNumber_(rows[i][10]),
      persenSaldo: toNumber_(rows[i][11]),
      statusSaldo: String(rows[i][12]).trim(),
      statusPenurunan: String(rows[i][13]).trim(),
      sumberInput: String(rows[i][14]).trim(),
      diinputOleh: String(rows[i][15]).trim(),
      waktuInput: fmtDateTime_(rows[i][16], tz)
    });
  }
  return list;
}

function getSaldoLogs(actorUsername, filters) {
  ensureDatabaseSetup_(false);
  var actor = verifyActor_(actorUsername);
  var allowedBanks = getAllowedBanks_(actor);
  var logs = readSaldoLogsInternal_().filter(function (l) {
    return allowedBanks.indexOf(l.bank) !== -1;
  });

  if (filters) {
    if (filters.tanggal) {
      logs = logs.filter(function (l) { return l.tanggal === filters.tanggal; });
    }
    if (filters.bank && filters.bank !== 'SEMUA') {
      logs = logs.filter(function (l) { return l.bank === filters.bank; });
    }
    if (filters.jam && filters.jam !== 'SEMUA') {
      logs = logs.filter(function (l) { return l.jam === filters.jam; });
    }
    if (filters.statusSaldo && filters.statusSaldo !== 'SEMUA') {
      logs = logs.filter(function (l) { return l.statusSaldo === filters.statusSaldo; });
    }
    if (filters.statusPenurunan && filters.statusPenurunan !== 'SEMUA') {
      logs = logs.filter(function (l) { return l.statusPenurunan === filters.statusPenurunan; });
    }
  }

  logs.sort(function (a, b) {
    return (b.tanggal + ' ' + b.jam + ' ' + b.idLog).localeCompare(a.tanggal + ' ' + a.jam + ' ' + a.idLog);
  });
  return logs;
}

function computeLogMetrics_(idAtm, tanggal, jam, kapasitasMax, saldoSekarang, allLogs, excludeIdLog) {
  var prevLogs = allLogs.filter(function (l) {
    if (excludeIdLog && l.idLog === excludeIdLog) return false;
    if (l.idAtm !== idAtm) return false;
    var keyA = l.tanggal + ' ' + l.jam;
    var keyB = tanggal + ' ' + jam;
    return keyA < keyB;
  });

  prevLogs.sort(function (a, b) {
    return (b.tanggal + ' ' + b.jam).localeCompare(a.tanggal + ' ' + a.jam);
  });

  var hasPrev = prevLogs.length > 0;
  var saldoSebelumnya = hasPrev ? prevLogs[0].saldoSekarang : saldoSekarang;
  var penurunanSaldo = hasPrev ? (saldoSebelumnya - saldoSekarang) : 0;
  var cap = kapasitasMax > 0 ? kapasitasMax : 800000000;
  var persenSaldo = Number(((saldoSekarang / cap) * 100).toFixed(2));
  var statusSaldo = persenSaldo < APP_CONFIG.URGENT_THRESHOLD_PERCENT
    ? 'URGENT'
    : (persenSaldo < APP_CONFIG.WARNING_THRESHOLD_PERCENT ? 'PERINGATAN' : 'AMAN');

  var statusPenurunan = 'Data Awal';
  if (hasPrev) {
    if (penurunanSaldo > 0) statusPenurunan = 'Ada Penurunan';
    else if (penurunanSaldo === 0) statusPenurunan = 'Tidak Ada Penurunan Saldo';
    else statusPenurunan = 'Pengisian / Naik';
  }

  return {
    saldoSebelumnya: saldoSebelumnya,
    penurunanSaldo: penurunanSaldo,
    persenSaldo: persenSaldo,
    statusSaldo: statusSaldo,
    statusPenurunan: statusPenurunan
  };
}

function generateNextLogId_(allLogs) {
  var maxNum = 0;
  allLogs.forEach(function (l) {
    var m = String(l.idLog).match(/(\d+)$/);
    if (m) {
      var n = parseInt(m[1], 10);
      if (n > maxNum) maxNum = n;
    }
  });
  return 'LOG-' + String(maxNum + 1).padStart(4, '0');
}

function createSaldoLog(actorUsername, payload) {
  ensureDatabaseSetup_(false);
  var actor = verifyActor_(actorUsername);
  var ss = getSpreadsheet_();
  var tz = ss.getSpreadsheetTimeZone() || 'Asia/Jakarta';
  var sh = ss.getSheetByName(APP_CONFIG.SHEETS.SALDO_LOG);

  var idAtm = String(payload.idAtm || '').trim().toUpperCase();
  var tanggal = fmtDate_(payload.tanggal, tz) || Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  var jam = fmtTime_(payload.jam, tz) || Utilities.formatDate(new Date(), tz, 'HH:00');
  var saldoSekarang = toNumber_(payload.saldoSekarang);

  var masters = readMasterAtmsInternal_();
  var master = masters.filter(function (m) { return m.idAtm === idAtm; })[0];

  var bank = String(payload.bank || (master ? master.bank : '')).trim().toUpperCase();
  var tipeMesin = String(payload.tipeMesin || (master ? master.tipeMesin : 'ATM')).trim().toUpperCase();
  var lokasi = String(payload.lokasi || (master ? master.lokasi : '-')).trim();
  var kapasitasMax = toNumber_(payload.kapasitasMax) || (master ? master.kapasitasMax : 800000000);

  if (!idAtm || APP_CONFIG.BANKS.indexOf(bank) === -1) {
    throw new Error('ID ATM/CRM dan Bank valid wajib dipilih.');
  }

  var allLogs = readSaldoLogsInternal_();
  var metrics = computeLogMetrics_(idAtm, tanggal, jam, kapasitasMax, saldoSekarang, allLogs, null);
  var idLog = generateNextLogId_(allLogs);
  var nowStr = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss');

  var newRow = [
    idLog,
    tanggal,
    jam,
    idAtm,
    bank,
    tipeMesin,
    lokasi,
    kapasitasMax,
    metrics.saldoSebelumnya,
    saldoSekarang,
    metrics.penurunanSaldo,
    metrics.persenSaldo,
    metrics.statusSaldo,
    metrics.statusPenurunan,
    String(payload.sumberInput || 'Input Manual'),
    actor.username,
    nowStr
  ];

  sh.appendRow(newRow);
  var lastRow = sh.getLastRow();
  sh.getRange(lastRow, 2, 1, 2).setNumberFormat('@');
  sh.getRange(lastRow, 8, 1, 4).setNumberFormat('#,##0');
  sh.getRange(lastRow, 12, 1, 1).setNumberFormat('0.00');

  logActivity_(actor.username, 'CREATE_SALDO', idLog + ' | ' + idAtm + ' (' + jam + ') Rp ' + saldoSekarang);
  return { success: true, message: 'Data saldo per jam berhasil disimpan.', idLog: idLog };
}

function updateSaldoLog(actorUsername, payload) {
  ensureDatabaseSetup_(false);
  var actor = verifyActor_(actorUsername);
  var ss = getSpreadsheet_();
  var tz = ss.getSpreadsheetTimeZone() || 'Asia/Jakarta';
  var sh = ss.getSheetByName(APP_CONFIG.SHEETS.SALDO_LOG);

  var allLogs = readSaldoLogsInternal_();
  var target = allLogs.filter(function (l) { return l.idLog === payload.idLog; })[0];
  if (!target) throw new Error('Data log saldo tidak ditemukan.');

  var idAtm = String(payload.idAtm || target.idAtm).trim().toUpperCase();
  var tanggal = fmtDate_(payload.tanggal || target.tanggal, tz);
  var jam = fmtTime_(payload.jam || target.jam, tz);
  var bank = String(payload.bank || target.bank).trim().toUpperCase();
  var tipeMesin = String(payload.tipeMesin || target.tipeMesin).trim().toUpperCase();
  var lokasi = String(payload.lokasi || target.lokasi).trim();
  var kapasitasMax = toNumber_(payload.kapasitasMax) || target.kapasitasMax;
  var saldoSekarang = toNumber_(payload.saldoSekarang);

  var metrics = computeLogMetrics_(idAtm, tanggal, jam, kapasitasMax, saldoSekarang, allLogs, target.idLog);
  var nowStr = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss');

  sh.getRange(target.rowIndex, 1, 1, 17).setValues([[
    target.idLog,
    tanggal,
    jam,
    idAtm,
    bank,
    tipeMesin,
    lokasi,
    kapasitasMax,
    metrics.saldoSebelumnya,
    saldoSekarang,
    metrics.penurunanSaldo,
    metrics.persenSaldo,
    metrics.statusSaldo,
    metrics.statusPenurunan,
    String(payload.sumberInput || target.sumberInput),
    actor.username,
    nowStr
  ]]);

  logActivity_(actor.username, 'UPDATE_SALDO', 'Memperbarui ' + target.idLog + ' (' + idAtm + ')');
  return { success: true, message: 'Data log saldo berhasil diperbarui.' };
}

function deleteSaldoLog(actorUsername, idLog) {
  ensureDatabaseSetup_(false);
  var actor = verifyActor_(actorUsername);
  var sh = getSpreadsheet_().getSheetByName(APP_CONFIG.SHEETS.SALDO_LOG);
  var allLogs = readSaldoLogsInternal_();
  var target = allLogs.filter(function (l) { return l.idLog === idLog; })[0];
  if (!target) throw new Error('Data log saldo tidak ditemukan.');

  sh.deleteRow(target.rowIndex);
  logActivity_(actor.username, 'DELETE_SALDO', 'Menghapus ' + idLog);
  return { success: true, message: 'Data log saldo berhasil dihapus.' };
}

/**
 * Import batch dari file lampiran Excel (BNI, BSI, DANAMON, BTN, MEGA)
 */
function importExcelSaldoBatch(actorUsername, rowsPayload, fileName) {
  ensureDatabaseSetup_(false);
  var actor = verifyActor_(actorUsername);
  if (!rowsPayload || !rowsPayload.length) {
    throw new Error('Data Excel kosong atau tidak terbaca.');
  }

  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var ss = getSpreadsheet_();
    var tz = ss.getSpreadsheetTimeZone() || 'Asia/Jakarta';
    var saldoSh = ss.getSheetByName(APP_CONFIG.SHEETS.SALDO_LOG);
    var masterSh = ss.getSheetByName(APP_CONFIG.SHEETS.MASTER_ATM);
    var nowStr = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss');
    var todayStr = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');

    var masters = readMasterAtmsInternal_();
    var masterMap = {};
    masters.forEach(function (m) { masterMap[m.idAtm] = m; });

    var allLogs = readSaldoLogsInternal_();
    var maxSeq = 0;
    allLogs.forEach(function (l) {
      var m = String(l.idLog).match(/(\d+)$/);
      if (m) {
        var n = parseInt(m[1], 10);
        if (n > maxSeq) maxSeq = n;
      }
    });

    var newSaldoRows = [];
    var newMasterRows = [];
    var urgentCount = 0;
    var noDropCount = 0;

    // Sortir input berdasarkan tanggal & jam supaya perhitungan berurutan akurat
    var sortedInput = rowsPayload.slice().sort(function (a, b) {
      var ka = (a.tanggal || todayStr) + ' ' + fmtTime_(a.jam || '00:00', tz);
      var kb = (b.tanggal || todayStr) + ' ' + fmtTime_(b.jam || '00:00', tz);
      return ka.localeCompare(kb);
    });

    sortedInput.forEach(function (item) {
      var idAtm = String(item.idAtm || '').trim().toUpperCase();
      var bank = String(item.bank || '').trim().toUpperCase();
      if (!idAtm || APP_CONFIG.BANKS.indexOf(bank) === -1) return;

      var tanggal = fmtDate_(item.tanggal, tz) || todayStr;
      var jam = fmtTime_(item.jam, tz) || Utilities.formatDate(new Date(), tz, 'HH:00');
      var saldoSekarang = toNumber_(item.saldoSekarang);

      var m = masterMap[idAtm];
      var tipeMesin = String(item.tipeMesin || (m ? m.tipeMesin : 'ATM')).trim().toUpperCase();
      var lokasi = String(item.lokasi || (m ? m.lokasi : 'Lokasi Import Excel')).trim();
      var kapasitasMax = toNumber_(item.kapasitasMax) || (m ? m.kapasitasMax : 800000000);

      // Auto-register ke Master_ATM jika unit belum terdaftar
      if (!m) {
        var newM = {
          idAtm: idAtm,
          bank: bank,
          tipeMesin: tipeMesin,
          lokasi: lokasi,
          kapasitasMax: kapasitasMax
        };
        masterMap[idAtm] = newM;
        newMasterRows.push([
          idAtm, bank, tipeMesin, lokasi, kapasitasMax, 20, 'Aktif', 'Auto-register dari Excel', nowStr
        ]);
      }

      var metrics = computeLogMetrics_(idAtm, tanggal, jam, kapasitasMax, saldoSekarang, allLogs, null);
      if (metrics.statusSaldo === 'URGENT') urgentCount++;
      if (metrics.statusPenurunan === 'Tidak Ada Penurunan Saldo') noDropCount++;

      maxSeq++;
      var idLog = 'LOG-' + String(maxSeq).padStart(4, '0');

      var recordObj = {
        idLog: idLog,
        tanggal: tanggal,
        jam: jam,
        idAtm: idAtm,
        bank: bank,
        tipeMesin: tipeMesin,
        lokasi: lokasi,
        kapasitasMax: kapasitasMax,
        saldoSebelumnya: metrics.saldoSebelumnya,
        saldoSekarang: saldoSekarang,
        penurunanSaldo: metrics.penurunanSaldo,
        persenSaldo: metrics.persenSaldo,
        statusSaldo: metrics.statusSaldo,
        statusPenurunan: metrics.statusPenurunan
      };
      allLogs.push(recordObj);

      newSaldoRows.push([
        idLog, tanggal, jam, idAtm, bank, tipeMesin, lokasi,
        kapasitasMax, metrics.saldoSebelumnya, saldoSekarang, metrics.penurunanSaldo,
        metrics.persenSaldo, metrics.statusSaldo, metrics.statusPenurunan,
        'Excel: ' + (fileName || 'Lampiran'), actor.username, nowStr
      ]);
    });

    if (newMasterRows.length > 0) {
      var mStart = masterSh.getLastRow() + 1;
      masterSh.getRange(mStart, 1, newMasterRows.length, 9).setValues(newMasterRows);
    }

    if (newSaldoRows.length > 0) {
      var sStart = saldoSh.getLastRow() + 1;
      saldoSh.getRange(sStart, 1, newSaldoRows.length, 17).setValues(newSaldoRows);
      saldoSh.getRange(sStart, 2, newSaldoRows.length, 2).setNumberFormat('@');
      saldoSh.getRange(sStart, 8, newSaldoRows.length, 4).setNumberFormat('#,##0');
      saldoSh.getRange(sStart, 12, newSaldoRows.length, 1).setNumberFormat('0.00');
    }

    logActivity_(
      actor.username,
      'IMPORT_EXCEL',
      'Import ' + newSaldoRows.length + ' baris dari ' + (fileName || 'Excel')
    );

    return {
      success: true,
      importedCount: newSaldoRows.length,
      newUnitsRegistered: newMasterRows.length,
      urgentCount: urgentCount,
      noDropCount: noDropCount,
      message: 'Berhasil mengimpor ' + newSaldoRows.length + ' data saldo per jam.'
    };
  } finally {
    lock.releaseLock();
  }
}

/* ============================================================================
 * 7. CRUD USER AKSES (HANYA ADMIN)
 * ============================================================================ */

function readUsersInternal_() {
  var ss = getSpreadsheet_();
  var tz = ss.getSpreadsheetTimeZone() || 'Asia/Jakarta';
  var sh = ss.getSheetByName(APP_CONFIG.SHEETS.USERS);
  var rows = sh.getDataRange().getValues();
  var list = [];
  for (var i = 1; i < rows.length; i++) {
    if (!rows[i][0]) continue;
    list.push({
      rowIndex: i + 1,
      idUser: String(rows[i][0]).trim(),
      username: String(rows[i][1]).trim(),
      namaLengkap: String(rows[i][3]).trim(),
      role: String(rows[i][4]).trim(),
      aksesBank: String(rows[i][5]).trim(),
      status: String(rows[i][6]).trim(),
      dibuatPada: fmtDateTime_(rows[i][7], tz),
      diperbaruiPada: fmtDateTime_(rows[i][8], tz)
    });
  }
  return list;
}

function getUsers(actorUsername) {
  ensureDatabaseSetup_(false);
  var actor = verifyActor_(actorUsername);
  if (actor.role !== 'Admin') {
    throw new Error('Akses ditolak. Hanya Admin yang dapat mengelola User Akses.');
  }
  return readUsersInternal_();
}

function createUser(actorUsername, payload) {
  ensureDatabaseSetup_(false);
  var actor = verifyActor_(actorUsername);
  if (actor.role !== 'Admin') {
    throw new Error('Hanya Admin yang dapat menambah user.');
  }

  var uname = String(payload.username || '').trim();
  var pass = String(payload.password || '');
  if (!uname || !pass) throw new Error('Username dan Password wajib diisi.');

  var users = readUsersInternal_();
  if (users.some(function (u) { return u.username.toLowerCase() === uname.toLowerCase(); })) {
    throw new Error('Username "' + uname + '" sudah digunakan.');
  }

  var maxNum = 0;
  users.forEach(function (u) {
    var m = u.idUser.match(/(\d+)$/);
    if (m) maxNum = Math.max(maxNum, parseInt(m[1], 10));
  });
  var idUser = 'USR-' + String(maxNum + 1).padStart(3, '0');

  var ss = getSpreadsheet_();
  var tz = ss.getSpreadsheetTimeZone() || 'Asia/Jakarta';
  var nowStr = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss');
  var sh = ss.getSheetByName(APP_CONFIG.SHEETS.USERS);

  sh.appendRow([
    idUser,
    uname,
    hashPassword_(pass),
    String(payload.namaLengkap || uname).trim(),
    String(payload.role || 'Operator'),
    String(payload.aksesBank || 'SEMUA').toUpperCase(),
    String(payload.status || 'Aktif'),
    nowStr,
    nowStr
  ]);

  logActivity_(actor.username, 'CREATE_USER', 'Menambah user ' + uname + ' (' + payload.role + ')');
  return { success: true, message: 'User akses baru berhasil dibuat.' };
}

function updateUser(actorUsername, payload) {
  ensureDatabaseSetup_(false);
  var actor = verifyActor_(actorUsername);
  if (actor.role !== 'Admin') {
    throw new Error('Hanya Admin yang dapat mengubah data user.');
  }

  var ss = getSpreadsheet_();
  var tz = ss.getSpreadsheetTimeZone() || 'Asia/Jakarta';
  var sh = ss.getSheetByName(APP_CONFIG.SHEETS.USERS);
  var rows = sh.getDataRange().getValues();
  var nowStr = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss');

  for (var i = 1; i < rows.length; i++) {
    if (String(rows[i][0]).trim() === payload.idUser) {
      var existingHash = String(rows[i][2]);
      var newHash = payload.password ? hashPassword_(payload.password) : existingHash;

      sh.getRange(i + 1, 1, 1, 9).setValues([[
        payload.idUser,
        String(payload.username || rows[i][1]).trim(),
        newHash,
        String(payload.namaLengkap || rows[i][3]).trim(),
        String(payload.role || rows[i][4]),
        String(payload.aksesBank || rows[i][5]).toUpperCase(),
        String(payload.status || rows[i][6]),
        fmtDateTime_(rows[i][7], tz),
        nowStr
      ]]);
      logActivity_(actor.username, 'UPDATE_USER', 'Memperbarui user ' + payload.username);
      return { success: true, message: 'Data user akses berhasil diperbarui.' };
    }
  }
  throw new Error('User tidak ditemukan.');
}

function deleteUser(actorUsername, idUser) {
  ensureDatabaseSetup_(false);
  var actor = verifyActor_(actorUsername);
  if (actor.role !== 'Admin') {
    throw new Error('Hanya Admin yang dapat menghapus user.');
  }

  var users = readUsersInternal_();
  var target = users.filter(function (u) { return u.idUser === idUser; })[0];
  if (!target) throw new Error('User tidak ditemukan.');
  if (target.username.toLowerCase() === actor.username.toLowerCase()) {
    throw new Error('Anda tidak dapat menghapus akun yang sedang digunakan.');
  }

  getSpreadsheet_().getSheetByName(APP_CONFIG.SHEETS.USERS).deleteRow(target.rowIndex);
  logActivity_(actor.username, 'DELETE_USER', 'Menghapus user ' + target.username);
  return { success: true, message: 'User akses berhasil dihapus.' };
}

/* ============================================================================
 * 8. LAPORAN DATA & EKSPOR KE SHEET BARU
 * ============================================================================ */

function getReportData(actorUsername, filters) {
  var logs = getSaldoLogs(actorUsername, filters);
  var pengisianAll = readPengisianDenomInternal_();
  var pengisianMap = {};
  pengisianAll.forEach(function (p) {
    var key = p.tanggal + '|' + p.idAtm;
    if (!pengisianMap[key]) {
      pengisianMap[key] = { totalNominal: 0, lbr20k: 0, lbr50k: 0, lbr100k: 0 };
    }
    pengisianMap[key].totalNominal += p.totalNominal;
    pengisianMap[key].lbr20k += p.lbr20k;
    pengisianMap[key].lbr50k += p.lbr50k;
    pengisianMap[key].lbr100k += p.lbr100k;
  });

  var totalSaldo = 0;
  var totalKapasitas = 0;
  var totalPenurunan = 0;
  var totalPengisian = 0;
  var seenPengisianKeys = {};
  var urgentCount = 0;
  var noDropCount = 0;

  var enrichedLogs = logs.map(function (l) {
    totalSaldo += l.saldoSekarang;
    totalKapasitas += l.kapasitasMax;
    if (l.penurunanSaldo > 0) totalPenurunan += l.penurunanSaldo;
    if (l.statusSaldo === 'URGENT') urgentCount++;
    if (l.statusPenurunan === 'Tidak Ada Penurunan Saldo') noDropCount++;

    var key = l.tanggal + '|' + l.idAtm;
    var pInfo = pengisianMap[key] || { totalNominal: 0, lbr20k: 0, lbr50k: 0, lbr100k: 0 };
    if (!seenPengisianKeys[key]) {
      seenPengisianKeys[key] = true;
      totalPengisian += pInfo.totalNominal;
    }

    var rowCopy = {};
    for (var k in l) {
      if (Object.prototype.hasOwnProperty.call(l, k)) rowCopy[k] = l[k];
    }
    rowCopy.jumlahPengisian = pInfo.totalNominal;
    rowCopy.pengisian20k = pInfo.lbr20k;
    rowCopy.pengisian50k = pInfo.lbr50k;
    rowCopy.pengisian100k = pInfo.lbr100k;
    return rowCopy;
  });

  return {
    rows: enrichedLogs,
    summary: {
      totalBaris: enrichedLogs.length,
      totalSaldo: totalSaldo,
      totalKapasitas: totalKapasitas,
      totalPenurunan: totalPenurunan,
      totalPengisian: totalPengisian,
      urgentCount: urgentCount,
      noDropCount: noDropCount
    }
  };
}

function exportReportToSheet(actorUsername, filters) {
  ensureDatabaseSetup_(false);
  var actor = verifyActor_(actorUsername);
  var report = getReportData(actorUsername, filters);
  var ss = getSpreadsheet_();
  var tz = ss.getSpreadsheetTimeZone() || 'Asia/Jakarta';
  var sheetName = 'Laporan_' + Utilities.formatDate(new Date(), tz, 'yyyyMMdd_HHmmss');
  var sh = ss.insertSheet(sheetName);

  var headers = [[
    'ID Log', 'Tanggal', 'Jam', 'ID ATM/CRM', 'Bank', 'Tipe', 'Lokasi',
    'Kapasitas Max', 'Saldo Sebelumnya', 'Saldo Sekarang', 'Penurunan/Jam',
    'Persen (%)', 'Status Saldo', 'Jumlah Pengisian', 'Status Penurunan', 'Sumber', 'Petugas'
  ]];
  sh.getRange(1, 1, 1, 17).setValues(headers);
  formatHeaderRow_(sh, 17);

  if (report.rows.length > 0) {
    var values = report.rows.map(function (r) {
      return [
        r.idLog, r.tanggal, r.jam, r.idAtm, r.bank, r.tipeMesin, r.lokasi,
        r.kapasitasMax, r.saldoSebelumnya, r.saldoSekarang, r.penurunanSaldo,
        r.persenSaldo, r.statusSaldo, r.jumlahPengisian || 0, r.statusPenurunan, r.sumberInput, r.diinputOleh
      ];
    });
    sh.getRange(2, 1, values.length, 17).setValues(values);
    sh.getRange(2, 8, values.length, 4).setNumberFormat('#,##0');
    sh.getRange(2, 12, values.length, 1).setNumberFormat('0.00');
    sh.getRange(2, 14, values.length, 1).setNumberFormat('#,##0');
  }

  sh.autoResizeColumns(1, 17);
  logActivity_(actor.username, 'EXPORT_SHEET', 'Mengekspor laporan ke sheet ' + sheetName);
  return { success: true, sheetName: sheetName, url: ss.getUrl() + '#gid=' + sh.getSheetId() };
}

/* ============================================================================
 * 9. CRUD PENGISIAN KAS SESUAI DENOM (20.000, 50.000, 100.000)
 * ============================================================================ */

function readPengisianDenomInternal_() {
  var ss = getSpreadsheet_();
  var tz = ss.getSpreadsheetTimeZone() || 'Asia/Jakarta';
  var sh = ss.getSheetByName(APP_CONFIG.SHEETS.PENGISIAN_DENOM);
  if (!sh) return [];
  var rows = sh.getDataRange().getValues();
  var list = [];
  for (var i = 1; i < rows.length; i++) {
    if (!rows[i][0]) continue;
    var l20 = Math.max(0, Math.floor(toNumber_(rows[i][7])));
    var l50 = Math.max(0, Math.floor(toNumber_(rows[i][8])));
    var l100 = Math.max(0, Math.floor(toNumber_(rows[i][9])));
    var total = toNumber_(rows[i][10]) || ((l20 * 20000) + (l50 * 50000) + (l100 * 100000));
    list.push({
      rowIndex: i + 1,
      idPengisian: String(rows[i][0]).trim(),
      tanggal: fmtDate_(rows[i][1], tz),
      jam: fmtTime_(rows[i][2], tz),
      idAtm: String(rows[i][3]).trim().toUpperCase(),
      bank: String(rows[i][4]).trim().toUpperCase(),
      tipeMesin: String(rows[i][5]).trim().toUpperCase(),
      lokasi: String(rows[i][6]).trim(),
      lbr20k: l20,
      lbr50k: l50,
      lbr100k: l100,
      totalNominal: total,
      keterangan: String(rows[i][11] || '').trim(),
      diinputOleh: String(rows[i][12] || '').trim(),
      waktuInput: fmtDateTime_(rows[i][13], tz)
    });
  }
  return list;
}

function getPengisianDenom(actorUsername, filters) {
  ensureDatabaseSetup_(false);
  var actor = verifyActor_(actorUsername);
  var allowedBanks = getAllowedBanks_(actor);
  var list = readPengisianDenomInternal_().filter(function (p) {
    return allowedBanks.indexOf(p.bank) !== -1;
  });
  if (filters) {
    if (filters.tanggal) {
      list = list.filter(function (p) { return p.tanggal === filters.tanggal; });
    }
    if (filters.bank && filters.bank !== 'SEMUA') {
      list = list.filter(function (p) { return p.bank === filters.bank; });
    }
  }
  list.sort(function (a, b) {
    return (b.tanggal + ' ' + b.jam + ' ' + b.idPengisian).localeCompare(a.tanggal + ' ' + a.jam + ' ' + a.idPengisian);
  });
  return list;
}

function createPengisianDenom(actorUsername, payload) {
  ensureDatabaseSetup_(false);
  var actor = verifyActor_(actorUsername);
  var ss = getSpreadsheet_();
  var tz = ss.getSpreadsheetTimeZone() || 'Asia/Jakarta';
  var sh = ss.getSheetByName(APP_CONFIG.SHEETS.PENGISIAN_DENOM);

  var idAtm = String(payload.idAtm || '').trim().toUpperCase();
  var tanggal = fmtDate_(payload.tanggal, tz) || Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  var jam = fmtTime_(payload.jam, tz) || Utilities.formatDate(new Date(), tz, 'HH:00');
  var l20 = Math.max(0, Math.floor(toNumber_(payload.lbr20k)));
  var l50 = Math.max(0, Math.floor(toNumber_(payload.lbr50k)));
  var l100 = Math.max(0, Math.floor(toNumber_(payload.lbr100k)));
  var totalNominal = (l20 * 20000) + (l50 * 50000) + (l100 * 100000);
  if (totalNominal <= 0) throw new Error('Masukkan minimal 1 lembar pada denom 20.000, 50.000, atau 100.000.');

  var masters = readMasterAtmsInternal_();
  var master = masters.filter(function (m) { return m.idAtm === idAtm; })[0];
  if (!master) throw new Error('Unit ATM/CRM tidak ditemukan.');

  var existing = readPengisianDenomInternal_();
  var maxNum = 0;
  existing.forEach(function (p) {
    var m = String(p.idPengisian).match(/(\d+)$/);
    if (m) maxNum = Math.max(maxNum, parseInt(m[1], 10));
  });
  var idPengisian = 'FIL-' + String(maxNum + 1).padStart(4, '0');
  var nowStr = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss');

  sh.appendRow([
    idPengisian, tanggal, jam, master.idAtm, master.bank, master.tipeMesin, master.lokasi,
    l20, l50, l100, totalNominal, String(payload.keterangan || 'Pengisian kas denom').trim(),
    actor.username, nowStr
  ]);
  var lastRow = sh.getLastRow();
  sh.getRange(lastRow, 2, 1, 2).setNumberFormat('@');
  sh.getRange(lastRow, 8, 1, 4).setNumberFormat('#,##0');

  if (payload.updateSaldoLog) {
    var allLogs = readSaldoLogsInternal_().filter(function (l) {
      return l.idAtm === master.idAtm && (l.tanggal + ' ' + l.jam) < (tanggal + ' ' + jam);
    }).sort(function (a, b) {
      return (b.tanggal + ' ' + b.jam).localeCompare(a.tanggal + ' ' + a.jam);
    });
    var lastSaldo = allLogs.length > 0 ? allLogs[0].saldoSekarang : 0;
    var newSaldo = Math.min(master.kapasitasMax, lastSaldo + totalNominal);
    createSaldoLog(actorUsername, {
      tanggal: tanggal,
      jam: jam,
      idAtm: master.idAtm,
      saldoSekarang: newSaldo,
      sumberInput: 'Pengisian Denom (' + idPengisian + ')'
    });
  }

  logActivity_(actor.username, 'CREATE_DENOM', idPengisian + ' | ' + master.idAtm + ' Rp ' + totalNominal);
  return { success: true, message: 'Pengisian denom berhasil disimpan.', idPengisian: idPengisian };
}

function updatePengisianDenom(actorUsername, payload) {
  ensureDatabaseSetup_(false);
  var actor = verifyActor_(actorUsername);
  var ss = getSpreadsheet_();
  var tz = ss.getSpreadsheetTimeZone() || 'Asia/Jakarta';
  var sh = ss.getSheetByName(APP_CONFIG.SHEETS.PENGISIAN_DENOM);

  var existing = readPengisianDenomInternal_();
  var target = existing.filter(function (p) { return p.idPengisian === payload.idPengisian; })[0];
  if (!target) throw new Error('Data pengisian denom tidak ditemukan.');

  var idAtm = String(payload.idAtm || target.idAtm).trim().toUpperCase();
  var masters = readMasterAtmsInternal_();
  var master = masters.filter(function (m) { return m.idAtm === idAtm; })[0];
  var bank = master ? master.bank : target.bank;
  var tipeMesin = master ? master.tipeMesin : target.tipeMesin;
  var lokasi = master ? master.lokasi : target.lokasi;

  var tanggal = fmtDate_(payload.tanggal || target.tanggal, tz);
  var jam = fmtTime_(payload.jam || target.jam, tz);
  var l20 = Math.max(0, Math.floor(toNumber_(payload.lbr20k)));
  var l50 = Math.max(0, Math.floor(toNumber_(payload.lbr50k)));
  var l100 = Math.max(0, Math.floor(toNumber_(payload.lbr100k)));
  var totalNominal = (l20 * 20000) + (l50 * 50000) + (l100 * 100000);
  if (totalNominal <= 0) throw new Error('Total pengisian denom harus lebih dari Rp 0.');
  var nowStr = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss');

  sh.getRange(target.rowIndex, 1, 1, 14).setValues([[
    target.idPengisian, tanggal, jam, idAtm, bank, tipeMesin, lokasi,
    l20, l50, l100, totalNominal, String(payload.keterangan || '').trim(),
    actor.username, nowStr
  ]]);

  logActivity_(actor.username, 'UPDATE_DENOM', 'Memperbarui ' + target.idPengisian);
  return { success: true, message: 'Data pengisian denom berhasil diperbarui.' };
}

function deletePengisianDenom(actorUsername, idPengisian) {
  ensureDatabaseSetup_(false);
  var actor = verifyActor_(actorUsername);
  var sh = getSpreadsheet_().getSheetByName(APP_CONFIG.SHEETS.PENGISIAN_DENOM);
  var existing = readPengisianDenomInternal_();
  var target = existing.filter(function (p) { return p.idPengisian === idPengisian; })[0];
  if (!target) throw new Error('Data pengisian denom tidak ditemukan.');

  sh.deleteRow(target.rowIndex);
  logActivity_(actor.username, 'DELETE_DENOM', 'Menghapus ' + idPengisian);
  return { success: true, message: 'Data pengisian denom berhasil dihapus.' };
}

