/**
 * ============================================================================
 * DIGIDES (DIGITALISASI DESA) — DATABASE AUTO-SETUP ENGINE (V5.3 FONNTE WA)
 * File: DatabaseSetup.gs
 * Standar: Bot AppScript Ultimate Edition V5.0 & JAYDIGITECH IronClad Protocol
 * ============================================================================
 * Struktur Relasional Google Sheets:
 * 1. TB_USERS          (PK: ID_User)
 * 2. TB_PENDUDUK       (PK: ID_Penduduk, Unique: NIK)
 * 3. TB_SURAT_LAYANAN  (PK: ID_Surat, FK: NIK_Pemohon -> TB_PENDUDUK.NIK, + No_WA, WA_Status)
 * 4. TB_APBDES         (PK: ID_Anggaran)
 * 5. TB_PENGADUAN      (PK: ID_Aduan)
 * 6. TB_SETTINGS       (PK: Key, + FONNTE_TOKEN, WA_AUTO_NOTIFY)
 * ============================================================================
 */

var DIGIDES_CONFIG = {
  APP_NAME: 'DIGIDES — Sistem Informasi & Digitalisasi Desa',
  SPREADSHEET_NAME: 'DB_DIGIDES_MASTER_V5',
  DRIVE_FOLDER_NAME: 'DIGIDES_ARSIP_DOKUMEN',
  TIMEZONE: 'Asia/Jakarta',
  SHEETS: {
    USERS: 'TB_USERS',
    PENDUDUK: 'TB_PENDUDUK',
    SURAT: 'TB_SURAT_LAYANAN',
    APBDES: 'TB_APBDES',
    PENGADUAN: 'TB_PENGADUAN',
    SETTINGS: 'TB_SETTINGS'
  }
};

/**
 * Mengambil atau membuat Spreadsheet secara otomatis jika script belum terikat.
 * @return {GoogleAppsScript.Spreadsheet.Spreadsheet}
 */
function getOrCreateSpreadsheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (ss) return ss;

  var props = PropertiesService.getScriptProperties();
  var savedId = props.getProperty('DIGIDES_SS_ID');
  if (savedId) {
    try {
      return SpreadsheetApp.openById(savedId);
    } catch (err) {
      Logger.log('Spreadsheet tersimpan tidak ditemukan, membuat baru: ' + err.message);
    }
  }

  var newSs = SpreadsheetApp.create(DIGIDES_CONFIG.SPREADSHEET_NAME);
  props.setProperty('DIGIDES_SS_ID', newSs.getId());
  return newSs;
}

/**
 * Mengambil atau membuat folder arsip Google Drive otomatis.
 * @return {GoogleAppsScript.Drive.Folder}
 */
function getOrCreateDriveFolder_() {
  var props = PropertiesService.getScriptProperties();
  var folderId = props.getProperty('DIGIDES_DRIVE_FOLDER_ID');
  if (folderId) {
    try {
      return DriveApp.getFolderById(folderId);
    } catch (e) {
      Logger.log('Folder Drive lama tidak ditemukan, mencari/membuat ulang.');
    }
  }

  var folders = DriveApp.getFoldersByName(DIGIDES_CONFIG.DRIVE_FOLDER_NAME);
  var folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(DIGIDES_CONFIG.DRIVE_FOLDER_NAME);
  props.setProperty('DIGIDES_DRIVE_FOLDER_ID', folder.getId());
  return folder;
}

/**
 * Format waktu standar Asia/Jakarta (dd/MM/yyyy HH:mm:ss)
 */
function formatTimestampWIB_(dateObj) {
  return Utilities.formatDate(dateObj || new Date(), DIGIDES_CONFIG.TIMEZONE, 'dd/MM/yyyy HH:mm:ss');
}

/**
 * Format tanggal standar Indonesia (dd/MM/yyyy)
 */
function formatDateWIB_(dateObj) {
  return Utilities.formatDate(dateObj || new Date(), DIGIDES_CONFIG.TIMEZONE, 'dd/MM/yyyy');
}

/**
 * Generator ID Unik & Token QR
 */
function generateSetupId_(prefix) {
  var rand = Math.random().toString(36).substring(2, 6).toUpperCase();
  return (prefix || 'ID') + '-' + Date.now() + '-' + rand;
}

/**
 * FUNGSI UTAMA: Jalankan sekali dari Editor Google Apps Script.
 * Aman dijalankan ulang pada Spreadsheet eksisting (otomatis melengkapi kolom WA tanpa menghapus data lama).
 */
function setupDatabase() {
  try {
    var ss = getOrCreateSpreadsheet_();
    var folder = getOrCreateDriveFolder_();
    initializeSheets(ss, folder.getId());
    createDefaultAdmin(ss);
    seedDefaultData_(ss);
    SpreadsheetApp.flush();

    var msg = 'Setup DIGIDES selesai.\n' +
              'Spreadsheet: ' + ss.getName() + '\n' +
              'Folder Drive: ' + folder.getName() + '\n' +
              'Buat admin pertama secara manual di TB_USERS sebelum login.';
    Logger.log(msg);
    try {
      SpreadsheetApp.getUi().alert('DIGIDES Setup Sukses', msg, SpreadsheetApp.getUi().ButtonSet.OK);
    } catch (uiErr) {}
    return { success: true, message: msg, spreadsheetId: ss.getId(), folderId: folder.getId() };
  } catch (err) {
    Logger.log('ERROR setupDatabase: ' + err.message);
    try {
      SpreadsheetApp.getUi().alert('Setup Gagal: ' + err.message);
    } catch (uiErr) {}
    return { success: false, message: 'Gagal menjalankan setupDatabase: ' + err.message };
  }
}

/**
 * Membuat seluruh tab sheet dan menata header tabel secara otomatis.
 */
function initializeSheets(ss, driveFolderId) {
  var spreadsheet = ss || getOrCreateSpreadsheet_();
  var schemas = [
    {
      name: DIGIDES_CONFIG.SHEETS.USERS,
      headers: ['ID_User', 'Username', 'Password', 'Nama_Lengkap', 'Jabatan', 'Role', 'Status', 'CreatedAt', 'UpdatedAt']
    },
    {
      name: DIGIDES_CONFIG.SHEETS.PENDUDUK,
      headers: ['ID_Penduduk', 'NIK', 'No_KK', 'Nama_Lengkap', 'JK', 'Tgl_Lahir', 'Dusun', 'RT_RW', 'Pekerjaan', 'Status_Hidup', 'CreatedAt', 'UpdatedAt']
    },
    {
      name: DIGIDES_CONFIG.SHEETS.SURAT,
      headers: ['ID_Surat', 'Nomor_Surat', 'NIK_Pemohon', 'Nama_Pemohon', 'Jenis_Surat', 'Keperluan', 'Tgl_Pengajuan', 'Status_Surat', 'QR_Token', 'File_URL', 'CreatedAt', 'UpdatedAt', 'No_WA', 'WA_Status']
    },
    {
      name: DIGIDES_CONFIG.SHEETS.APBDES,
      headers: ['ID_Anggaran', 'Tahun', 'Jenis', 'Bidang', 'Uraian', 'Pagu', 'Realisasi', 'Tgl_Transaksi', 'CreatedAt', 'UpdatedAt']
    },
    {
      name: DIGIDES_CONFIG.SHEETS.PENGADUAN,
      headers: ['ID_Aduan', 'Kode_Tiket', 'Nama_Pelapor', 'Kategori', 'Lokasi', 'Deskripsi', 'Tgl_Lapor', 'Status', 'Tanggapan', 'File_URL', 'CreatedAt', 'UpdatedAt']
    },
    {
      name: DIGIDES_CONFIG.SHEETS.SETTINGS,
      headers: ['Key', 'Value', 'Keterangan', 'UpdatedAt']
    }
  ];

  schemas.forEach(function(schema) {
    var sheet = spreadsheet.getSheetByName(schema.name);
    if (!sheet) {
      sheet = spreadsheet.insertSheet(schema.name);
    }

    if (sheet.getLastRow() === 0) {
      sheet.getRange(1, 1, 1, schema.headers.length).setValues([schema.headers]);
      var headerRange = sheet.getRange(1, 1, 1, schema.headers.length);
      headerRange.setBackground('#059669')
                 .setFontColor('#FFFFFF')
                 .setFontWeight('bold')
                 .setHorizontalAlignment('center');
      sheet.setFrozenRows(1);
    } else if (schema.name === DIGIDES_CONFIG.SHEETS.SURAT) {
      // Auto-migrasi aman untuk Spreadsheet lama yang masih 12 kolom
      var existingHeaders = sheet.getRange(1, 1, 1, Math.max(sheet.getLastColumn(), 14)).getDisplayValues()[0];
      if (!existingHeaders[12] || !existingHeaders[13]) {
        sheet.getRange(1, 13, 1, 2).setValues([['No_WA', 'WA_Status']])
             .setBackground('#059669')
             .setFontColor('#FFFFFF')
             .setFontWeight('bold')
             .setHorizontalAlignment('center');
      }
    }
  });

  // Inisialisasi default settings & melengkapi key Fonnte jika belum ada
  var settingSheet = spreadsheet.getSheetByName(DIGIDES_CONFIG.SHEETS.SETTINGS);
  var now = formatTimestampWIB_();
  var defaultSettings = [
    ['NAMA_DESA', 'Desa Nusantara Jaya', 'Nama resmi desa pada kop surat & portal', now],
    ['KECAMATAN', 'Kecamatan Mandiri', 'Nama kecamatan administratif', now],
    ['KABUPATEN', 'Kabupaten Sejahtera', 'Nama kabupaten/kota administratif', now],
    ['KODE_DESA', '35.12.01.2001', 'Kode wilayah Kemendagri', now],
    ['NAMA_KADES', 'H. Ahmad Fauzi, S.Sos.', 'Nama Kepala Desa penanda tangan surat', now],
    ['ALAMAT_KANTOR', 'Jl. Raya Balai Desa No. 01, Kode Pos 68362', 'Alamat lengkap kantor balai desa', now],
    ['DRIVE_FOLDER_ID', driveFolderId || '', 'ID Folder Google Drive penyimpanan lampiran', now],
    ['FONNTE_TOKEN', '', 'Token API Fonnte.com untuk notifikasi WhatsApp otomatis', now],
    ['WA_AUTO_NOTIFY', 'AKTIF', 'Status pengiriman WA otomatis saat Surat berstatus Selesai (AKTIF/NONAKTIF)', now]
  ];

  if (settingSheet.getLastRow() <= 1) {
    settingSheet.getRange(2, 1, defaultSettings.length, 4).setValues(defaultSettings);
  } else {
    var existingSettingRows = settingSheet.getDataRange().getDisplayValues();
    var existingKeys = {};
    for (var s = 1; s < existingSettingRows.length; s++) {
      existingKeys[existingSettingRows[s][0]] = true;
    }
    defaultSettings.forEach(function(item) {
      if (!existingKeys[item[0]]) {
        settingSheet.appendRow(item);
      }
    });
  }

  var defaultSheet = spreadsheet.getSheetByName('Sheet1');
  if (defaultSheet && spreadsheet.getSheets().length > 1 && defaultSheet.getLastRow() === 0) {
    spreadsheet.deleteSheet(defaultSheet);
  }
}

/**
 * Membuat akun administrator default jika belum tersedia di TB_USERS.
 */
function createDefaultAdmin(ss) {
  var spreadsheet = ss || getOrCreateSpreadsheet_();
  var userSheet = spreadsheet.getSheetByName(DIGIDES_CONFIG.SHEETS.USERS);
  if (!userSheet) return;

  if (userSheet.getLastRow() <= 1) {
    Logger.log('Admin awal belum dibuat. Buat baris admin pertama secara manual di TB_USERS; jangan simpan password di kode.');
  }
}


/**
 * Mengisi data awal realistis (3-5 baris per modul) agar dashboard dan grafik langsung hidup.
 */
function seedDefaultData_(ss) {
  Logger.log('Seed data dinonaktifkan pada versi GitHub publik. Isi data awal secara manual di Spreadsheet.');
}
