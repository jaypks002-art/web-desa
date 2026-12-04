/**
 * ============================================================================
 * DIGIDES (DIGITALISASI DESA) — BACKEND SERVER ENGINE (V5.6 FULL ECOSYSTEM)
 * File: Code.gs
 * Fitur: Core CRUD + Fonnte WA + Bansos Anti-Duplikasi + Portal Publik +
 *        Berita Desa + Galeri Potensi + Produk BUMDes + Kanal Pengaduan Warga
 * Standar: Bot AppScript Ultimate Edition V5.0 & JAYDIGITECH IronClad Protocol
 * ============================================================================
 */

var _digidesActiveSS = null;

var BANSOS_SHEET_NAME_ = (typeof DIGIDES_CONFIG !== 'undefined' && DIGIDES_CONFIG.SHEETS && DIGIDES_CONFIG.SHEETS.BANSOS)
  ? DIGIDES_CONFIG.SHEETS.BANSOS
  : 'TB_BANSOS';

var BERITA_SHEET_NAME_ = 'TB_BERITA_DESA';
var POTENSI_SHEET_NAME_ = 'TB_GALERI_POTENSI';
var BUMDES_SHEET_NAME_ = 'TB_PRODUK_BUMDES';

var DEFAULT_WA_TEMPLATE_SERVER_ =
  'Halo *{NAMA}*,\n\n' +
  'Pengajuan *{JENIS_SURAT}* Anda di *{DESA}* telah *SELESAI* diproses.\n\n' +
  'Nomor Surat: *{NOMOR_SURAT}*\n' +
  'Tanggal: {TANGGAL}\n' +
  'Kode Verifikasi QR: `{QR_TOKEN}`\n\n' +
  'Silakan datang ke Kantor Balai Desa untuk mengambil dokumen asli atau konfirmasi kepada petugas pelayanan.\n\n' +
  'Terima kasih,\n*Pemerintah {DESA}*';

// ============================================================================
// 1. CORE WEB APP ROUTER (ANTI-CRASH PARSER V8)
// ============================================================================

function doGet(e) {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('DIGIDES — Portal & Sistem Informasi Digitalisasi Desa')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0');
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

/**
 * Jalankan fungsi ini SEKALI di editor Apps Script agar Google memberikan izin
 * koneksi eksternal (UrlFetchApp) ke server API Fonnte.
 */
function authorizeExternalApi() {
  var res = UrlFetchApp.fetch('https://api.fonnte.com', { muteHttpExceptions: true });
  Logger.log('Otorisasi UrlFetchApp berhasil. HTTP Status: ' + res.getResponseCode());
  return 'Otorisasi UrlFetchApp aktif! HTTP Status: ' + res.getResponseCode();
}

// ============================================================================
// 2. INTERNAL HELPERS, SINGLE-OPEN SS CACHE, AUTO-MIGRATE & FAST PING
// ============================================================================

function jsonResponse_(success, message, data) {
  return {
    success: Boolean(success),
    message: String(message || ''),
    data: data === undefined ? null : data
  };
}

function maskNik_(nikRaw) {
  var clean = String(nikRaw || '').replace(/\D/g, '');
  if (clean.length < 10) return '****************';
  return clean.substring(0, 6) + '******' + clean.substring(clean.length - 4);
}

function getSpreadsheetOnce_() {
  if (!_digidesActiveSS) {
    _digidesActiveSS = getOrCreateSpreadsheet_();
  }
  return _digidesActiveSS;
}

function getSheetSafe_(sheetName, ssOptional) {
  var ss = ssOptional || getSpreadsheetOnce_();
  if (sheetName === BANSOS_SHEET_NAME_) {
    return ensureBansosSheet_(ss);
  }
  if (sheetName === BERITA_SHEET_NAME_) {
    return ensureBeritaSheet_(ss);
  }
  if (sheetName === POTENSI_SHEET_NAME_) {
    return ensurePotensiSheet_(ss);
  }
  if (sheetName === BUMDES_SHEET_NAME_) {
    return ensureBumdesSheet_(ss);
  }
  var sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    initializeSheets(ss);
    sheet = ss.getSheetByName(sheetName);
  }
  if (sheetName === DIGIDES_CONFIG.SHEETS.SURAT) {
    ensureSuratWaColumns_(sheet);
  }
  return sheet;
}

/**
 * AUTO-MIGRASI AMAN SURAT: Menambahkan kolom No_WA (13) & Status_WA (14)
 */
function ensureSuratWaColumns_(sheet) {
  if (!sheet || sheet.getLastRow() === 0) return;
  var lastCol = sheet.getLastColumn();
  if (lastCol < 14) {
    var headers = sheet.getRange(1, 1, 1, Math.max(lastCol, 12)).getDisplayValues()[0];
    if (headers.length < 13 || !headers[12]) {
      sheet.getRange(1, 13).setValue('No_WA')
        .setBackground('#059669')
        .setFontColor('#FFFFFF')
        .setFontWeight('bold')
        .setHorizontalAlignment('center');
    }
    if (headers.length < 14 || !headers[13]) {
      sheet.getRange(1, 14).setValue('Status_WA')
        .setBackground('#059669')
        .setFontColor('#FFFFFF')
        .setFontWeight('bold')
        .setHorizontalAlignment('center');
    }
    SpreadsheetApp.flush();
  }
}

/**
 * AUTO-MIGRASI AMAN BANSOS: Membuat tab TB_BANSOS + header + 3 seed data
 */
function ensureBansosSheet_(ss) {
  var sheet = ss.getSheetByName(BANSOS_SHEET_NAME_);
  if (!sheet) {
    sheet = ss.insertSheet(BANSOS_SHEET_NAME_);
  }

  if (sheet.getLastRow() === 0) {
    var headers = [
      'ID_Bansos', 'NIK_Penerima', 'No_KK', 'Nama_Penerima', 'Dusun',
      'Program_Bantuan', 'Periode', 'Nominal', 'Status_Salur', 'Tgl_Salur',
      'File_URL', 'CreatedAt', 'UpdatedAt'
    ];
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.getRange(1, 1, 1, headers.length)
      .setBackground('#059669')
      .setFontColor('#FFFFFF')
      .setFontWeight('bold')
      .setHorizontalAlignment('center');
    sheet.setFrozenRows(1);

    var now = formatTimestampWIB_();
    var seedBansos = [
      [generateId('BNS'), "'NIKDEMO000000001", "'NIKDEMO000000002", 'Budi Santoso', 'Dusun Krajan', 'BLT Dana Desa (BLT-DD)', 'Triwulan I 2026', 900000, 'Tersalurkan', '15/03/2026', '', now, now],
      [generateId('BNS'), "'NIKDEMO000000003", "'NIKDEMO000000004", 'Hendra Wijaya', 'Dusun Timur', 'PKH (Program Keluarga Harapan)', 'Tahap I 2026', 750000, 'Tersalurkan', '20/03/2026', '', now, now],
      [generateId('BNS'), "'NIKDEMO000000005", "'NIKDEMO000000006", 'Slamet Riyadi', 'Dusun Selatan', 'BPNT / Sembako', 'Maret 2026', 200000, 'Terdaftar', '25/03/2026', '', now, now]
    ];
    sheet.getRange(2, 1, seedBansos.length, headers.length).setValues(seedBansos);
    SpreadsheetApp.flush();
  }
  return sheet;
}

/**
 * AUTO-MIGRASI AMAN BERITA DESA: Membuat tab TB_BERITA_DESA + header + 3 seed data
 */
function ensureBeritaSheet_(ss) {
  var sheet = ss.getSheetByName(BERITA_SHEET_NAME_);
  if (!sheet) {
    sheet = ss.insertSheet(BERITA_SHEET_NAME_);
  }

  if (sheet.getLastRow() === 0) {
    var headers = [
      'ID_Berita', 'Judul', 'Kategori', 'Ringkasan', 'Isi_Berita',
      'Penulis', 'Tgl_Publikasi', 'Status_Tayang', 'File_URL', 'CreatedAt', 'UpdatedAt'
    ];
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.getRange(1, 1, 1, headers.length)
      .setBackground('#059669')
      .setFontColor('#FFFFFF')
      .setFontWeight('bold')
      .setHorizontalAlignment('center');
    sheet.setFrozenRows(1);

    var now = formatTimestampWIB_();
    var today = formatDateWIB_();
    var seedBerita = [
      [
        generateId('BRT'),
        'Musyawarah Desa Penetapan RKPDes Tahun Anggaran 2026',
        'Kegiatan Desa',
        'Pemerintah Desa bersama BPD dan tokoh masyarakat menetapkan prioritas pembangunan desa tahun 2026.',
        'Bertempat di Pendopo Balai Desa, Musyawarah Desa menyepakati fokus pembangunan infrastruktur jalan poros dusun, ketahanan pangan, serta digitalisasi pelayanan surat warga.',
        'Sekretaris Desa',
        today,
        'Tayang',
        '',
        now,
        now
      ],
      [
        generateId('BRT'),
        'Jadwal Pelayanan Posyandu Balita & Lansia Bulan Ini',
        'Kesehatan',
        'Pemeriksaan kesehatan rutin balita, ibu hamil, dan lansia dilaksanakan serentak di 4 pos dusun.',
        'Warga diharapkan membawa buku KIA/KMS mulai pukul 08.00 WIB di Posyandu masing-masing dusun. Tersedia pemberian makanan tambahan (PMT) bergizi gratis.',
        'Kader Posyandu',
        today,
        'Tayang',
        '',
        now,
        now
      ],
      [
        generateId('BRT'),
        'Normalisasi Saluran Irigasi Sawah Blok Utara Selesai Dikerjakan',
        'Pembangunan',
        'Kerja bakti bersama Kelompok Tani berhasil memperlancar aliran air menuju 45 hektare lahan pertanian.',
        'Pengangkatan sedimen lumpur sepanjang 650 meter rampung dilakukan guna menyambut musim tanam serentak petani desa.',
        'Kaur Perencanaan',
        today,
        'Tayang',
        '',
        now,
        now
      ]
    ];
    sheet.getRange(2, 1, seedBerita.length, headers.length).setValues(seedBerita);
    SpreadsheetApp.flush();
  }
  return sheet;
}

/**
 * AUTO-MIGRASI AMAN GALERI POTENSI: Membuat tab TB_GALERI_POTENSI + header + 3 seed data
 */
function ensurePotensiSheet_(ss) {
  var sheet = ss.getSheetByName(POTENSI_SHEET_NAME_);
  if (!sheet) {
    sheet = ss.insertSheet(POTENSI_SHEET_NAME_);
  }

  if (sheet.getLastRow() === 0) {
    var headers = [
      'ID_Potensi', 'Nama_Potensi', 'Kategori', 'Lokasi', 'Deskripsi',
      'Kontak_Pengelola', 'Status_Tayang', 'File_URL', 'CreatedAt', 'UpdatedAt'
    ];
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.getRange(1, 1, 1, headers.length)
      .setBackground('#059669')
      .setFontColor('#FFFFFF')
      .setFontWeight('bold')
      .setHorizontalAlignment('center');
    sheet.setFrozenRows(1);

    var now = formatTimestampWIB_();
    var seedPotensi = [
      [
        generateId('PTN'),
        'Sentra Padi Organik & Lumbung Pangan Desa',
        'Pertanian & Perkebunan',
        'Blok Sawah Utara Dusun Krajan',
        'Hamparan sawah irigasi teknis seluas 120 hektare dengan produktivitas gabah unggulan dan pengelolaan pupuk organik mandiri oleh Gabungan Kelompok Tani.',
        '08xxxxxxxxxx',
        'Tayang',
        '',
        now,
        now
      ],
      [
        generateId('PTN'),
        'Agrowisata Edukasi Taman Tani & Kuliner Desa',
        'Wisata Alam',
        'Jalan Tengah Dusun Timur',
        'Area rekreasi keluarga bernuansa persawahan hijau yang dilengkapi saung kuliner tradisional, spot foto matahari terbenam, dan edukasi tanam sayuran.',
        '08xxxxxxxxxx',
        'Tayang',
        '',
        now,
        now
      ],
      [
        generateId('PTN'),
        'Sentra Kerajinan Anyaman Bambu & Batik Tulis',
        'Kerajinan Lokal',
        'RT 003/002 Dusun Barat',
        'Kelompok perajin ibu-ibu desa yang memproduksi besek hantaran, tudung saji modern, serta kain batik motif flora lokal bernilai jual tinggi.',
        '08xxxxxxxxxx',
        'Tayang',
        '',
        now,
        now
      ]
    ];
    sheet.getRange(2, 1, seedPotensi.length, headers.length).setValues(seedPotensi);
    SpreadsheetApp.flush();
  }
  return sheet;
}

/**
 * AUTO-MIGRASI AMAN PRODUK BUMDES: Membuat tab TB_PRODUK_BUMDES + header + 3 seed data
 */
function ensureBumdesSheet_(ss) {
  var sheet = ss.getSheetByName(BUMDES_SHEET_NAME_);
  if (!sheet) {
    sheet = ss.insertSheet(BUMDES_SHEET_NAME_);
  }

  if (sheet.getLastRow() === 0) {
    var headers = [
      'ID_Produk', 'Nama_Produk', 'Kategori', 'Harga', 'Satuan',
      'Stok', 'No_WA_Penjual', 'Deskripsi', 'Status_Produk', 'File_URL', 'CreatedAt', 'UpdatedAt'
    ];
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.getRange(1, 1, 1, headers.length)
      .setBackground('#059669')
      .setFontColor('#FFFFFF')
      .setFontWeight('bold')
      .setHorizontalAlignment('center');
    sheet.setFrozenRows(1);

    var now = formatTimestampWIB_();
    var seedBumdes = [
      [
        generateId('BMD'),
        'Beras Premium Pulen Kemasan 5 Kg',
        'Hasil Pertanian',
        72500,
        'Karung 5 Kg',
        45,
        "'08xxxxxxxxxx",
        'Beras segar hasil panen langsung petani desa, bersih tanpa pemutih dan tanpa pengawet.',
        'Tersedia',
        '',
        now,
        now
      ],
      [
        generateId('BMD'),
        'Kopi Robusta Sangrai Bubuk Asli 250 gr',
        'Kuliner & Olahan',
        35000,
        'Pouch 250 gr',
        30,
        "'08xxxxxxxxxx",
        'Biji kopi petik merah pilihan disangrai medium oleh unit usaha pengolahan pangan BUMDes.',
        'Tersedia',
        '',
        now,
        now
      ],
      [
        generateId('BMD'),
        'Pupuk Kompos Organik Matang 25 Kg',
        'Hasil Pertanian',
        25000,
        'Karung 25 Kg',
        80,
        "'08xxxxxxxxxx",
        'Pupuk organik fermentasi kaya unsur hara untuk menyuburkan tanah sawah, kebun, dan pekarangan.',
        'Tersedia',
        '',
        now,
        now
      ]
    ];
    sheet.getRange(2, 1, seedBumdes.length, headers.length).setValues(seedBumdes);
    SpreadsheetApp.flush();
  }
  return sheet;
}

function getSettingsMap_(ssOptional) {
  var sheet = getSheetSafe_(DIGIDES_CONFIG.SHEETS.SETTINGS, ssOptional);
  var rows = sheet.getDataRange().getDisplayValues();
  var map = {};
  for (var i = 1; i < rows.length; i++) {
    if (rows[i][0]) map[rows[i][0]] = rows[i][1];
  }
  return map;
}

/**
 * ULTRA-FAST PING: Menggunakan CacheService + PropertiesService (< 300ms)
 */
function pingServer() {
  try {
    var cache = CacheService.getScriptCache();
    var cachedDesa = cache.get('DIGIDES_CACHED_NAMA_DESA');
    if (!cachedDesa) {
      var props = PropertiesService.getScriptProperties();
      cachedDesa = props.getProperty('DIGIDES_NAMA_DESA') || 'Desa Nusantara Jaya';
      cache.put('DIGIDES_CACHED_NAMA_DESA', cachedDesa, 600);
    }
    return jsonResponse_(true, 'Koneksi server DIGIDES aktif.', {
      desa: cachedDesa,
      serverTime: formatTimestampWIB_()
    });
  } catch (err) {
    Logger.log('ERROR pingServer: ' + err.message);
    return jsonResponse_(false, 'Gagal terhubung ke server: ' + err.message);
  }
}

function getModuleMeta_(moduleName) {
  var map = {
    penduduk: {
      sheet: DIGIDES_CONFIG.SHEETS.PENDUDUK,
      prefix: 'PND',
      keys: ['id', 'nik', 'no_kk', 'nama_lengkap', 'jk', 'tgl_lahir', 'dusun', 'rt_rw', 'pekerjaan', 'status_hidup', 'created_at', 'updated_at']
    },
    surat: {
      sheet: DIGIDES_CONFIG.SHEETS.SURAT,
      prefix: 'SRT',
      keys: ['id', 'nomor_surat', 'nik_pemohon', 'nama_pemohon', 'jenis_surat', 'keperluan', 'tgl_pengajuan', 'status_surat', 'qr_token', 'file_url', 'created_at', 'updated_at', 'no_wa', 'status_wa']
    },
    apbdes: {
      sheet: DIGIDES_CONFIG.SHEETS.APBDES,
      prefix: 'APB',
      keys: ['id', 'tahun', 'jenis', 'bidang', 'uraian', 'pagu', 'realisasi', 'tgl_transaksi', 'created_at', 'updated_at']
    },
    bansos: {
      sheet: BANSOS_SHEET_NAME_,
      prefix: 'BNS',
      keys: ['id', 'nik_penerima', 'no_kk', 'nama_penerima', 'dusun', 'program_bantuan', 'periode', 'nominal', 'status_salur', 'tgl_salur', 'file_url', 'created_at', 'updated_at']
    },
    pengaduan: {
      sheet: DIGIDES_CONFIG.SHEETS.PENGADUAN,
      prefix: 'ADU',
      keys: ['id', 'kode_tiket', 'nama_pelapor', 'kategori', 'lokasi', 'deskripsi', 'tgl_lapor', 'status', 'tanggapan', 'file_url', 'created_at', 'updated_at']
    },
    berita: {
      sheet: BERITA_SHEET_NAME_,
      prefix: 'BRT',
      keys: ['id', 'judul', 'kategori', 'ringkasan', 'isi_berita', 'penulis', 'tgl_publikasi', 'status_tayang', 'file_url', 'created_at', 'updated_at']
    },
    potensi: {
      sheet: POTENSI_SHEET_NAME_,
      prefix: 'PTN',
      keys: ['id', 'nama_potensi', 'kategori', 'lokasi', 'deskripsi', 'kontak_pengelola', 'status_tayang', 'file_url', 'created_at', 'updated_at']
    },
    bumdes: {
      sheet: BUMDES_SHEET_NAME_,
      prefix: 'BMD',
      keys: ['id', 'nama_produk', 'kategori', 'harga', 'satuan', 'stok', 'no_wa_penjual', 'deskripsi', 'status_produk', 'file_url', 'created_at', 'updated_at']
    }
  };
  return map[moduleName] || null;
}

/**
 * ANTI-SILENT FAIL: Membaca seluruh tabel menggunakan getDataRange().getDisplayValues()
 */
function sheetToObjects_(sheetName, keys, ssOptional) {
  var sheet = getSheetSafe_(sheetName, ssOptional);
  if (sheet.getLastRow() <= 1) return [];
  var values = sheet.getDataRange().getDisplayValues();
  var list = [];

  for (var i = 1; i < values.length; i++) {
    var row = values[i];
    if (!row[0]) continue;
    var obj = {};
    for (var j = 0; j < keys.length; j++) {
      var val = row[j] !== undefined ? String(row[j]) : '';
      if (keys[j] === 'pagu' || keys[j] === 'realisasi' || keys[j] === 'nominal' || keys[j] === 'harga' || keys[j] === 'stok') {
        obj[keys[j]] = Number(val.replace(/[^0-9-]/g, '')) || 0;
      } else {
        obj[keys[j]] = val;
      }
    }
    list.push(obj);
  }
  return list.reverse();
}

// ============================================================================
// 2B. FONNTE WHATSAPP GATEWAY ENGINE (FITUR 1)
// ============================================================================

function normalizePhoneID_(rawPhone) {
  var digits = String(rawPhone || '').replace(/\D/g, '');
  if (!digits) return '';
  if (digits.indexOf('0') === 0) return '62' + digits.substring(1);
  if (digits.indexOf('8') === 0) return '62' + digits;
  return digits;
}

function buildSuratWaMessage_(suratObj, settingsMap) {
  var tpl = (settingsMap && settingsMap.WA_TEMPLATE_SELESAI)
    ? settingsMap.WA_TEMPLATE_SELESAI
    : DEFAULT_WA_TEMPLATE_SERVER_;
  var namaDesa = (settingsMap && settingsMap.NAMA_DESA)
    ? settingsMap.NAMA_DESA
    : 'Desa Nusantara Jaya';

  return String(tpl)
    .replace(/\{NAMA\}/g, String(suratObj.nama_pemohon || 'Warga'))
    .replace(/\{JENIS_SURAT\}/g, String(suratObj.jenis_surat || 'Surat Keterangan'))
    .replace(/\{NOMOR_SURAT\}/g, String(suratObj.nomor_surat || '-'))
    .replace(/\{DESA\}/g, String(namaDesa))
    .replace(/\{TANGGAL\}/g, String(suratObj.tgl_pengajuan || formatDateWIB_()))
    .replace(/\{QR_TOKEN\}/g, String(suratObj.qr_token || '-'));
}

function sendFonnteWhatsApp_(targetPhone, messageText, tokenOverride) {
  try {
    var cleanPhone = normalizePhoneID_(targetPhone);
    if (!cleanPhone || cleanPhone.length < 10) {
      return { success: false, target: cleanPhone, detail: 'Gagal: Nomor WA tidak valid.' };
    }

    var token = String(tokenOverride || '').trim();
    if (!token) {
      var settings = getSettingsMap_();
      token = String(settings.FONNTE_TOKEN || '').trim();
    }
    if (!token) {
      return { success: false, target: cleanPhone, detail: 'Gagal: Token Fonnte belum diisi di Pengaturan.' };
    }

    var options = {
      method: 'post',
      headers: {
        Authorization: token
      },
      payload: {
        target: cleanPhone,
        message: String(messageText || ''),
        countryCode: '62'
      },
      muteHttpExceptions: true
    };

    var response = UrlFetchApp.fetch('https://api.fonnte.com/send', options);
    var code = response.getResponseCode();
    var bodyText = response.getContentText();
    var parsed = {};
    try { parsed = JSON.parse(bodyText); } catch (e) {}

    if (code >= 200 && code < 300 && parsed && parsed.status === true) {
      return { success: true, target: cleanPhone, detail: 'Terkirim (' + formatTimestampWIB_() + ')' };
    }

    var reason = (parsed && (parsed.reason || parsed.detail))
      ? (parsed.reason || parsed.detail)
      : ('HTTP ' + code);
    return { success: false, target: cleanPhone, detail: 'Gagal: ' + reason };
  } catch (err) {
    Logger.log('ERROR sendFonnteWhatsApp_: ' + err.message);
    return { success: false, target: '', detail: 'Gagal: ' + err.message };
  }
}

function testFonnteConnection(targetPhone, tokenOverride) {
  try {
    var ss = getSpreadsheetOnce_();
    var settings = getSettingsMap_(ss);
    var namaDesa = settings.NAMA_DESA || 'DIGIDES';
    var msg = 'Halo! Ini adalah pesan uji coba koneksi *Fonnte WhatsApp Gateway* dari aplikasi *DIGIDES — ' + namaDesa + '*.\n\n' +
              'Waktu Server: ' + formatTimestampWIB_() + ' WIB\n' +
              'Status: *TERHUBUNG AKTIF* ✅';
    var res = sendFonnteWhatsApp_(targetPhone, msg, tokenOverride);
    if (res.success) {
      return jsonResponse_(true, 'Pesan uji coba WA berhasil dikirim ke ' + res.target + '!', res);
    }
    return jsonResponse_(false, 'Uji kirim WA gagal (' + res.detail + ')', res);
  } catch (err) {
    return jsonResponse_(false, 'Gagal menguji Fonnte API: ' + err.message);
  }
}

function sendManualSuratWa(suratId) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    var ss = getSpreadsheetOnce_();
    var sheet = getSheetSafe_(DIGIDES_CONFIG.SHEETS.SURAT, ss);
    var rows = sheet.getDataRange().getDisplayValues();
    var targetRowIndex = -1;
    var rowData = null;

    for (var i = 1; i < rows.length; i++) {
      if (rows[i][0] === suratId) {
        targetRowIndex = i + 1;
        rowData = rows[i];
        break;
      }
    }
    if (targetRowIndex === -1) return jsonResponse_(false, 'Data surat tidak ditemukan.');

    var noWa = String(rowData[12] || '').trim();
    if (!noWa) return jsonResponse_(false, 'Nomor WhatsApp pemohon belum diisi pada surat ini.');

    var settings = getSettingsMap_(ss);
    var suratObj = {
      nomor_surat: rowData[1],
      nama_pemohon: rowData[3],
      jenis_surat: rowData[4],
      tgl_pengajuan: rowData[6],
      qr_token: rowData[8]
    };
    var pesan = buildSuratWaMessage_(suratObj, settings);
    var waRes = sendFonnteWhatsApp_(noWa, pesan, settings.FONNTE_TOKEN);

    sheet.getRange(targetRowIndex, 14).setValue(waRes.detail);
    sheet.getRange(targetRowIndex, 12).setValue(formatTimestampWIB_());
    SpreadsheetApp.flush();

    if (waRes.success) {
      return jsonResponse_(true, 'Notifikasi WhatsApp terkirim ke ' + waRes.target + '!', waRes);
    }
    return jsonResponse_(false, 'Gagal mengirim WA (' + waRes.detail + ')', waRes);
  } catch (err) {
    Logger.log('ERROR sendManualSuratWa: ' + err.message);
    return jsonResponse_(false, 'Terjadi kesalahan saat mengirim WA: ' + err.message);
  } finally {
    lock.releaseLock();
  }
}

// ============================================================================
// 2C. BANSOS ANTI-DUPLIKASI NIK & VALIDASI PENDUDUK ENGINE (FITUR 2)
// ============================================================================

function validateBansosEligibility_(ss, nikRaw, programRaw, periodeRaw, excludeId) {
  var nik = String(nikRaw || '').replace(/\D/g, '');
  var program = String(programRaw || '').trim();
  var periode = String(periodeRaw || '').trim();

  if (!/^\d{16}$/.test(nik)) {
    return { valid: false, code: 'INVALID_NIK', message: 'NIK penerima Bansos wajib tepat 16 digit angka.' };
  }
  if (!program || !periode) {
    return { valid: false, code: 'INCOMPLETE_DATA', message: 'Program Bantuan dan Periode wajib diisi.' };
  }

  var pSheet = getSheetSafe_(DIGIDES_CONFIG.SHEETS.PENDUDUK, ss);
  var pRows = pSheet.getDataRange().getDisplayValues();
  var warga = null;

  for (var i = 1; i < pRows.length; i++) {
    if (String(pRows[i][1] || '').replace(/\D/g, '') === nik) {
      warga = {
        id: pRows[i][0],
        nik: nik,
        no_kk: String(pRows[i][2] || '').replace(/\D/g, ''),
        nama_lengkap: String(pRows[i][3] || '').trim(),
        jk: String(pRows[i][4] || '').trim(),
        tgl_lahir: String(pRows[i][5] || '').trim(),
        dusun: String(pRows[i][6] || '').trim(),
        rt_rw: String(pRows[i][7] || '').trim(),
        pekerjaan: String(pRows[i][8] || '').trim(),
        status_hidup: String(pRows[i][9] || '').trim()
      };
      break;
    }
  }

  if (!warga) {
    return {
      valid: false,
      code: 'NIK_NOT_FOUND',
      message: 'Ditolak: NIK ' + nik + ' tidak ditemukan di Buku Induk Penduduk! Daftarkan penduduk terlebih dahulu.'
    };
  }

  if (warga.status_hidup !== 'Hidup') {
    return {
      valid: false,
      code: 'RESIDENT_INACTIVE',
      message: 'Ditolak: Penduduk atas nama ' + warga.nama_lengkap + ' berstatus "' + warga.status_hidup + '" (tidak memenuhi syarat Bansos).',
      warga: warga
    };
  }

  var bSheet = getSheetSafe_(BANSOS_SHEET_NAME_, ss);
  var bRows = bSheet.getDataRange().getDisplayValues();
  var progUpper = program.toUpperCase();
  var periodeLower = periode.toLowerCase();
  var isInputBlt = progUpper.indexOf('BLT') !== -1;
  var isInputPkhBpnt = progUpper.indexOf('PKH') !== -1 || progUpper.indexOf('BPNT') !== -1;

  for (var j = 1; j < bRows.length; j++) {
    var rowId = String(bRows[j][0] || '').trim();
    if (!rowId || (excludeId && rowId === excludeId)) continue;

    var bNik = String(bRows[j][1] || '').replace(/\D/g, '');
    var bKk = String(bRows[j][2] || '').replace(/\D/g, '');
    var bNama = String(bRows[j][3] || '').trim();
    var bProg = String(bRows[j][5] || '').trim();
    var bPeriode = String(bRows[j][6] || '').trim();
    var bStatus = String(bRows[j][8] || '').trim();

    if (bStatus === 'Ditolak' || bStatus === 'Dibatalkan') continue;

    var bProgUpper = bProg.toUpperCase();
    var bPeriodeLower = bPeriode.toLowerCase();
    var isExistBlt = bProgUpper.indexOf('BLT') !== -1;
    var isExistPkhBpnt = bProgUpper.indexOf('PKH') !== -1 || bProgUpper.indexOf('BPNT') !== -1;

    if (bNik === nik && bProgUpper === progUpper && bPeriodeLower === periodeLower) {
      return {
        valid: false,
        code: 'DUPLICATE_EXACT',
        message: 'ANTI-DUPLIKASI NIK: ' + warga.nama_lengkap + ' (' + nik + ') sudah terdaftar pada ' + bProg + ' periode ' + bPeriode + '!',
        warga: warga
      };
    }

    if (bNik === nik && ((isInputBlt && isExistPkhBpnt) || (isInputPkhBpnt && isExistBlt))) {
      return {
        valid: false,
        code: 'OVERLAP_PROGRAM',
        message: 'PENERIMA GANDA TERDETEKSI: ' + warga.nama_lengkap + ' sudah terdaftar aktif di ' + bProg + ' (' + bPeriode + '). Penerima BLT-DD dilarang merangkap PKH/BPNT!',
        warga: warga
      };
    }

    if (isInputBlt && isExistBlt && warga.no_kk && bKk === warga.no_kk && bNik !== nik && bPeriodeLower === periodeLower) {
      return {
        valid: false,
        code: 'DUPLICATE_KK_BLT',
        message: 'ANTI-GANDA 1 KK: Anggota keluarga dalam No. KK ' + warga.no_kk + ' atas nama ' + bNama + ' sudah menerima BLT-DD pada periode ' + bPeriode + '!',
        warga: warga
      };
    }
  }

  return {
    valid: true,
    code: 'ELIGIBLE',
    message: 'NIK tervalidasi aktif & bebas duplikasi penerima Bansos.',
    warga: warga
  };
}

function checkBansosNik(nik, program, periode, excludeId) {
  try {
    var ss = getSpreadsheetOnce_();
    var result = validateBansosEligibility_(ss, nik, program, periode, excludeId || '');
    return jsonResponse_(result.valid, result.message, result);
  } catch (err) {
    return jsonResponse_(false, 'Gagal memvalidasi NIK Bansos: ' + err.message);
  }
}

// ============================================================================
// 3. AUTHENTICATION ENDPOINTS
// ============================================================================

function login(username, password) {
  try {
    var u = String(username || '').trim();
    var p = String(password || '').trim();
    if (!u || !p) return jsonResponse_(false, 'Username dan password wajib diisi.');

    var ss = getSpreadsheetOnce_();
    var sheet = getSheetSafe_(DIGIDES_CONFIG.SHEETS.USERS, ss);
    if (sheet.getLastRow() <= 1) {
      createDefaultAdmin(ss);
      SpreadsheetApp.flush();
    }

    var rows = sheet.getDataRange().getDisplayValues();
    for (var i = 1; i < rows.length; i++) {
      if (rows[i][1] === u && rows[i][2] === p) {
        if (rows[i][6] !== 'Aktif') {
          return jsonResponse_(false, 'Akun pengguna berstatus nonaktif.');
        }
        var token = generateId('SES');
        CacheService.getScriptCache().put(token, JSON.stringify({ id: rows[i][0], username: rows[i][1], role: rows[i][5] }), 21600);
        return jsonResponse_(true, 'Selamat datang, ' + rows[i][3] + '!', {
          id: rows[i][0],
          username: rows[i][1],
          nama_lengkap: rows[i][3],
          jabatan: rows[i][4],
          role: rows[i][5],
          token: token
        });
      }
    }
    return jsonResponse_(false, 'Username atau password tidak sesuai.');
  } catch (err) {
    Logger.log('ERROR login: ' + err.message);
    return jsonResponse_(false, 'Terjadi kesalahan saat proses login: ' + err.message);
  }
}

function logout(token) {
  try {
    if (token) CacheService.getScriptCache().remove(String(token));
    return jsonResponse_(true, 'Sesi berhasil dihapus.');
  } catch (err) {
    return jsonResponse_(false, err.message);
  }
}

function checkSession(token) {
  try {
    if (!token) return jsonResponse_(false, 'Token sesi kosong.');
    var raw = CacheService.getScriptCache().get(String(token));
    if (!raw) return jsonResponse_(false, 'Sesi telah kedaluwarsa.');
    return jsonResponse_(true, 'Sesi aktif.', JSON.parse(raw));
  } catch (err) {
    return jsonResponse_(false, err.message);
  }
}

// ============================================================================
// 4. DASHBOARD & ANALYTICS ENDPOINTS
// ============================================================================

function getDashboardData() {
  try {
    var ss = getSpreadsheetOnce_();
    var settingsObj = getSettingsMap_(ss);

    if (settingsObj.NAMA_DESA) {
      PropertiesService.getScriptProperties().setProperty('DIGIDES_NAMA_DESA', String(settingsObj.NAMA_DESA));
      CacheService.getScriptCache().put('DIGIDES_CACHED_NAMA_DESA', String(settingsObj.NAMA_DESA), 600);
    }

    var data = {
      penduduk: sheetToObjects_(DIGIDES_CONFIG.SHEETS.PENDUDUK, getModuleMeta_('penduduk').keys, ss),
      surat: sheetToObjects_(DIGIDES_CONFIG.SHEETS.SURAT, getModuleMeta_('surat').keys, ss),
      apbdes: sheetToObjects_(DIGIDES_CONFIG.SHEETS.APBDES, getModuleMeta_('apbdes').keys, ss),
      bansos: sheetToObjects_(BANSOS_SHEET_NAME_, getModuleMeta_('bansos').keys, ss),
      pengaduan: sheetToObjects_(DIGIDES_CONFIG.SHEETS.PENGADUAN, getModuleMeta_('pengaduan').keys, ss),
      berita: sheetToObjects_(BERITA_SHEET_NAME_, getModuleMeta_('berita').keys, ss),
      potensi: sheetToObjects_(POTENSI_SHEET_NAME_, getModuleMeta_('potensi').keys, ss),
      bumdes: sheetToObjects_(BUMDES_SHEET_NAME_, getModuleMeta_('bumdes').keys, ss),
      settings: settingsObj
    };
    return jsonResponse_(true, 'Seluruh data dashboard berhasil dimuat.', data);
  } catch (err) {
    Logger.log('ERROR getDashboardData: ' + err.message);
    return jsonResponse_(false, 'Gagal memuat data dashboard: ' + err.message);
  }
}

function getStatistics() {
  try {
    var dash = getDashboardData();
    if (!dash.success) return dash;
    var d = dash.data;
    var belanja = d.apbdes.filter(function(x) { return x.jenis === 'Belanja'; });
    var totalPagu = belanja.reduce(function(acc, r) { return acc + (Number(r.pagu) || 0); }, 0);
    var totalRealisasi = belanja.reduce(function(acc, r) { return acc + (Number(r.realisasi) || 0); }, 0);
    var totalBansosNominal = d.bansos.reduce(function(acc, r) { return acc + (Number(r.nominal) || 0); }, 0);

    return jsonResponse_(true, 'Statistik berhasil dihitung.', {
      totalPenduduk: d.penduduk.length,
      totalSurat: d.surat.length,
      totalBansos: d.bansos.length,
      totalBansosNominal: totalBansosNominal,
      totalPengaduan: d.pengaduan.length,
      totalBerita: d.berita.length,
      totalPotensi: d.potensi.length,
      totalBumdes: d.bumdes.length,
      totalPaguBelanja: totalPagu,
      totalRealisasiBelanja: totalRealisasi
    });
  } catch (err) {
    return jsonResponse_(false, err.message);
  }
}

// ============================================================================
// 5. CRUD ENGINE DENGAN LOCKSERVICE, FLUSH, AUTO-WA & ANTI-DUPLIKASI BANSOS
// ============================================================================

function readData(moduleName) {
  try {
    var meta = getModuleMeta_(moduleName);
    if (!meta) return jsonResponse_(false, 'Modul tidak dikenali: ' + moduleName);
    var ss = getSpreadsheetOnce_();
    var rows = sheetToObjects_(meta.sheet, meta.keys, ss);
    return jsonResponse_(true, 'Data berhasil dibaca.', rows);
  } catch (err) {
    return jsonResponse_(false, 'Gagal membaca data: ' + err.message);
  }
}

function createData(moduleName, payload) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    var meta = getModuleMeta_(moduleName);
    if (!meta) return jsonResponse_(false, 'Modul tidak dikenali: ' + moduleName);

    var ss = getSpreadsheetOnce_();
    var sheet = getSheetSafe_(meta.sheet, ss);
    var existing = sheet.getDataRange().getDisplayValues();
    var now = formatTimestampWIB_();
    var id = generateId(meta.prefix);
    var rowArray = [];
    var extraMessage = '';

    if (moduleName === 'penduduk') {
      var nikClean = String(payload.nik || '').trim();
      if (!/^\d{16}$/.test(nikClean)) return jsonResponse_(false, 'NIK wajib 16 digit angka.');
      for (var i = 1; i < existing.length; i++) {
        if (String(existing[i][1]).trim() === nikClean) {
          return jsonResponse_(false, 'NIK ' + nikClean + ' sudah terdaftar di Buku Induk Penduduk!');
        }
      }
      rowArray = [
        id, "'" + nikClean, "'" + String(payload.no_kk || '').trim(),
        payload.nama_lengkap || '', payload.jk || 'Laki-laki', payload.tgl_lahir || '',
        payload.dusun || '', payload.rt_rw || '', payload.pekerjaan || '',
        payload.status_hidup || 'Hidup', now, now
      ];
    } else if (moduleName === 'surat') {
      var nomor = '470/' + ('000' + existing.length).slice(-3) + '/DS/' + new Date().getFullYear();
      var qrToken = generateQRCode(id);
      var noWaRaw = String(payload.no_wa || '').trim();
      var statusSurat = payload.status_surat || 'Menunggu';
      var statusWa = noWaRaw ? 'Belum' : '-';

      if (statusSurat === 'Selesai' && noWaRaw) {
        var settings = getSettingsMap_(ss);
        if ((settings.WA_AUTO_ENABLED || 'Aktif') === 'Aktif' && settings.FONNTE_TOKEN) {
          var pesan = buildSuratWaMessage_({
            nomor_surat: nomor,
            nama_pemohon: payload.nama_pemohon || '',
            jenis_surat: payload.jenis_surat || '',
            tgl_pengajuan: payload.tgl_pengajuan || formatDateWIB_(),
            qr_token: qrToken
          }, settings);
          var waRes = sendFonnteWhatsApp_(noWaRaw, pesan, settings.FONNTE_TOKEN);
          statusWa = waRes.detail;
          extraMessage = waRes.success
            ? ' & Notifikasi WA otomatis terkirim ke ' + waRes.target + '!'
            : ' (WA: ' + waRes.detail + ')';
        }
      }

      rowArray = [
        id, nomor, "'" + String(payload.nik_pemohon || '').trim(),
        payload.nama_pemohon || '', payload.jenis_surat || '', payload.keperluan || '',
        payload.tgl_pengajuan || formatDateWIB_(), statusSurat,
        qrToken, payload.file_url || '', now, now,
        noWaRaw ? "'" + noWaRaw : '', statusWa
      ];
    } else if (moduleName === 'apbdes') {
      rowArray = [
        id, String(payload.tahun || new Date().getFullYear()), payload.jenis || 'Belanja',
        payload.bidang || '', payload.uraian || '', Number(payload.pagu) || 0,
        Number(payload.realisasi) || 0, payload.tgl_transaksi || formatDateWIB_(), now, now
      ];
    } else if (moduleName === 'bansos') {
      var check = validateBansosEligibility_(ss, payload.nik_penerima, payload.program_bantuan, payload.periode, '');
      if (!check.valid) {
        return jsonResponse_(false, check.message);
      }
      var nominalVal = Number(payload.nominal) || 0;
      if (nominalVal <= 0) {
        return jsonResponse_(false, 'Nominal bantuan harus lebih besar dari Rp0.');
      }
      rowArray = [
        id,
        "'" + check.warga.nik,
        "'" + (check.warga.no_kk || String(payload.no_kk || '').trim()),
        payload.nama_penerima || check.warga.nama_lengkap,
        payload.dusun || check.warga.dusun,
        String(payload.program_bantuan || '').trim(),
        String(payload.periode || '').trim(),
        nominalVal,
        payload.status_salur || 'Terdaftar',
        payload.tgl_salur || formatDateWIB_(),
        payload.file_url || '',
        now,
        now
      ];
      extraMessage = ' (Terverifikasi Anti-Duplikasi NIK)';
    } else if (moduleName === 'pengaduan') {
      var tiket = 'TKT-' + new Date().getFullYear() + '-' + ('000' + existing.length).slice(-3);
      rowArray = [
        id, tiket, payload.nama_pelapor || '', payload.kategori || '', payload.lokasi || '',
        payload.deskripsi || '', payload.tgl_lapor || formatDateWIB_(),
        payload.status || 'Menunggu', payload.tanggapan || '', payload.file_url || '', now, now
      ];
    } else if (moduleName === 'berita') {
      if (!String(payload.judul || '').trim()) return jsonResponse_(false, 'Judul berita wajib diisi.');
      rowArray = [
        id,
        String(payload.judul || '').trim(),
        String(payload.kategori || 'Kegiatan Desa').trim(),
        String(payload.ringkasan || '').trim(),
        String(payload.isi_berita || '').trim(),
        String(payload.penulis || 'Admin Desa').trim(),
        String(payload.tgl_publikasi || formatDateWIB_()).trim(),
        String(payload.status_tayang || 'Tayang').trim(),
        payload.file_url || '',
        now,
        now
      ];
    } else if (moduleName === 'potensi') {
      if (!String(payload.nama_potensi || '').trim()) return jsonResponse_(false, 'Nama potensi desa wajib diisi.');
      var kontakPotensi = String(payload.kontak_pengelola || '').trim();
      rowArray = [
        id,
        String(payload.nama_potensi || '').trim(),
        String(payload.kategori || 'Wisata Alam').trim(),
        String(payload.lokasi || '').trim(),
        String(payload.deskripsi || '').trim(),
        kontakPotensi ? "'" + kontakPotensi : '',
        String(payload.status_tayang || 'Tayang').trim(),
        payload.file_url || '',
        now,
        now
      ];
    } else if (moduleName === 'bumdes') {
      if (!String(payload.nama_produk || '').trim()) return jsonResponse_(false, 'Nama produk BUMDes wajib diisi.');
      var hargaBaru = Number(payload.harga) || 0;
      var stokBaru = Number(payload.stok) || 0;
      if (hargaBaru < 0 || stokBaru < 0) return jsonResponse_(false, 'Harga dan stok produk tidak boleh bernilai negatif.');
      var waPenjual = String(payload.no_wa_penjual || '').trim();
      rowArray = [
        id,
        String(payload.nama_produk || '').trim(),
        String(payload.kategori || 'Hasil Pertanian').trim(),
        hargaBaru,
        String(payload.satuan || 'Pcs').trim(),
        stokBaru,
        waPenjual ? "'" + waPenjual : '',
        String(payload.deskripsi || '').trim(),
        String(payload.status_produk || 'Tersedia').trim(),
        payload.file_url || '',
        now,
        now
      ];
    }

    sheet.appendRow(rowArray);
    SpreadsheetApp.flush();
    return jsonResponse_(true, 'Data baru berhasil disimpan ke Google Sheets' + extraMessage, { id: id });
  } catch (err) {
    Logger.log('ERROR createData: ' + err.message);
    return jsonResponse_(false, 'Gagal menambah data: ' + err.message);
  } finally {
    lock.releaseLock();
  }
}

function updateData(moduleName, id, payload) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    var meta = getModuleMeta_(moduleName);
    if (!meta) return jsonResponse_(false, 'Modul tidak dikenali.');

    var ss = getSpreadsheetOnce_();
    var sheet = getSheetSafe_(meta.sheet, ss);
    var rows = sheet.getDataRange().getDisplayValues();
    var targetRowIndex = -1;
    var oldRow = null;

    for (var i = 1; i < rows.length; i++) {
      if (rows[i][0] === id) {
        targetRowIndex = i + 1;
        oldRow = rows[i];
        break;
      }
    }
    if (targetRowIndex === -1) return jsonResponse_(false, 'Data dengan ID ' + id + ' tidak ditemukan.');

    var now = formatTimestampWIB_();
    var updatedRow = [];
    var extraMessage = '';

    if (moduleName === 'penduduk') {
      updatedRow = [
        id, "'" + String(payload.nik || oldRow[1]).trim(), "'" + String(payload.no_kk || oldRow[2]).trim(),
        payload.nama_lengkap || oldRow[3], payload.jk || oldRow[4], payload.tgl_lahir || oldRow[5],
        payload.dusun || oldRow[6], payload.rt_rw || oldRow[7], payload.pekerjaan || oldRow[8],
        payload.status_hidup || oldRow[9], oldRow[10], now
      ];
    } else if (moduleName === 'surat') {
      var oldStatusSurat = String(oldRow[7] || '').trim();
      var newStatusSurat = String(payload.status_surat || oldStatusSurat).trim();
      var oldNoWa = String(oldRow[12] || '').trim();
      var newNoWa = payload.no_wa !== undefined ? String(payload.no_wa || '').trim() : oldNoWa;
      var oldStatusWa = String(oldRow[13] || '').trim();
      var newStatusWa = oldStatusWa || (newNoWa ? 'Belum' : '-');

      var becameDone = (newStatusSurat === 'Selesai') && (oldStatusSurat !== 'Selesai' || oldStatusWa.indexOf('Terkirim') !== 0);
      if (becameDone && newNoWa) {
        var settings = getSettingsMap_(ss);
        if ((settings.WA_AUTO_ENABLED || 'Aktif') === 'Aktif' && settings.FONNTE_TOKEN) {
          var pesan = buildSuratWaMessage_({
            nomor_surat: oldRow[1],
            nama_pemohon: payload.nama_pemohon || oldRow[3],
            jenis_surat: payload.jenis_surat || oldRow[4],
            tgl_pengajuan: payload.tgl_pengajuan || oldRow[6],
            qr_token: oldRow[8]
          }, settings);
          var waRes = sendFonnteWhatsApp_(newNoWa, pesan, settings.FONNTE_TOKEN);
          newStatusWa = waRes.detail;
          extraMessage = waRes.success
            ? ' & Notifikasi WA otomatis terkirim ke ' + waRes.target + '!'
            : ' (WA: ' + waRes.detail + ')';
        }
      }

      updatedRow = [
        id, oldRow[1], "'" + String(payload.nik_pemohon || oldRow[2]).trim(),
        payload.nama_pemohon || oldRow[3], payload.jenis_surat || oldRow[4], payload.keperluan || oldRow[5],
        payload.tgl_pengajuan || oldRow[6], newStatusSurat, oldRow[8],
        payload.file_url || oldRow[9], oldRow[10], now,
        newNoWa ? "'" + newNoWa : '', newStatusWa
      ];
    } else if (moduleName === 'apbdes') {
      updatedRow = [
        id, String(payload.tahun || oldRow[1]), payload.jenis || oldRow[2],
        payload.bidang || oldRow[3], payload.uraian || oldRow[4], Number(payload.pagu) || 0,
        Number(payload.realisasi) || 0, payload.tgl_transaksi || oldRow[7], oldRow[8], now
      ];
    } else if (moduleName === 'bansos') {
      var targetNik = String(payload.nik_penerima || oldRow[1]).trim();
      var targetProg = String(payload.program_bantuan || oldRow[5]).trim();
      var targetPeriode = String(payload.periode || oldRow[6]).trim();
      var targetStatus = String(payload.status_salur || oldRow[8]).trim();

      var checkUpd = validateBansosEligibility_(ss, targetNik, targetProg, targetPeriode, id);
      if (targetStatus !== 'Dibatalkan' && targetStatus !== 'Ditolak' && !checkUpd.valid) {
        return jsonResponse_(false, checkUpd.message);
      }

      var nominalUpd = Number(payload.nominal !== undefined ? payload.nominal : oldRow[7]) || 0;
      if (nominalUpd <= 0) {
        return jsonResponse_(false, 'Nominal bantuan harus lebih besar dari Rp0.');
      }

      updatedRow = [
        id,
        "'" + (checkUpd.warga ? checkUpd.warga.nik : targetNik.replace(/\D/g, '')),
        "'" + (checkUpd.warga ? checkUpd.warga.no_kk : String(oldRow[2] || '').replace(/\D/g, '')),
        payload.nama_penerima || (checkUpd.warga ? checkUpd.warga.nama_lengkap : oldRow[3]),
        payload.dusun || (checkUpd.warga ? checkUpd.warga.dusun : oldRow[4]),
        targetProg,
        targetPeriode,
        nominalUpd,
        targetStatus,
        payload.tgl_salur || oldRow[9],
        payload.file_url || oldRow[10],
        oldRow[11],
        now
      ];
    } else if (moduleName === 'pengaduan') {
      updatedRow = [
        id, oldRow[1], payload.nama_pelapor || oldRow[2], payload.kategori || oldRow[3],
        payload.lokasi || oldRow[4], payload.deskripsi || oldRow[5], payload.tgl_lapor || oldRow[6],
        payload.status || oldRow[7], payload.tanggapan !== undefined ? payload.tanggapan : oldRow[8],
        payload.file_url || oldRow[9], oldRow[10], now
      ];
    } else if (moduleName === 'berita') {
      updatedRow = [
        id,
        String(payload.judul || oldRow[1]).trim(),
        String(payload.kategori || oldRow[2]).trim(),
        payload.ringkasan !== undefined ? String(payload.ringkasan).trim() : oldRow[3],
        payload.isi_berita !== undefined ? String(payload.isi_berita).trim() : oldRow[4],
        String(payload.penulis || oldRow[5]).trim(),
        String(payload.tgl_publikasi || oldRow[6]).trim(),
        String(payload.status_tayang || oldRow[7]).trim(),
        payload.file_url || oldRow[8],
        oldRow[9],
        now
      ];
    } else if (moduleName === 'potensi') {
      var kontakUpd = payload.kontak_pengelola !== undefined ? String(payload.kontak_pengelola || '').trim() : String(oldRow[5] || '').trim();
      updatedRow = [
        id,
        String(payload.nama_potensi || oldRow[1]).trim(),
        String(payload.kategori || oldRow[2]).trim(),
        String(payload.lokasi || oldRow[3]).trim(),
        payload.deskripsi !== undefined ? String(payload.deskripsi).trim() : oldRow[4],
        kontakUpd ? "'" + kontakUpd : '',
        String(payload.status_tayang || oldRow[6]).trim(),
        payload.file_url || oldRow[7],
        oldRow[8],
        now
      ];
    } else if (moduleName === 'bumdes') {
      var hargaUpd = Number(payload.harga !== undefined ? payload.harga : oldRow[3]) || 0;
      var stokUpd = Number(payload.stok !== undefined ? payload.stok : oldRow[5]) || 0;
      if (hargaUpd < 0 || stokUpd < 0) return jsonResponse_(false, 'Harga dan stok produk tidak boleh bernilai negatif.');
      var waPenjualUpd = payload.no_wa_penjual !== undefined ? String(payload.no_wa_penjual || '').trim() : String(oldRow[6] || '').trim();
      updatedRow = [
        id,
        String(payload.nama_produk || oldRow[1]).trim(),
        String(payload.kategori || oldRow[2]).trim(),
        hargaUpd,
        String(payload.satuan || oldRow[4]).trim(),
        stokUpd,
        waPenjualUpd ? "'" + waPenjualUpd : '',
        payload.deskripsi !== undefined ? String(payload.deskripsi).trim() : oldRow[7],
        String(payload.status_produk || oldRow[8]).trim(),
        payload.file_url || oldRow[9],
        oldRow[10],
        now
      ];
    }

    sheet.getRange(targetRowIndex, 1, 1, updatedRow.length).setValues([updatedRow]);
    SpreadsheetApp.flush();
    return jsonResponse_(true, 'Perubahan data berhasil disimpan' + extraMessage, { id: id });
  } catch (err) {
    Logger.log('ERROR updateData: ' + err.message);
    return jsonResponse_(false, 'Gagal memperbarui data: ' + err.message);
  } finally {
    lock.releaseLock();
  }
}

function deleteData(moduleName, id) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    var meta = getModuleMeta_(moduleName);
    if (!meta) return jsonResponse_(false, 'Modul tidak dikenali.');

    var ss = getSpreadsheetOnce_();
    var sheet = getSheetSafe_(meta.sheet, ss);
    var rows = sheet.getDataRange().getDisplayValues();
    var targetRowIndex = -1;
    var targetNik = '';

    for (var i = 1; i < rows.length; i++) {
      if (rows[i][0] === id) {
        targetRowIndex = i + 1;
        targetNik = String(rows[i][1] || '').replace(/\D/g, '');
        break;
      }
    }
    if (targetRowIndex === -1) return jsonResponse_(false, 'Data tidak ditemukan.');

    if (moduleName === 'penduduk' && targetNik) {
      var suratSheet = getSheetSafe_(DIGIDES_CONFIG.SHEETS.SURAT, ss);
      var suratRows = suratSheet.getDataRange().getDisplayValues();
      for (var s = 1; s < suratRows.length; s++) {
        if (String(suratRows[s][2] || '').replace(/\D/g, '') === targetNik) {
          return jsonResponse_(false, 'Gagal hapus: Penduduk ber-NIK ' + targetNik + ' masih terhubung pada arsip Surat Layanan.');
        }
      }

      var bansosSheet = getSheetSafe_(BANSOS_SHEET_NAME_, ss);
      var bansosRows = bansosSheet.getDataRange().getDisplayValues();
      for (var b = 1; b < bansosRows.length; b++) {
        if (String(bansosRows[b][1] || '').replace(/\D/g, '') === targetNik) {
          return jsonResponse_(false, 'Gagal hapus: Penduduk ber-NIK ' + targetNik + ' masih tercatat pada data Bantuan Sosial (' + bansosRows[b][5] + ').');
        }
      }
    }

    sheet.deleteRow(targetRowIndex);
    SpreadsheetApp.flush();
    return jsonResponse_(true, 'Data berhasil dihapus permanen.', { id: id });
  } catch (err) {
    Logger.log('ERROR deleteData: ' + err.message);
    return jsonResponse_(false, 'Gagal menghapus data: ' + err.message);
  } finally {
    lock.releaseLock();
  }
}

// ============================================================================
// 6. SETTINGS, BULK IMPORT, DRIVE UPLOAD & UTILITIES
// ============================================================================

function saveSettings(settingsObj) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    var ss = getSpreadsheetOnce_();
    var sheet = getSheetSafe_(DIGIDES_CONFIG.SHEETS.SETTINGS, ss);
    var rows = sheet.getDataRange().getDisplayValues();
    var now = formatTimestampWIB_();

    Object.keys(settingsObj || {}).forEach(function(key) {
      var found = false;
      for (var i = 1; i < rows.length; i++) {
        if (rows[i][0] === key) {
          sheet.getRange(i + 1, 2).setValue(settingsObj[key]);
          sheet.getRange(i + 1, 4).setValue(now);
          found = true;
          break;
        }
      }
      if (!found) {
        sheet.appendRow([key, settingsObj[key], 'Konfigurasi Sistem', now]);
      }
    });

    if (settingsObj && settingsObj.NAMA_DESA) {
      PropertiesService.getScriptProperties().setProperty('DIGIDES_NAMA_DESA', String(settingsObj.NAMA_DESA));
      CacheService.getScriptCache().put('DIGIDES_CACHED_NAMA_DESA', String(settingsObj.NAMA_DESA), 600);
    }

    SpreadsheetApp.flush();
    return jsonResponse_(true, 'Profil desa & konfigurasi WhatsApp berhasil diperbarui.', settingsObj);
  } catch (err) {
    return jsonResponse_(false, 'Gagal menyimpan pengaturan: ' + err.message);
  } finally {
    lock.releaseLock();
  }
}

function importBulkData(moduleName, rowsArray) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    if (moduleName !== 'penduduk' || !Array.isArray(rowsArray)) {
      return jsonResponse_(false, 'Import massal saat ini hanya mendukung modul Penduduk.');
    }
    var ss = getSpreadsheetOnce_();
    var sheet = getSheetSafe_(DIGIDES_CONFIG.SHEETS.PENDUDUK, ss);
    var existing = sheet.getDataRange().getDisplayValues();
    var existingNiks = {};
    for (var i = 1; i < existing.length; i++) {
      existingNiks[String(existing[i][1]).trim()] = true;
    }

    var now = formatTimestampWIB_();
    var batchRows = [];
    rowsArray.forEach(function(item) {
      var nik = String(item.nik || '').trim();
      if (/^\d{16}$/.test(nik) && !existingNiks[nik]) {
        existingNiks[nik] = true;
        batchRows.push([
          generateId('PND'), "'" + nik, "'" + String(item.no_kk || '').trim(),
          item.nama_lengkap || '', item.jk || 'Laki-laki', item.tgl_lahir || '01/01/1990',
          item.dusun || 'Dusun Krajan', item.rt_rw || '001/001', item.pekerjaan || 'Wiraswasta',
          item.status_hidup || 'Hidup', now, now
        ]);
      }
    });

    if (batchRows.length > 0) {
      sheet.getRange(sheet.getLastRow() + 1, 1, batchRows.length, 12).setValues(batchRows);
      SpreadsheetApp.flush();
    }
    return jsonResponse_(true, batchRows.length + ' data penduduk baru berhasil diimpor.', { added: batchRows.length });
  } catch (err) {
    return jsonResponse_(false, 'Gagal mengimpor data: ' + err.message);
  } finally {
    lock.releaseLock();
  }
}

function uploadFileToDrive(base64Data, fileName, mimeType) {
  try {
    var folder = getOrCreateDriveFolder_();
    var decoded = Utilities.base64Decode(base64Data);
    var blob = Utilities.newBlob(decoded, mimeType || 'application/octet-stream', Date.now() + '_' + fileName);
    var file = folder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    return jsonResponse_(true, 'Berkas berhasil diunggah ke Google Drive.', {
      fileId: file.getId(),
      fileName: file.getName(),
      url: file.getUrl()
    });
  } catch (err) {
    Logger.log('ERROR uploadFileToDrive: ' + err.message);
    return jsonResponse_(false, 'Gagal mengunggah berkas: ' + err.message);
  }
}

function generateId(prefix) {
  return (prefix || 'ID') + '-' + Date.now() + '-' + Math.random().toString(36).substring(2, 6).toUpperCase();
}

function generateQRCode(referenceId) {
  return 'QR-DIGIDES-' + new Date().getFullYear() + '-' + String(referenceId || Date.now()).slice(-6).toUpperCase();
}

function exportExcel(moduleName) {
  try {
    var meta = getModuleMeta_(moduleName);
    if (!meta) return jsonResponse_(false, 'Modul tidak valid.');
    var sheet = getSheetSafe_(meta.sheet);
    var values = sheet.getDataRange().getDisplayValues();
    var csv = values.map(function(row) {
      return row.map(function(cell) { return '"' + String(cell).replace(/"/g, '""') + '"'; }).join(',');
    }).join('\n');
    return jsonResponse_(true, 'CSV siap diunduh.', { fileName: 'DIGIDES_' + moduleName + '.csv', content: csv });
  } catch (err) {
    return jsonResponse_(false, err.message);
  }
}

function exportPDF(moduleName) {
  try {
    var meta = getModuleMeta_(moduleName);
    if (!meta) return jsonResponse_(false, 'Modul tidak valid.');
    var sheet = getSheetSafe_(meta.sheet);
    var rows = sheet.getDataRange().getDisplayValues();
    var html = '<h2>Laporan DIGIDES — ' + moduleName.toUpperCase() + '</h2><table border="1" cellspacing="0" cellpadding="5">';
    rows.forEach(function(r) {
      html += '<tr>' + r.map(function(c) { return '<td>' + c + '</td>'; }).join('') + '</tr>';
    });
    html += '</table>';
    var blob = Utilities.newBlob(html, 'text/html', 'DIGIDES_' + moduleName + '.html').getAs('application/pdf');
    blob.setName('DIGIDES_' + moduleName + '_' + formatDateWIB_().replace(/\//g, '-') + '.pdf');
    var folder = getOrCreateDriveFolder_();
    var pdfFile = folder.createFile(blob);
    pdfFile.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    return jsonResponse_(true, 'PDF berhasil dibuat di Google Drive.', { url: pdfFile.getUrl() });
  } catch (err) {
    return jsonResponse_(false, 'Gagal membuat PDF: ' + err.message);
  }
}

// ============================================================================
// 7. PORTAL PUBLIK WARGA ENDPOINTS (TANPA LOGIN & PRIVACY-SAFE — V5.6)
// ============================================================================

/**
 * Mengambil ringkasan data publik desa (Tanpa PII Penduduk & Tanpa Token Fonnte)
 * termasuk Berita Desa, Galeri Potensi, Produk BUMDes, & Kanal Pengaduan Warga.
 */
function getPublicPortalData() {
  try {
    var ss = getSpreadsheetOnce_();
    var rawSettings = getSettingsMap_(ss);

    var publicSettings = {
      NAMA_DESA: rawSettings.NAMA_DESA || 'Desa Nusantara Jaya',
      KECAMATAN: rawSettings.KECAMATAN || 'Kecamatan Mandiri',
      KABUPATEN: rawSettings.KABUPATEN || 'Kabupaten Sejahtera',
      KODE_DESA: rawSettings.KODE_DESA || '35.12.01.2001',
      NAMA_KADES: rawSettings.NAMA_KADES || 'Kepala Desa',
      ALAMAT_KANTOR: rawSettings.ALAMAT_KANTOR || 'Kantor Balai Desa'
    };

    var penduduk = sheetToObjects_(DIGIDES_CONFIG.SHEETS.PENDUDUK, getModuleMeta_('penduduk').keys, ss);
    var surat = sheetToObjects_(DIGIDES_CONFIG.SHEETS.SURAT, getModuleMeta_('surat').keys, ss);
    var bansos = sheetToObjects_(BANSOS_SHEET_NAME_, getModuleMeta_('bansos').keys, ss);
    var apbdes = sheetToObjects_(DIGIDES_CONFIG.SHEETS.APBDES, getModuleMeta_('apbdes').keys, ss);
    var pengaduan = sheetToObjects_(DIGIDES_CONFIG.SHEETS.PENGADUAN, getModuleMeta_('pengaduan').keys, ss);
    var beritaAll = sheetToObjects_(BERITA_SHEET_NAME_, getModuleMeta_('berita').keys, ss);
    var potensiAll = sheetToObjects_(POTENSI_SHEET_NAME_, getModuleMeta_('potensi').keys, ss);
    var bumdesAll = sheetToObjects_(BUMDES_SHEET_NAME_, getModuleMeta_('bumdes').keys, ss);

    var pendudukAktif = penduduk.filter(function(p) { return p.status_hidup === 'Hidup'; });
    var totalL = pendudukAktif.filter(function(p) { return p.jk === 'Laki-laki'; }).length;
    var totalP = pendudukAktif.filter(function(p) { return p.jk === 'Perempuan'; }).length;

    var dusunMap = {};
    pendudukAktif.forEach(function(p) {
      var d = p.dusun || 'Lainnya';
      if (!dusunMap[d]) dusunMap[d] = { dusun: d, laki: 0, perempuan: 0, total: 0 };
      if (p.jk === 'Laki-laki') dusunMap[d].laki++;
      else dusunMap[d].perempuan++;
      dusunMap[d].total++;
    });

    var pendapatanTotal = 0;
    var paguBelanjaTotal = 0;
    var realisasiBelanjaTotal = 0;
    var publicApbdes = apbdes.map(function(a) {
      var pagu = Number(a.pagu) || 0;
      var real = Number(a.realisasi) || 0;
      if (a.jenis === 'Pendapatan') pendapatanTotal += real;
      if (a.jenis === 'Belanja') {
        paguBelanjaTotal += pagu;
        realisasiBelanjaTotal += real;
      }
      return {
        tahun: a.tahun,
        jenis: a.jenis,
        bidang: a.bidang,
        uraian: a.uraian,
        pagu: pagu,
        realisasi: real,
        tgl_transaksi: a.tgl_transaksi
      };
    });

    var bansosAktif = bansos.filter(function(b) { return b.status_salur !== 'Ditolak' && b.status_salur !== 'Dibatalkan'; });
    var totalBansosSalur = bansos.filter(function(b) { return b.status_salur === 'Tersalurkan'; })
      .reduce(function(acc, r) { return acc + (Number(r.nominal) || 0); }, 0);

    var publicPengaduan = pengaduan.slice(0, 15).map(function(g) {
      return {
        kode_tiket: g.kode_tiket,
        kategori: g.kategori,
        lokasi: g.lokasi,
        deskripsi: g.deskripsi,
        tgl_lapor: g.tgl_lapor,
        status: g.status,
        tanggapan: g.tanggapan || 'Menunggu verifikasi petugas desa.',
        file_url: g.file_url || ''
      };
    });

    var publicBerita = beritaAll.filter(function(b) { return b.status_tayang === 'Tayang'; });
    var publicPotensi = potensiAll.filter(function(p) { return p.status_tayang === 'Tayang'; });
    var publicBumdes = bumdesAll.map(function(m) {
      return {
        id: m.id,
        nama_produk: m.nama_produk,
        kategori: m.kategori,
        harga: Number(m.harga) || 0,
        satuan: m.satuan,
        stok: Number(m.stok) || 0,
        no_wa_penjual: m.no_wa_penjual || '',
        deskripsi: m.deskripsi,
        status_produk: m.status_produk,
        file_url: m.file_url || ''
      };
    });

    return jsonResponse_(true, 'Data Portal Publik berhasil dimuat.', {
      settings: publicSettings,
      summary: {
        totalPendudukAktif: pendudukAktif.length,
        totalLaki: totalL,
        totalPerempuan: totalP,
        totalSuratSelesai: surat.filter(function(s) { return s.status_surat === 'Selesai'; }).length,
        totalSuratSemua: surat.length,
        totalBansosKpm: bansosAktif.length,
        totalBansosTersalurkan: totalBansosSalur,
        totalPendapatan: pendapatanTotal,
        totalPaguBelanja: paguBelanjaTotal,
        totalRealisasiBelanja: realisasiBelanjaTotal,
        totalPengaduan: pengaduan.length,
        totalPengaduanMenunggu: pengaduan.filter(function(g) { return g.status === 'Menunggu'; }).length,
        totalPengaduanDiproses: pengaduan.filter(function(g) { return g.status === 'Diproses'; }).length,
        totalPengaduanSelesai: pengaduan.filter(function(g) { return g.status === 'Selesai'; }).length,
        totalBerita: publicBerita.length,
        totalPotensi: publicPotensi.length,
        totalProdukBumdes: publicBumdes.length
      },
      demografiDusun: Object.keys(dusunMap).map(function(k) { return dusunMap[k]; }),
      apbdes: publicApbdes,
      pengaduanTerbaru: publicPengaduan,
      beritaDesa: publicBerita,
      galeriPotensi: publicPotensi,
      produkBumdes: publicBumdes,
      serverTime: formatTimestampWIB_()
    });
  } catch (err) {
    Logger.log('ERROR getPublicPortalData: ' + err.message);
    return jsonResponse_(false, 'Gagal memuat Portal Publik: ' + err.message);
  }
}

function trackPublicLetter(query) {
  try {
    var q = String(query || '').trim().toLowerCase();
    if (q.length < 3) {
      return jsonResponse_(false, 'Masukkan minimal 3 karakter Nomor Surat atau Kode Verifikasi QR.');
    }

    var ss = getSpreadsheetOnce_();
    var list = sheetToObjects_(DIGIDES_CONFIG.SHEETS.SURAT, getModuleMeta_('surat').keys, ss);
    var matches = [];

    for (var i = 0; i < list.length; i++) {
      var s = list[i];
      var nomor = String(s.nomor_surat || '').toLowerCase();
      var qr = String(s.qr_token || '').toLowerCase();
      if (nomor.indexOf(q) !== -1 || qr.indexOf(q) !== -1) {
        matches.push({
          nomor_surat: s.nomor_surat,
          nama_pemohon: s.nama_pemohon,
          nik_masked: maskNik_(s.nik_pemohon),
          jenis_surat: s.jenis_surat,
          keperluan: s.keperluan,
          tgl_pengajuan: s.tgl_pengajuan,
          status_surat: s.status_surat,
          qr_token: s.qr_token,
          updated_at: s.updated_at || s.created_at
        });
        if (matches.length >= 5) break;
      }
    }

    if (matches.length === 0) {
      return jsonResponse_(false, 'Dokumen dengan Nomor Surat / Kode QR "' + String(query || '').trim() + '" tidak ditemukan.');
    }
    return jsonResponse_(true, matches.length + ' dokumen surat ditemukan & terverifikasi.', matches);
  } catch (err) {
    Logger.log('ERROR trackPublicLetter: ' + err.message);
    return jsonResponse_(false, 'Gagal melacak surat: ' + err.message);
  }
}

function checkPublicBansos(nikQuery) {
  try {
    var cleanNik = String(nikQuery || '').replace(/\D/g, '');
    if (!/^\d{16}$/.test(cleanNik)) {
      return jsonResponse_(false, 'Masukkan tepat 16 digit NIK sesuai e-KTP Anda.');
    }

    var ss = getSpreadsheetOnce_();
    var bansosList = sheetToObjects_(BANSOS_SHEET_NAME_, getModuleMeta_('bansos').keys, ss);
    var foundItems = bansosList.filter(function(b) {
      return String(b.nik_penerima || '').replace(/\D/g, '') === cleanNik;
    }).map(function(b) {
      return {
        nama_penerima: b.nama_penerima,
        nik_masked: maskNik_(b.nik_penerima),
        dusun: b.dusun,
        program_bantuan: b.program_bantuan,
        periode: b.periode,
        nominal: Number(b.nominal) || 0,
        status_salur: b.status_salur,
        tgl_salur: b.tgl_salur
      };
    });

    if (foundItems.length === 0) {
      return jsonResponse_(false, 'NIK ' + maskNik_(cleanNik) + ' saat ini tidak terdaftar sebagai penerima Bansos aktif di desa.');
    }
    return jsonResponse_(true, 'Ditemukan ' + foundItems.length + ' riwayat program Bantuan Sosial untuk NIK Anda.', foundItems);
  } catch (err) {
    return jsonResponse_(false, 'Gagal memeriksa data Bansos: ' + err.message);
  }
}

function submitPublicComplaint(payload) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    if (!payload || typeof payload !== 'object') {
      return jsonResponse_(false, 'Data pengaduan tidak valid.');
    }

    var nama = String(payload.nama_pelapor || '').trim();
    var kategori = String(payload.kategori || '').trim();
    var lokasi = String(payload.lokasi || '').trim();
    var deskripsi = String(payload.deskripsi || '').trim();

    if (!nama || !kategori || !lokasi || deskripsi.length < 10) {
      return jsonResponse_(false, 'Nama pelapor, kategori, lokasi, dan deskripsi (minimal 10 karakter) wajib diisi.');
    }

    var fileUrl = '';
    if (payload.attachment && payload.attachment.base64) {
      var upRes = uploadFileToDrive(
        payload.attachment.base64,
        'ADUAN_WARGA_' + (payload.attachment.fileName || 'bukti.jpg'),
        payload.attachment.mimeType || 'image/jpeg'
      );
      if (upRes && upRes.success && upRes.data && upRes.data.url) {
        fileUrl = upRes.data.url;
      }
    }

    var ss = getSpreadsheetOnce_();
    var sheet = getSheetSafe_(DIGIDES_CONFIG.SHEETS.PENGADUAN, ss);
    var existing = sheet.getDataRange().getDisplayValues();
    var now = formatTimestampWIB_();
    var today = formatDateWIB_();
    var id = generateId('ADU');
    var kodeTiket = 'TKT-' + new Date().getFullYear() + '-' + ('000' + existing.length).slice(-3);

    sheet.appendRow([
      id, kodeTiket, nama, kategori, lokasi, deskripsi,
      today, 'Menunggu', 'Laporan diterima melalui Portal Publik Warga. Menunggu tindak lanjut petugas desa.',
      fileUrl, now, now
    ]);
    SpreadsheetApp.flush();

    return jsonResponse_(true, 'Pengaduan berhasil dikirim! Simpan Kode Tiket Anda: ' + kodeTiket, {
      id: id,
      kode_tiket: kodeTiket,
      tgl_lapor: today,
      status: 'Menunggu',
      file_url: fileUrl
    });
  } catch (err) {
    Logger.log('ERROR submitPublicComplaint: ' + err.message);
    return jsonResponse_(false, 'Gagal mengirim pengaduan: ' + err.message);
  } finally {
    lock.releaseLock();
  }
}

function trackPublicComplaint(kodeTiket) {
  try {
    var q = String(kodeTiket || '').trim().toLowerCase();
    if (q.length < 3) {
      return jsonResponse_(false, 'Masukkan Kode Tiket pengaduan Anda (contoh: TKT-2026-001).');
    }

    var ss = getSpreadsheetOnce_();
    var list = sheetToObjects_(DIGIDES_CONFIG.SHEETS.PENGADUAN, getModuleMeta_('pengaduan').keys, ss);
    var found = null;
    for (var i = 0; i < list.length; i++) {
      if (String(list[i].kode_tiket || '').toLowerCase() === q) {
        found = list[i];
        break;
      }
    }

    if (!found) {
      return jsonResponse_(false, 'Tiket pengaduan "' + String(kodeTiket || '').trim() + '" tidak ditemukan.');
    }

    return jsonResponse_(true, 'Status pengaduan ditemukan.', {
      kode_tiket: found.kode_tiket,
      nama_pelapor: found.nama_pelapor,
      kategori: found.kategori,
      lokasi: found.lokasi,
      deskripsi: found.deskripsi,
      tgl_lapor: found.tgl_lapor,
      status: found.status,
      tanggapan: found.tanggapan || 'Sedang dalam peninjauan perangkat desa.',
      file_url: found.file_url || ''
    });
  } catch (err) {
    return jsonResponse_(false, 'Gagal melacak pengaduan: ' + err.message);
  }
}