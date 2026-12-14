/**
 * ============================================================================
 * BACKEND GOOGLE APPS SCRIPT (Code.gs)
 * Aplikasi: Form Evaluasi Pembelajaran Bahasa Arab — Metode ABY (SMP & SMA)
 * Database: Google Sheets (Container-Bound) + Gemini API (Server-Side)
 * Mode Ganda: HTML Service (GAS Web App) + JSON REST API (Vercel / External SPA)
 * ============================================================================
 */

var SHEET_USERS = 'Users';
var SHEET_EVALUATIONS = 'Evaluations';
var SHEET_AI_REPORTS = 'AI_Reports';
var PROP_GEMINI_KEY = 'GEMINI_API_KEY';
var PROP_GEMINI_MODEL = 'GEMINI_MODEL';

/**
 * Menyajikan antarmuka Frontend Index.html (HTML Service)
 * atau merespons permintaan JSON API jika parameter ?action=... diberikan.
 */
function doGet(e) {
  if (e && e.parameter && (e.parameter.action || e.parameter.mode === 'api')) {
    return handleApiRequest_(e);
  }
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('Evaluasi Bahasa Arab — Metode ABY (SMP & SMA)')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * Endpoint JSON API untuk frontend eksternal (Vercel / React / PWA)
 * Gunakan Content-Type: text/plain;charset=utf-8 dari client agar bebas preflight CORS.
 */
function doPost(e) {
  return handleApiRequest_(e);
}

function handleApiRequest_(e) {
  var output = {};
  try {
    var payload = {};
    if (e && e.postData && e.postData.contents) {
      try {
        payload = JSON.parse(e.postData.contents);
      } catch (parseErr) {
        payload = e.parameter || {};
      }
    } else if (e && e.parameter) {
      payload = e.parameter;
      if (typeof payload.args === 'string') {
        try {
          payload.args = JSON.parse(payload.args);
        } catch (argErr) {}
      }
    }

    var action = payload.action;
    var args = payload.args || [];
    if (!Array.isArray(args)) {
      args = [args];
    }

    if (!action || action === 'ping') {
      return ContentService.createTextOutput(JSON.stringify({
        success: true,
        message: 'API Evaluasi ABY aktif & terhubung ke Google Sheets.',
        server_time: formatDateTime_(new Date())
      })).setMimeType(ContentService.MimeType.JSON);
    }

    var handlers = {
      setupDatabase: setupDatabase,
      loginUser: loginUser,
      getDashboardData: getDashboardData,
      submitEvaluation: submitEvaluation,
      deleteEvaluation: deleteEvaluation,
      getUsers: getUsers,
      createUser: createUser,
      toggleUserStatus: toggleUserStatus,
      getGeminiSettings: getGeminiSettings,
      saveGeminiSettings: saveGeminiSettings,
      getAiReports: getAiReports,
      runGeminiAnalysis: runGeminiAnalysis
    };

    if (handlers[action] && typeof handlers[action] === 'function') {
      output = handlers[action].apply(null, args);
    } else {
      output = { success: false, message: 'Action API tidak dikenal: ' + action };
    }
  } catch (err) {
    output = { success: false, message: 'Kesalahan Server: ' + err.message };
  }

  return ContentService.createTextOutput(JSON.stringify(output))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * Mengambil Spreadsheet aktif secara otomatis (container-bound script)
 */
function getDbSpreadsheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) {
    throw new Error('Spreadsheet aktif tidak ditemukan. Pastikan script terikat ke Google Sheets.');
  }
  return ss;
}

/**
 * Memastikan seluruh sheet dasar sudah ada sebelum operasi baca/tulis pertama.
 */
function ensureDbInitialized_() {
  var ss = getDbSpreadsheet_();
  if (!ss.getSheetByName(SHEET_USERS) || !ss.getSheetByName(SHEET_EVALUATIONS) || !ss.getSheetByName(SHEET_AI_REPORTS)) {
    setupDatabase();
  }
}

/**
 * Sanitasi teks agar aman dari Formula Injection di Google Sheets.
 */
function sanitizeSheetText_(val) {
  var str = String(val || '');
  if (/^[=+\-@]/.test(str)) {
    return "'" + str;
  }
  return str;
}

/**
 * SETUP DATABASE OTOMATIS
 * Jalankan fungsi ini SATU KALI dari editor Apps Script sebelum deploy (atau otomatis saat akses pertama).
 */
function setupDatabase() {
  var ss = getDbSpreadsheet_();

  // 1. Sheet Users
  var userHeaders = [
    'user_id', 'username', 'password', 'nama_lengkap', 'role', 'jenjang_ampu', 'status', 'created_at'
  ];
  var userSheet = ensureSheetWithHeaders_(ss, SHEET_USERS, userHeaders, '#065f46');

  // Buat akun awal otomatis jika belum ada data
  if (userSheet.getLastRow() < 2) {
    var nowStr = formatDateTime_(new Date());
    userSheet.getRange(2, 1, 3, 8).setValues([
      ['USR-ADMIN-01', 'admin', 'admin2026', 'Administrator Kurikulum ABY', 'admin', 'SMP-SMA', 'aktif', nowStr],
      ['USR-GURU-01', 'ust_ahmad', 'aby2026', 'Ust. Ahmad Fauzan', 'guru', 'SMP-SMA', 'aktif', nowStr],
      ['USR-GURU-02', 'ustdz_rahma', 'aby2026', 'Ustdz. Rahmawati', 'guru', 'SMP', 'aktif', nowStr]
    ]);
  }

  // 2. Sheet Evaluations
  var evalHeaders = [
    'eval_id', 'tanggal', 'username_guru', 'nama_guru', 'jenjang', 'kelas', 'tahap_implementasi',
    'kitab_aby', 'wahdah', 'jumlah_siswa',
    'skor_istima', 'skor_kalam', 'skor_qiraah', 'skor_kitabah',
    'skor_ashwat', 'skor_mufradat', 'skor_tarakib', 'skor_komunikasi_budaya',
    'indeks_4_maharah',
    'kepatuhan_fushah', 'kepatuhan_audio', 'kepatuhan_7tahap', 'kepatuhan_ikhtibar', 'kepatuhan_pct',
    'kendala_json', 'catatan_guru', 'rencana_tindak_lanjut', 'created_at'
  ];
  ensureSheetWithHeaders_(ss, SHEET_EVALUATIONS, evalHeaders, '#0f766e');

  // 3. Sheet AI_Reports
  var aiHeaders = [
    'report_id', 'tanggal_analisis', 'dibuat_oleh', 'fokus_analisis',
    'filter_jenjang', 'jumlah_data', 'model_gemini', 'hasil_analisis_markdown'
  ];
  ensureSheetWithHeaders_(ss, SHEET_AI_REPORTS, aiHeaders, '#b45309');

  // Default model Gemini di ScriptProperties
  var props = PropertiesService.getScriptProperties();
  if (!props.getProperty(PROP_GEMINI_MODEL)) {
    props.setProperty(PROP_GEMINI_MODEL, 'gemini-2.5-flash');
  }

  return {
    success: true,
    message: 'Setup database berhasil! Sheet Users, Evaluations, dan AI_Reports siap digunakan.'
  };
}

/**
 * Helper: Buat sheet dan header bila belum ada
 */
function ensureSheetWithHeaders_(ss, sheetName, headers, headerColor) {
  var sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
  }
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.getRange(1, 1, 1, headers.length)
      .setBackground(headerColor)
      .setFontColor('#ffffff')
      .setFontWeight('bold');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function formatDateTime_(dateObj) {
  return Utilities.formatDate(dateObj, Session.getScriptTimeZone() || 'Asia/Makassar', 'yyyy-MM-dd HH:mm:ss');
}

/**
 * ==================== AUTENTIKASI ====================
 */
function loginUser(username, password) {
  ensureDbInitialized_();
  var uInput = String(username || '').trim().toLowerCase();
  var pInput = String(password || '').trim();
  if (!uInput || !pInput) {
    return { success: false, message: 'Username dan password wajib diisi.' };
  }

  var ss = getDbSpreadsheet_();
  var sheet = ss.getSheetByName(SHEET_USERS);
  if (!sheet || sheet.getLastRow() < 2) {
    return { success: false, message: 'Database belum memiliki data pengguna.' };
  }

  var rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 8).getValues();
  for (var i = 0; i < rows.length; i++) {
    var row = rows[i];
    var rowUser = String(row[1] || '').trim().toLowerCase();
    var rowPass = String(row[2] || '').trim();
    var rowStatus = String(row[6] || '').trim().toLowerCase();
    if (rowUser === uInput && rowPass === pInput) {
      if (rowStatus !== 'aktif') {
        return { success: false, message: 'Akun Anda sedang dinonaktifkan oleh Admin.' };
      }
      return {
        success: true,
        user: {
          user_id: String(row[0]),
          username: String(row[1]),
          nama_lengkap: String(row[3]),
          role: String(row[4]).toLowerCase(),
          jenjang_ampu: String(row[5])
        }
      };
    }
  }
  return { success: false, message: 'Username atau password tidak sesuai.' };
}

/**
 * ==================== CRUD EVALUASI ABY ====================
 */
function getDashboardData(username, role) {
  ensureDbInitialized_();
  var ss = getDbSpreadsheet_();
  var sheet = ss.getSheetByName(SHEET_EVALUATIONS);
  if (!sheet || sheet.getLastRow() < 2) {
    return { success: true, evaluations: [] };
  }

  var rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 28).getValues();
  var isAdmin = String(role || '').toLowerCase() === 'admin';
  var uLower = String(username || '').trim().toLowerCase();
  var list = [];

  for (var i = rows.length - 1; i >= 0; i--) {
    var r = rows[i];
    if (!r[0]) continue;
    var rowUser = String(r[2] || '').trim().toLowerCase();
    if (!isAdmin && rowUser !== uLower) continue;

    var kendalaArr = [];
    try {
      kendalaArr = JSON.parse(String(r[24] || '[]'));
      if (!Array.isArray(kendalaArr)) kendalaArr = [];
    } catch (err) {
      kendalaArr = [];
    }

    list.push({
      eval_id: String(r[0]),
      tanggal: r[1] instanceof Date ? Utilities.formatDate(r[1], Session.getScriptTimeZone() || 'Asia/Makassar', 'yyyy-MM-dd') : String(r[1]),
      username_guru: String(r[2]),
      nama_guru: String(r[3]),
      jenjang: String(r[4]),
      kelas: String(r[5]),
      tahap_implementasi: String(r[6]),
      kitab_aby: String(r[7]),
      wahdah: String(r[8]),
      jumlah_siswa: Number(r[9]) || 0,
      skor_istima: Number(r[10]) || 0,
      skor_kalam: Number(r[11]) || 0,
      skor_qiraah: Number(r[12]) || 0,
      skor_kitabah: Number(r[13]) || 0,
      skor_ashwat: Number(r[14]) || 0,
      skor_mufradat: Number(r[15]) || 0,
      skor_tarakib: Number(r[16]) || 0,
      skor_komunikasi_budaya: Number(r[17]) || 0,
      indeks_4_maharah: Number(r[18]) || 0,
      kepatuhan_fushah: Boolean(r[19]),
      kepatuhan_audio: Boolean(r[20]),
      kepatuhan_7tahap: Boolean(r[21]),
      kepatuhan_ikhtibar: Boolean(r[22]),
      kepatuhan_pct: Number(r[23]) || 0,
      kendala: kendalaArr,
      catatan_guru: String(r[25] || ''),
      rencana_tindak_lanjut: String(r[26] || '')
    });
  }
  return { success: true, evaluations: list };
}

function submitEvaluation(payload) {
  if (!payload || !payload.nama_guru || !payload.wahdah) {
    return { success: false, message: 'Data evaluasi tidak lengkap.' };
  }

  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    ensureDbInitialized_();
    var ss = getDbSpreadsheet_();
    var sheet = ss.getSheetByName(SHEET_EVALUATIONS);

    var evalId = 'EV-' + Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'Asia/Makassar', 'yyyyMMdd-HHmmss') + '-' + Math.floor(Math.random() * 90 + 10);
    var istima = Number(payload.skor_istima) || 3;
    var kalam = Number(payload.skor_kalam) || 3;
    var qiraah = Number(payload.skor_qiraah) || 3;
    var kitabah = Number(payload.skor_kitabah) || 3;
    var indeks = Math.round(((istima + kalam + qiraah + kitabah) / 4) * 20);

    var fushah = Boolean(payload.kepatuhan_fushah);
    var audio = Boolean(payload.kepatuhan_audio);
    var tujuh = Boolean(payload.kepatuhan_7tahap);
    var ikhtibar = Boolean(payload.kepatuhan_ikhtibar);
    var compCount = (fushah ? 1 : 0) + (audio ? 1 : 0) + (tujuh ? 1 : 0) + (ikhtibar ? 1 : 0);
    var compPct = Math.round((compCount / 4) * 100);
    var kendalaArr = Array.isArray(payload.kendala) ? payload.kendala : [];
    var nowStr = formatDateTime_(new Date());

    var rowValues = [
      evalId,
      String(payload.tanggal || nowStr.slice(0, 10)),
      sanitizeSheetText_(payload.username_guru || ''),
      sanitizeSheetText_(payload.nama_guru || ''),
      sanitizeSheetText_(payload.jenjang || 'SMP'),
      sanitizeSheetText_(payload.kelas || 'Kelas 7'),
      sanitizeSheetText_(payload.tahap_implementasi || 'Reguler (SMP)'),
      sanitizeSheetText_(payload.kitab_aby || 'Kitab 1A (Bab 1-8)'),
      sanitizeSheetText_(payload.wahdah || ''),
      Number(payload.jumlah_siswa) || 1,
      istima, kalam, qiraah, kitabah,
      Number(payload.skor_ashwat) || 3,
      Number(payload.skor_mufradat) || 3,
      Number(payload.skor_tarakib) || 3,
      Number(payload.skor_komunikasi_budaya) || 3,
      indeks,
      fushah, audio, tujuh, ikhtibar, compPct,
      JSON.stringify(kendalaArr),
      sanitizeSheetText_(payload.catatan_guru || ''),
      sanitizeSheetText_(payload.rencana_tindak_lanjut || ''),
      nowStr
    ];

    var nextRow = sheet.getLastRow() + 1;
    sheet.getRange(nextRow, 1, 1, rowValues.length).setValues([rowValues]);

    var record = {
      eval_id: evalId,
      tanggal: String(payload.tanggal || nowStr.slice(0, 10)),
      username_guru: String(payload.username_guru || ''),
      nama_guru: String(payload.nama_guru || ''),
      jenjang: String(payload.jenjang || 'SMP'),
      kelas: String(payload.kelas || 'Kelas 7'),
      tahap_implementasi: String(payload.tahap_implementasi || 'Reguler (SMP)'),
      kitab_aby: String(payload.kitab_aby || 'Kitab 1A (Bab 1-8)'),
      wahdah: String(payload.wahdah || ''),
      jumlah_siswa: Number(payload.jumlah_siswa) || 1,
      skor_istima: istima, skor_kalam: kalam, skor_qiraah: qiraah, skor_kitabah: kitabah,
      skor_ashwat: Number(payload.skor_ashwat) || 3,
      skor_mufradat: Number(payload.skor_mufradat) || 3,
      skor_tarakib: Number(payload.skor_tarakib) || 3,
      skor_komunikasi_budaya: Number(payload.skor_komunikasi_budaya) || 3,
      indeks_4_maharah: indeks,
      kepatuhan_fushah: fushah, kepatuhan_audio: audio, kepatuhan_7tahap: tujuh, kepatuhan_ikhtibar: ikhtibar,
      kepatuhan_pct: compPct,
      kendala: kendalaArr,
      catatan_guru: String(payload.catatan_guru || ''),
      rencana_tindak_lanjut: String(payload.rencana_tindak_lanjut || '')
    };

    return { success: true, record: record };
  } catch (err) {
    return { success: false, message: 'Server sibuk atau gagal menyimpan: ' + err.message };
  } finally {
    lock.releaseLock();
  }
}

function deleteEvaluation(evalId, requestRole) {
  if (String(requestRole || '').toLowerCase() !== 'admin') {
    return { success: false, message: 'Hanya Admin yang dapat menghapus laporan evaluasi.' };
  }
  var ss = getDbSpreadsheet_();
  var sheet = ss.getSheetByName(SHEET_EVALUATIONS);
  if (!sheet || sheet.getLastRow() < 2) return { success: false, message: 'Data tidak ditemukan.' };

  var ids = sheet.getRange(2, 1, sheet.getLastRow() - 1, 1).getValues();
  for (var i = 0; i < ids.length; i++) {
    if (String(ids[i][0]) === String(evalId)) {
      sheet.deleteRow(i + 2);
      return { success: true };
    }
  }
  return { success: false, message: 'ID evaluasi tidak ditemukan.' };
}

/**
 * ==================== MANAJEMEN AKUN (ADMIN) ====================
 */
function getUsers(requestRole) {
  if (String(requestRole || '').toLowerCase() !== 'admin') {
    return { success: false, message: 'Akses ditolak.' };
  }
  ensureDbInitialized_();
  var ss = getDbSpreadsheet_();
  var sheet = ss.getSheetByName(SHEET_USERS);
  if (!sheet || sheet.getLastRow() < 2) return { success: true, users: [] };

  var rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 8).getValues();
  var users = rows.map(function (r) {
    return {
      user_id: String(r[0]),
      username: String(r[1]),
      nama_lengkap: String(r[3]),
      role: String(r[4]),
      jenjang_ampu: String(r[5]),
      status: String(r[6])
    };
  });
  return { success: true, users: users };
}

function createUser(userObj, requestRole) {
  if (String(requestRole || '').toLowerCase() !== 'admin') {
    return { success: false, message: 'Hanya Admin yang dapat menambah akun.' };
  }
  ensureDbInitialized_();
  var uname = String(userObj.username || '').trim().toLowerCase();
  var pwd = String(userObj.password || '').trim();
  var fullname = String(userObj.nama_lengkap || '').trim();
  if (!uname || !pwd || !fullname) {
    return { success: false, message: 'Nama lengkap, username, dan password wajib diisi.' };
  }

  var ss = getDbSpreadsheet_();
  var sheet = ss.getSheetByName(SHEET_USERS);
  if (sheet.getLastRow() >= 2) {
    var existing = sheet.getRange(2, 2, sheet.getLastRow() - 1, 1).getValues();
    for (var i = 0; i < existing.length; i++) {
      if (String(existing[i][0]).trim().toLowerCase() === uname) {
        return { success: false, message: 'Username sudah terdaftar.' };
      }
    }
  }

  var uid = 'USR-' + new Date().getTime();
  var nextRow = sheet.getLastRow() + 1;
  sheet.getRange(nextRow, 1, 1, 8).setValues([[
    uid,
    sanitizeSheetText_(uname),
    pwd,
    sanitizeSheetText_(fullname),
    String(userObj.role || 'guru').toLowerCase(),
    sanitizeSheetText_(userObj.jenjang_ampu || 'SMP'),
    'aktif',
    formatDateTime_(new Date())
  ]]);
  return { success: true };
}

function toggleUserStatus(userId, requestRole) {
  if (String(requestRole || '').toLowerCase() !== 'admin') {
    return { success: false, message: 'Akses ditolak.' };
  }
  var ss = getDbSpreadsheet_();
  var sheet = ss.getSheetByName(SHEET_USERS);
  if (!sheet || sheet.getLastRow() < 2) return { success: false, message: 'Data kosong.' };

  var rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 7).getValues();
  for (var i = 0; i < rows.length; i++) {
    if (String(rows[i][0]) === String(userId)) {
      if (String(rows[i][1]).toLowerCase() === 'admin') {
        return { success: false, message: 'Akun admin utama tidak dapat dinonaktifkan.' };
      }
      var nextStatus = String(rows[i][6]).toLowerCase() === 'aktif' ? 'nonaktif' : 'aktif';
      sheet.getRange(i + 2, 7).setValue(nextStatus);
      return { success: true, status: nextStatus };
    }
  }
  return { success: false, message: 'User tidak ditemukan.' };
}

/**
 * ==================== GEMINI API (SERVER-SIDE) ====================
 */
function getGeminiSettings(requestRole) {
  if (String(requestRole || '').toLowerCase() !== 'admin') {
    return { success: false, message: 'Akses ditolak.' };
  }
  var props = PropertiesService.getScriptProperties();
  var key = props.getProperty(PROP_GEMINI_KEY);
  var model = props.getProperty(PROP_GEMINI_MODEL) || 'gemini-2.5-flash';
  return { success: true, hasApiKey: Boolean(key && key.length > 10), model: model };
}

function saveGeminiSettings(apiKey, model, requestRole) {
  if (String(requestRole || '').toLowerCase() !== 'admin') {
    return { success: false, message: 'Hanya Admin yang dapat mengubah konfigurasi Gemini API.' };
  }
  var props = PropertiesService.getScriptProperties();
  if (apiKey && String(apiKey).trim().length > 0) {
    props.setProperty(PROP_GEMINI_KEY, String(apiKey).trim());
  }
  var finalModel = String(model || 'gemini-2.5-flash').trim();
  props.setProperty(PROP_GEMINI_MODEL, finalModel);
  var storedKey = props.getProperty(PROP_GEMINI_KEY);
  return { success: true, hasApiKey: Boolean(storedKey && storedKey.length > 10), model: finalModel };
}

function getAiReports() {
  ensureDbInitialized_();
  var ss = getDbSpreadsheet_();
  var sheet = ss.getSheetByName(SHEET_AI_REPORTS);
  if (!sheet || sheet.getLastRow() < 2) return { success: true, reports: [] };

  var rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 8).getValues();
  var list = [];
  for (var i = rows.length - 1; i >= 0; i--) {
    var r = rows[i];
    if (!r[0]) continue;
    list.push({
      report_id: String(r[0]),
      tanggal_analisis: String(r[1]),
      dibuat_oleh: String(r[2]),
      fokus_analisis: String(r[3]),
      filter_jenjang: String(r[4]),
      jumlah_data: Number(r[5]) || 0,
      model_gemini: String(r[6]),
      hasil_analisis_markdown: String(r[7] || '')
    });
  }
  return { success: true, reports: list };
}

function runGeminiAnalysis(focus, levelFilter, requestedBy, requestRole) {
  var props = PropertiesService.getScriptProperties();
  var apiKey = props.getProperty(PROP_GEMINI_KEY);
  var model = props.getProperty(PROP_GEMINI_MODEL) || 'gemini-2.5-flash';
  if (!apiKey) {
    return { success: false, message: 'Gemini API Key belum diatur. Silakan login sebagai Admin dan simpan API Key di menu Pengaturan.' };
  }

  var dashRes = getDashboardData('', 'admin');
  var allData = dashRes.evaluations || [];
  var filtered = allData.filter(function (r) {
    return levelFilter === 'ALL' || r.jenjang === levelFilter;
  });
  if (!filtered.length) {
    return { success: false, message: 'Belum ada data evaluasi pada cakupan jenjang tersebut.' };
  }

  // Batasi hingga 40 laporan terbaru agar prompt tetap ringkas dan cepat
  var sample = filtered.slice(0, 40);
  var focusMap = {
    komprehensif: 'Lakukan analisis komprehensif: (1) pemetaan 4 maharah & 3 unsur bahasa, (2) konsistensi antar-guru, (3) akar masalah kendala dominan, dan (4) rencana aksi 30 hari.',
    transisi_sma: 'Fokus pada kesiapan dan strategi transisi bertahap metode ABY dari SMP ke SMA: kesenjangan siswa baru SMA, matrikulasi Kitab 1B/2A, dan strategi penguatan tarakib nahwiyyah (termasuk opsi pengayaan kaidah ala Durusul Lughah).',
    per_maharah: 'Susun rekomendasi intervensi pedagogis spesifik ABY untuk setiap maharah (Istima, Kalam, Qiraah, Kitabah) dan unsur bahasa (Ashwat, Mufradat, Tarakib) mulai dari skor terendah, lengkap dengan aktivitas kelas 10-15 menit.',
    laporan_pimpinan: 'Susun ringkasan eksekutif untuk Pimpinan Pesantren / Kepala Sekolah mengenai efektivitas ABY di SMP & SMA, tingkat kepatuhan guru, kebutuhan sarana audio/kitab, dan rekomendasi kebijakan semester depan.'
  };

  var lines = [
    'Anda adalah Konsultan Kurikulum Bahasa Arab khusus metode Al-Arabiyyah Baina Yadaik (ABY) untuk jenjang SMP dan SMA di Indonesia.',
    'TUGAS: ' + (focusMap[focus] || focusMap.komprehensif),
    'FORMAT OUTPUT: Gunakan Markdown rapi dalam Bahasa Indonesia (heading ### dan poin-poin singkat yang langsung bisa dieksekusi guru/koordinator).',
    '',
    'DATA EVALUASI (' + sample.length + ' laporan, filter jenjang: ' + levelFilter + '):'
  ];

  sample.forEach(function (r, idx) {
    lines.push((idx + 1) + '. [' + r.tanggal + '] ' + r.nama_guru + ' | ' + r.jenjang + ' ' + r.kelas + ' (' + r.tahap_implementasi + ') | ' + r.kitab_aby + ' - ' + r.wahdah + ' (' + r.jumlah_siswa + ' siswa)');
    lines.push('   Skor (1-5): Istima=' + r.skor_istima + ', Kalam=' + r.skor_kalam + ', Qiraah=' + r.skor_qiraah + ', Kitabah=' + r.skor_kitabah + ', Ashwat=' + r.skor_ashwat + ', Mufradat=' + r.skor_mufradat + ', Tarakib=' + r.skor_tarakib + ', Komunikasi=' + r.skor_komunikasi_budaya + ' | Indeks=' + r.indeks_4_maharah + '/100 | Kepatuhan=' + r.kepatuhan_pct + '%');
    lines.push('   Kendala: ' + ((r.kendala || []).join(', ') || '-') + ' | Catatan: ' + r.catatan_guru);
  });

  var url = 'https://generativelanguage.googleapis.com/v1beta/models/' + encodeURIComponent(model) + ':generateContent?key=' + encodeURIComponent(apiKey);
  var reqPayload = {
    contents: [{ parts: [{ text: lines.join('\n') }] }],
    generationConfig: { temperature: 0.4, maxOutputTokens: 2048 }
  };

  var response = UrlFetchApp.fetch(url, {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify(reqPayload),
    muteHttpExceptions: true
  });

  var code = response.getResponseCode();
  var bodyText = response.getContentText();
  if (code < 200 || code >= 300) {
    return { success: false, message: 'Gagal memanggil Gemini API (HTTP ' + code + '). Periksa kembali API Key atau kuota Anda.' };
  }

  var parsed = JSON.parse(bodyText);
  var aiText = '';
  if (parsed && parsed.candidates && parsed.candidates[0] && parsed.candidates[0].content && parsed.candidates[0].content.parts) {
    aiText = parsed.candidates[0].content.parts.map(function (p) { return p.text || ''; }).join('\n');
  }
  if (!aiText) {
    return { success: false, message: 'Gemini API tidak mengembalikan teks analisis.' };
  }

  // Simpan hasil ke sheet AI_Reports
  var ss = getDbSpreadsheet_();
  var aiSheet = ss.getSheetByName(SHEET_AI_REPORTS);
  if (!aiSheet) {
    setupDatabase();
    aiSheet = ss.getSheetByName(SHEET_AI_REPORTS);
  }
  var reportId = 'AI-' + Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'Asia/Makassar', 'yyyyMMdd-HHmmss');
  var nowStr = formatDateTime_(new Date());

  var nextRow = aiSheet.getLastRow() + 1;
  aiSheet.getRange(nextRow, 1, 1, 8).setValues([[
    reportId, nowStr, sanitizeSheetText_(requestedBy || 'Admin'), String(focus),
    String(levelFilter), sample.length, model, aiText
  ]]);

  return {
    success: true,
    report: {
      report_id: reportId,
      tanggal_analisis: nowStr,
      dibuat_oleh: String(requestedBy || 'Admin'),
      fokus_analisis: String(focus),
      filter_jenjang: String(levelFilter),
      jumlah_data: sample.length,
      model_gemini: model,
      hasil_analisis_markdown: aiText
    }
  };
}
