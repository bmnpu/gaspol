/**
 * ============================================================================
 * SISTEM INFORMASI PERJALANAN DINAS (SPPD & SURAT TUGAS)
 * Backend Google Apps Script (Code.gs)
 * ============================================================================
 */

const SHEET_NAMES = {
  PERJALANAN: 'PerjalananDinas',
  USERS: 'Users',
  DROPDOWNS: 'Dropdowns',
  NUMBERING: 'NumberingConfig',
  TEMPLATES: 'Templates',
  SETTINGS: 'Settings'
};

function doGet(e) {
  initDatabase();
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('Sistem Informasi Perjalanan Dinas')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getTargetSpreadsheet() {
  try {
    const props = PropertiesService.getScriptProperties();
    const savedUrl = props.getProperty('SPREADSHEET_URL');
    if (savedUrl && savedUrl.trim() !== '') {
      return SpreadsheetApp.openByUrl(savedUrl.trim());
    }
  } catch (err) {
    Logger.log('Fallback to active spreadsheet: ' + err.message);
  }
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) return active;
  throw new Error('Spreadsheet belum terhubung. Jalankan dari Spreadsheet terikat atau atur URL Spreadsheet.');
}

function initDatabase() {
  const ss = getTargetSpreadsheet();

  let shPerjalanan = ss.getSheetByName(SHEET_NAMES.PERJALANAN);
  if (!shPerjalanan) {
    shPerjalanan = ss.insertSheet(SHEET_NAMES.PERJALANAN);
    shPerjalanan.appendRow([
      'ID', 'NomorPerjalanan', 'PegawaiList_JSON', 'Bagian',
      'TanggalBerangkat', 'TanggalKembali', 'Tujuan', 'Transportasi',
      'PembebananAnggaran', 'SptFileUrl', 'SptFileId', 'SptFileName',
      'SppdFileUrl', 'SppdFileId', 'SppdFileName',
      'CreatedBy', 'CreatedAt', 'CounterValues_JSON'
    ]);
    shPerjalanan.setFrozenRows(1);
  }

  let shUsers = ss.getSheetByName(SHEET_NAMES.USERS);
  if (!shUsers) {
    shUsers = ss.insertSheet(SHEET_NAMES.USERS);
    shUsers.appendRow(['Username', 'Password', 'NamaLengkap', 'Role', 'Bagian', 'Status']);
    shUsers.setFrozenRows(1);
    shUsers.appendRow(['admin', 'admin123', 'Administrator Utama', 'superadmin', 'Semua Bagian', 'Aktif']);
    shUsers.appendRow(['adminbagian', 'admin123', 'Admin Bagian Umum', 'admin bagian', 'Bagian Umum', 'Aktif']);
    shUsers.appendRow(['stafumum', 'user123', 'Staf Bagian Umum', 'bagian', 'Bagian Umum', 'Aktif']);
  }

  let shDropdowns = ss.getSheetByName(SHEET_NAMES.DROPDOWNS);
  if (!shDropdowns) {
    shDropdowns = ss.insertSheet(SHEET_NAMES.DROPDOWNS);
    shDropdowns.appendRow(['ID', 'Kategori', 'Nilai', 'Bagian']);
    shDropdowns.setFrozenRows(1);
    const seedDropdowns = [
      ['PEG-1', 'Pegawai', 'Dr. Ahmad Fauzi, M.Si', 'Bagian Umum'],
      ['PEG-2', 'Pegawai', 'Siti Rahmawati, S.E., M.M', 'Bagian Keuangan'],
      ['PEG-3', 'Pegawai', 'Budi Santoso, S.Kom', 'Bagian Umum'],
      ['PEG-4', 'Pegawai', 'Dewi Lestari, S.Pd', 'Bagian Kepegawaian'],
      ['BAG-1', 'Bagian', 'Bagian Umum', ''],
      ['BAG-2', 'Bagian', 'Bagian Keuangan', ''],
      ['BAG-3', 'Bagian', 'Bagian Kepegawaian', ''],
      ['BAG-4', 'Bagian', 'Bagian Akademik', ''],
      ['TUJ-1', 'Tujuan', 'Jakarta Pusat', ''],
      ['TUJ-2', 'Tujuan', 'Bandung', ''],
      ['TUJ-3', 'Tujuan', 'Surabaya', ''],
      ['TUJ-4', 'Tujuan', 'Yogyakarta', ''],
      ['TRN-1', 'Transportasi', 'Pesawat Udara', ''],
      ['TRN-2', 'Transportasi', 'Kereta Api', ''],
      ['TRN-3', 'Transportasi', 'Kendaraan Dinas', ''],
      ['TRN-4', 'Transportasi', 'Bus / Travel', '']
    ];
    seedDropdowns.forEach(r => shDropdowns.appendRow(r));
  }

  let shNumbering = ss.getSheetByName(SHEET_NAMES.NUMBERING);
  if (!shNumbering) {
    shNumbering = ss.insertSheet(SHEET_NAMES.NUMBERING);
    shNumbering.appendRow(['Bagian', 'Separator', 'Segments_JSON', 'Counters_JSON']);
    shNumbering.setFrozenRows(1);
    const defaultSegments = JSON.stringify([
      { type: 'auto', startNumber: 1 },
      { type: 'huruf', value: 'SPT' },
      { type: 'tahun', value: new Date().getFullYear().toString() }
    ]);
    shNumbering.appendRow(['Bagian Umum', '/', defaultSegments, JSON.stringify({ auto_0: 0 })]);
  }

  let shTemplates = ss.getSheetByName(SHEET_NAMES.TEMPLATES);
  if (!shTemplates) {
    shTemplates = ss.insertSheet(SHEET_NAMES.TEMPLATES);
    shTemplates.appendRow(['ID', 'NamaDokumen', 'FileName', 'FileUrl', 'FileId', 'MimeType', 'UploadedAt']);
    shTemplates.setFrozenRows(1);
  }

  let shSettings = ss.getSheetByName(SHEET_NAMES.SETTINGS);
  if (!shSettings) {
    shSettings = ss.insertSheet(SHEET_NAMES.SETTINGS);
    shSettings.appendRow(['Key', 'Value']);
    shSettings.setFrozenRows(1);
    const defaultSettings = getDefaultSettingsObj();
    Object.keys(defaultSettings).forEach(k => {
      shSettings.appendRow([k, String(defaultSettings[k])]);
    });
  }
}

function getDefaultSettingsObj() {
  return {
    appName: 'SIPERDIN PRO',
    instansiName: 'UNIVERSITAS / INSTANSI PEMERINTAH',
    appNameFontSize: '20',
    appNameFontFamily: 'Plus Jakarta Sans',
    copyrightText: '© 2026 Sistem Informasi Perjalanan Dinas. Hak Cipta Dilindungi.',
    copyrightLogoBase64: '',
    copyrightLogoSize: '24',
    themeColorId: 'indigo',
    appLogoType: 'preset',
    appLogoPresetId: 'logo-1',
    appLogoCustomBase64: '',
    appLogoSize: '42',
    spreadsheetUrl: '',
    driveFolderUrl: '',
    webAppApiUrl: '',
    headerLogoBase64: '',
    headerLogoSize: '40',
    backgroundBase64: '',
    musicBase64: '',
    musicFileName: '',
    maxSptSizeMb: '2',
    inputBgColor: '#ffffff',
    inputTextColor: '#0f172a',
    cardBgColor: '#ffffff',
    loginImageBase64: '',
    loginImageSize: '72',
    loginBgColor1: '#4f46e5',
    loginBgColor2: '#06b6d4',
    loginBgImageBase64: '',
    loginCardBgColor: '#ffffff',
    loginCardTextColor: '#0f172a',
    loginCardBgImageBase64: '',
    loginBottomLogoBase64: '',
    loginBottomLogoSize: '80',
    dashRecentTitle: 'Perjalanan Dinas Terbaru (Aktif s.d. Tanggal Kembali)',
    queueLabelText: 'Antrian Nomor Perjalanan Dinas Otomatis (Berikutnya)',
    queueSubText: 'Nomor dikunci otomatis saat simpan (Anti-Double Login Bersamaan)',
    chartTitle: '',
    chartType: 'bar',
    chartShowNames: 'true',
    chartShowChips: 'true',
    chartMetric: 'days',
    chartColorMode: 'multi',
    chartColorIndex: '0',
    chartAltColor1: '#10b981',
    chartAltColor2: '#ef4444',
    chartMultiColors: '["#4f46e5", "#06b6d4", "#10b981", "#f59e0b", "#ef4444"]'
  };
}

function loginUser(username, password, selectedRole) {
  initDatabase();
  const ss = getTargetSpreadsheet();
  const sh = ss.getSheetByName(SHEET_NAMES.USERS);
  const data = sh.getDataRange().getValues();
  const matches = [];

  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    if (
      String(row[0]).trim().toLowerCase() === String(username).trim().toLowerCase() &&
      String(row[1]) === String(password)
    ) {
      if (String(row[5]).toLowerCase() === 'aktif') {
        matches.push({
          username: String(row[0]),
          namaLengkap: String(row[2]),
          role: String(row[3]),
          bagian: String(row[4]),
          status: String(row[5])
        });
      }
    }
  }

  if (matches.length === 0) {
    return { success: false, message: 'Username / password salah atau akun Nonaktif!' };
  }
  if (matches.length === 1) {
    return { success: true, user: matches[0] };
  }
  if (selectedRole) {
    const picked = matches.find(m => m.role.toLowerCase() === String(selectedRole).toLowerCase());
    if (picked) return { success: true, user: picked };
  }
  return {
    success: false,
    chooseRole: true,
    roles: matches.map(m => ({ role: m.role, bagian: m.bagian, namaLengkap: m.namaLengkap }))
  };
}

function getInitialAppData() {
  initDatabase();
  return {
    settings: getSettings(),
    dropdowns: getDropdowns(),
    numberingConfigs: getNumberingConfigs(),
    templates: getTemplates(),
    perjalananList: getPerjalananDinasList(),
    users: getUsersList()
  };
}

function getNumberingConfigs() {
  const ss = getTargetSpreadsheet();
  const sh = ss.getSheetByName(SHEET_NAMES.NUMBERING);
  const data = sh.getDataRange().getValues();
  const configs = {};

  for (let i = 1; i < data.length; i++) {
    const bagian = String(data[i][0]).trim();
    if (!bagian) continue;
    let segments = [];
    let counters = {};
    try { segments = JSON.parse(data[i][2] || '[]'); } catch (e) {}
    try { counters = JSON.parse(data[i][3] || '{}'); } catch (e) {}
    configs[bagian] = {
      rowIndex: i + 1,
      bagian: bagian,
      separator: String(data[i][1] !== undefined ? data[i][1] : '/'),
      segments: segments,
      counters: counters
    };
  }
  return configs;
}

function saveNumberingConfig(bagian, separator, segments, resetCounters) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = getTargetSpreadsheet();
    const sh = ss.getSheetByName(SHEET_NAMES.NUMBERING);
    const data = sh.getDataRange().getValues();
    let foundRow = -1;
    let existingCounters = {};

    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim() === String(bagian).trim()) {
        foundRow = i + 1;
        try { existingCounters = JSON.parse(data[i][3] || '{}'); } catch (e) {}
        break;
      }
    }

    const newCounters = {};
    let autoIdx = 0;
    segments.forEach(seg => {
      if (seg.type === 'auto') {
        const key = 'auto_' + autoIdx;
        if (resetCounters) {
          newCounters[key] = 0;
        } else if (seg.startNumber !== undefined && seg.startNumber !== '' && !isNaN(parseInt(seg.startNumber, 10))) {
          newCounters[key] = Math.max(0, parseInt(seg.startNumber, 10) - 1);
        } else {
          newCounters[key] = existingCounters[key] || 0;
        }
        autoIdx++;
      }
    });

    if (foundRow > -1) {
      sh.getRange(foundRow, 2, 1, 3).setValues([[
        separator,
        JSON.stringify(segments),
        JSON.stringify(newCounters)
      ]]);
    } else {
      sh.appendRow([
        bagian,
        separator,
        JSON.stringify(segments),
        JSON.stringify(newCounters)
      ]);
    }
    return { success: true, configs: getNumberingConfigs() };
  } finally {
    lock.releaseLock();
  }
}

function buildFormattedNumber(config, incrementCounters) {
  const sep = config.separator !== undefined ? config.separator : '/';
  const segments = config.segments || [{ type: 'auto' }];
  const counters = Object.assign({}, config.counters || {});
  const parts = [];
  const usedCounters = {};
  let autoIdx = 0;

  segments.forEach(seg => {
    if (seg.type === 'auto') {
      const key = 'auto_' + autoIdx;
      const nextVal = (parseInt(counters[key] || 0, 10) + 1);
      if (incrementCounters) {
        counters[key] = nextVal;
      }
      usedCounters[key] = nextVal;
      parts.push(String(nextVal));
      autoIdx++;
    } else if (seg.type === 'huruf') {
      parts.push(String(seg.value || '').trim());
    } else if (seg.type === 'angka') {
      parts.push(String(seg.value || '').trim());
    } else if (seg.type === 'tahun') {
      parts.push(String(seg.value || new Date().getFullYear()).trim());
    }
  });

  const formatted = parts.filter(p => p !== '').join(sep);
  return { formatted: formatted, nextCounters: counters, usedCounters: usedCounters };
}

function getNextQueueNumberPreview(bagian) {
  const configs = getNumberingConfigs();
  const cfg = configs[bagian] || {
    bagian: bagian,
    separator: '/',
    segments: [{ type: 'auto' }],
    counters: { auto_0: 0 }
  };
  return buildFormattedNumber(cfg, false).formatted;
}

function submitPerjalananDinas(payload) {
  const ss = getTargetSpreadsheet();
  const shPerjalanan = ss.getSheetByName(SHEET_NAMES.PERJALANAN);
  const shNumbering = ss.getSheetByName(SHEET_NAMES.NUMBERING);

  let built;
  let nomorPerjalanan = '';

  // Kunci HANYA saat mengambil & menaikkan nomor antrian (< 1 detik), bukan saat upload Drive
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const numData = shNumbering.getDataRange().getValues();
    let cfgRow = -1;
    let cfg = {
      bagian: payload.bagian,
      separator: '/',
      segments: [{ type: 'auto' }],
      counters: { auto_0: 0 }
    };

    for (let i = 1; i < numData.length; i++) {
      if (String(numData[i][0]).trim() === String(payload.bagian).trim()) {
        cfgRow = i + 1;
        cfg.separator = String(numData[i][1] !== undefined ? numData[i][1] : '/');
        try { cfg.segments = JSON.parse(numData[i][2] || '[]'); } catch (e) {}
        try { cfg.counters = JSON.parse(numData[i][3] || '{}'); } catch (e) {}
        break;
      }
    }

    built = buildFormattedNumber(cfg, true);
    nomorPerjalanan = built.formatted;

    if (cfgRow > -1) {
      shNumbering.getRange(cfgRow, 4).setValue(JSON.stringify(built.nextCounters));
    } else {
      shNumbering.appendRow([
        payload.bagian,
        cfg.separator,
        JSON.stringify(cfg.segments),
        JSON.stringify(built.nextCounters)
      ]);
    }
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }

  // Upload file SPT ke Drive di luar lock agar tidak terjadi Lock timeout
  let sptUrl = '', sptId = '', sptName = '';
  if (payload.sptFileBase64 && payload.sptFileName) {
    const uploadRes = uploadBase64ToDrive(
      payload.sptFileBase64,
      'SPT_' + nomorPerjalanan.replace(/[\/\\:*?"<>|]/g, '-') + '_' + payload.sptFileName,
      payload.sptMimeType || 'application/pdf',
      payload.bagian || ''
    );
    sptUrl = uploadRes.fileUrl;
    sptId = uploadRes.fileId;
    sptName = uploadRes.fileName;
  }

  const recordId = 'PD-' + new Date().getTime();
  const createdAt = Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'Asia/Jakarta', 'yyyy-MM-dd HH:mm:ss');

  shPerjalanan.appendRow([
    recordId,
    nomorPerjalanan,
    JSON.stringify(payload.pegawaiList || []),
    payload.bagian,
    payload.tanggalBerangkat,
    payload.tanggalKembali,
    payload.tujuan,
    payload.transportasi,
    payload.pembebananAnggaran,
    sptUrl,
    sptId,
    sptName,
    '', '', '',
    payload.createdBy || 'user',
    createdAt,
    JSON.stringify(built.usedCounters)
  ]);

  return {
    success: true,
    nomorPerjalanan: nomorPerjalanan,
    perjalananList: getPerjalananDinasList(),
    numberingConfigs: getNumberingConfigs()
  };
}

function updatePerjalananDinas(payload) {
  const ss = getTargetSpreadsheet();
  const sh = ss.getSheetByName(SHEET_NAMES.PERJALANAN);
  const data = sh.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(payload.id)) {
      sh.getRange(i + 1, 3, 1, 7).setValues([[
        JSON.stringify(payload.pegawaiList || []),
        payload.bagian,
        payload.tanggalBerangkat,
        payload.tanggalKembali,
        payload.tujuan,
        payload.transportasi,
        payload.pembebananAnggaran
      ]]);
      return { success: true, perjalananList: getPerjalananDinasList() };
    }
  }
  return { success: false, message: 'Data tidak ditemukan.' };
}

function deleteDriveFileById(fileId) {
  if (!fileId || String(fileId).trim() === '') return;
  try {
    DriveApp.getFileById(String(fileId).trim()).setTrashed(true);
  } catch (e) {
    Logger.log('Skip delete Drive file ' + fileId + ': ' + e.message);
  }
}

function deletePerjalananDinas(recordId) {
  const ss = getTargetSpreadsheet();
  const sh = ss.getSheetByName(SHEET_NAMES.PERJALANAN);
  const data = sh.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(recordId)) {
      // Hapus file SPT dan SPPD di Google Drive agar tidak menumpuk
      deleteDriveFileById(data[i][10]);
      deleteDriveFileById(data[i][13]);
      sh.deleteRow(i + 1);
      return { success: true, perjalananList: getPerjalananDinasList() };
    }
  }
  return { success: false, message: 'Data tidak ditemukan.' };
}

function getPerjalananDinasList() {
  const ss = getTargetSpreadsheet();
  const sh = ss.getSheetByName(SHEET_NAMES.PERJALANAN);
  const data = sh.getDataRange().getValues();
  const list = [];

  for (let i = 1; i < data.length; i++) {
    const r = data[i];
    if (!r[0]) continue;
    let pegawaiList = [];
    try { pegawaiList = JSON.parse(r[2] || '[]'); } catch (e) {}
    list.push({
      rowIndex: i + 1,
      id: r[0],
      nomorPerjalanan: String(r[1]),
      pegawaiList: pegawaiList,
      bagian: String(r[3]),
      tanggalBerangkat: formatDateVal(r[4]),
      tanggalKembali: formatDateVal(r[5]),
      tujuan: String(r[6]),
      transportasi: String(r[7]),
      pembebananAnggaran: String(r[8]),
      sptFileUrl: String(r[9] || ''),
      sptFileId: String(r[10] || ''),
      sptFileName: String(r[11] || ''),
      sppdFileUrl: String(r[12] || ''),
      sppdFileId: String(r[13] || ''),
      sppdFileName: String(r[14] || ''),
      createdBy: String(r[15] || ''),
      createdAt: String(r[16] || '')
    });
  }
  return list.reverse();
}

function formatDateVal(val) {
  if (!val) return '';
  if (val instanceof Date) {
    return Utilities.formatDate(val, Session.getScriptTimeZone() || 'Asia/Jakarta', 'yyyy-MM-dd');
  }
  return String(val);
}

function uploadDocumentForRow(recordId, docType, base64Data, fileName, mimeType) {
  const ss = getTargetSpreadsheet();
  const sh = ss.getSheetByName(SHEET_NAMES.PERJALANAN);
  const data = sh.getDataRange().getValues();

  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(recordId)) {
      const nomorClean = String(data[i][1]).replace(/[\/\\:*?"<>|]/g, '-');
      const prefix = docType === 'SPT' ? 'SPT_' : 'SPPD_';
      const oldFileId = docType === 'SPT' ? data[i][10] : data[i][13];
      const uploadRes = uploadBase64ToDrive(base64Data, prefix + nomorClean + '_' + fileName, mimeType || 'application/pdf', String(data[i][3] || ''));

      if (docType === 'SPT') {
        sh.getRange(i + 1, 10, 1, 3).setValues([[uploadRes.fileUrl, uploadRes.fileId, uploadRes.fileName]]);
      } else {
        sh.getRange(i + 1, 13, 1, 3).setValues([[uploadRes.fileUrl, uploadRes.fileId, uploadRes.fileName]]);
      }
      if (oldFileId && String(oldFileId) !== String(uploadRes.fileId)) {
        deleteDriveFileById(oldFileId);
      }
      return { success: true, perjalananList: getPerjalananDinasList() };
    }
  }
  return { success: false, message: 'Data perjalanan dinas tidak ditemukan.' };
}

function extractDriveFolderId(urlOrId) {
  if (!urlOrId) return null;
  const match = String(urlOrId).match(/[-\w]{25,}/);
  return match ? match[0] : null;
}

function getOrCreateSubfolder(parentFolder, subfolderName) {
  const cleanName = String(subfolderName || '').trim().replace(/[\/\\:*?"<>|]/g, '-');
  if (!cleanName) return parentFolder;
  const existing = parentFolder.getFoldersByName(cleanName);
  if (existing.hasNext()) return existing.next();
  return parentFolder.createFolder(cleanName);
}

function uploadBase64ToDrive(base64Data, fileName, mimeType, subfolderName) {
  const settings = getSettings();
  const folderId = extractDriveFolderId(settings.driveFolderUrl);
  const cleanBase64 = base64Data.indexOf(',') > -1 ? base64Data.split(',')[1] : base64Data;
  const decoded = Utilities.base64Decode(cleanBase64);
  const blob = Utilities.newBlob(decoded, mimeType || 'application/octet-stream', fileName);

  let file;
  try {
    const baseFolder = folderId ? DriveApp.getFolderById(folderId) : DriveApp.getRootFolder();
    const targetFolder = subfolderName ? getOrCreateSubfolder(baseFolder, subfolderName) : baseFolder;
    file = targetFolder.createFile(blob);
  } catch (e) {
    file = DriveApp.createFile(blob);
  }

  try {
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  } catch (e) {}

  return {
    fileId: file.getId(),
    fileUrl: 'https://drive.google.com/uc?export=download&id=' + file.getId(),
    fileName: file.getName()
  };
}

function getUsersList() {
  const ss = getTargetSpreadsheet();
  const sh = ss.getSheetByName(SHEET_NAMES.USERS);
  const data = sh.getDataRange().getValues();
  const list = [];
  for (let i = 1; i < data.length; i++) {
    if (!data[i][0]) continue;
    list.push({
      rowIndex: i + 1,
      username: String(data[i][0]),
      password: String(data[i][1]),
      namaLengkap: String(data[i][2]),
      role: String(data[i][3]),
      bagian: String(data[i][4]),
      status: String(data[i][5])
    });
  }
  return list;
}

function saveUser(userObj, isEdit, origRole) {
  const ss = getTargetSpreadsheet();
  const sh = ss.getSheetByName(SHEET_NAMES.USERS);
  const data = sh.getDataRange().getValues();
  const uname = String(userObj.username).trim().toLowerCase();
  const targetRole = String(origRole || userObj.role).trim().toLowerCase();

  if (isEdit) {
    for (let i = 1; i < data.length; i++) {
      if (
        String(data[i][0]).trim().toLowerCase() === uname &&
        String(data[i][3]).trim().toLowerCase() === targetRole
      ) {
        const pwd = userObj.password ? userObj.password : data[i][1];
        sh.getRange(i + 1, 2, 1, 5).setValues([[
          pwd, userObj.namaLengkap, userObj.role, userObj.bagian, userObj.status
        ]]);
        return { success: true, users: getUsersList() };
      }
    }
  } else {
    for (let i = 1; i < data.length; i++) {
      if (
        String(data[i][0]).trim().toLowerCase() === uname &&
        String(data[i][3]).trim().toLowerCase() === String(userObj.role).trim().toLowerCase()
      ) {
        return { success: false, message: 'Username dengan Role tersebut sudah terdaftar!' };
      }
    }
    sh.appendRow([
      userObj.username,
      userObj.password || '123456',
      userObj.namaLengkap,
      userObj.role,
      userObj.bagian,
      userObj.status || 'Aktif'
    ]);
    return { success: true, users: getUsersList() };
  }
  return { success: false, message: 'User tidak ditemukan.' };
}

function deleteUser(username, role) {
  const uname = String(username).trim().toLowerCase();
  const rname = String(role || '').trim().toLowerCase();
  if (uname === 'admin' && (!rname || rname === 'superadmin')) {
    return { success: false, message: 'User admin utama tidak dapat dihapus.' };
  }
  const ss = getTargetSpreadsheet();
  const sh = ss.getSheetByName(SHEET_NAMES.USERS);
  const data = sh.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    const matchUser = String(data[i][0]).trim().toLowerCase() === uname;
    const matchRole = !rname || String(data[i][3]).trim().toLowerCase() === rname;
    if (matchUser && matchRole) {
      sh.deleteRow(i + 1);
      return { success: true, users: getUsersList() };
    }
  }
  return { success: false, message: 'User tidak ditemukan.' };
}

function getDropdowns() {
  const ss = getTargetSpreadsheet();
  const sh = ss.getSheetByName(SHEET_NAMES.DROPDOWNS);
  const data = sh.getDataRange().getValues();
  const result = { Pegawai: [], Bagian: [], Tujuan: [], Transportasi: [] };

  for (let i = 1; i < data.length; i++) {
    const id = String(data[i][0]);
    const kat = String(data[i][1]);
    const val = String(data[i][2]);
    const bag = String(data[i][3] || '');
    if (!result[kat]) result[kat] = [];
    if (val) result[kat].push({ id: id, kategori: kat, nilai: val, bagian: bag });
  }
  return result;
}

function addDropdownItem(kategori, nilai, bagian) {
  const ss = getTargetSpreadsheet();
  const sh = ss.getSheetByName(SHEET_NAMES.DROPDOWNS);
  const id = kategori.substring(0, 3).toUpperCase() + '-' + new Date().getTime();
  sh.appendRow([id, kategori, nilai.trim(), bagian ? bagian.trim() : '']);
  return { success: true, dropdowns: getDropdowns() };
}

function updateDropdownItem(id, nilai, bagian) {
  const ss = getTargetSpreadsheet();
  const sh = ss.getSheetByName(SHEET_NAMES.DROPDOWNS);
  const data = sh.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(id)) {
      sh.getRange(i + 1, 3, 1, 2).setValues([[String(nilai || '').trim(), String(bagian || '').trim()]]);
      return { success: true, dropdowns: getDropdowns() };
    }
  }
  return { success: false, message: 'Data dropdown tidak ditemukan.' };
}

function importDropdownItems(kategori, items) {
  const ss = getTargetSpreadsheet();
  const sh = ss.getSheetByName(SHEET_NAMES.DROPDOWNS);
  const data = sh.getDataRange().getValues();
  const existing = {};
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][1]) === String(kategori)) {
      existing[String(data[i][2]).trim().toLowerCase()] = true;
    }
  }
  const rowsToAdd = [];
  const baseTs = new Date().getTime();
  (items || []).forEach((it, idx) => {
    const val = String(it.nilai || '').trim();
    const bag = String(it.bagian || '').trim();
    if (!val || existing[val.toLowerCase()]) return;
    existing[val.toLowerCase()] = true;
    const id = kategori.substring(0, 3).toUpperCase() + '-' + (baseTs + idx);
    rowsToAdd.push([id, kategori, val, bag]);
  });
  if (rowsToAdd.length > 0) {
    sh.getRange(sh.getLastRow() + 1, 1, rowsToAdd.length, 4).setValues(rowsToAdd);
  }
  return { success: true, addedCount: rowsToAdd.length, dropdowns: getDropdowns() };
}

function deleteDropdownItem(id) {
  const ss = getTargetSpreadsheet();
  const sh = ss.getSheetByName(SHEET_NAMES.DROPDOWNS);
  const data = sh.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(id)) {
      sh.deleteRow(i + 1);
      break;
    }
  }
  return { success: true, dropdowns: getDropdowns() };
}

function sortDropdownCategory(kategori, direction) {
  const ss = getTargetSpreadsheet();
  const sh = ss.getSheetByName(SHEET_NAMES.DROPDOWNS);
  const data = sh.getDataRange().getValues();
  const header = data[0].length >= 4 ? data[0].slice(0, 4) : ['ID', 'Kategori', 'Nilai', 'Bagian'];
  const others = [];
  const target = [];

  for (let i = 1; i < data.length; i++) {
    const row = [data[i][0], data[i][1], data[i][2], data[i][3] || ''];
    if (String(row[1]) === String(kategori)) {
      target.push(row);
    } else {
      others.push(row);
    }
  }

  target.sort((a, b) => {
    const cmp = String(a[2]).localeCompare(String(b[2]), 'id', { sensitivity: 'base' });
    return direction === 'desc' ? -cmp : cmp;
  });

  sh.clearContents();
  const allRows = [header].concat(others).concat(target);
  sh.getRange(1, 1, allRows.length, 4).setValues(allRows);
  return { success: true, dropdowns: getDropdowns() };
}

function getTemplates() {
  const ss = getTargetSpreadsheet();
  const sh = ss.getSheetByName(SHEET_NAMES.TEMPLATES);
  const data = sh.getDataRange().getValues();
  const list = [];
  for (let i = 1; i < data.length; i++) {
    if (!data[i][0]) continue;
    list.push({
      id: String(data[i][0]),
      namaDokumen: String(data[i][1]),
      fileName: String(data[i][2]),
      fileUrl: String(data[i][3]),
      fileId: String(data[i][4]),
      mimeType: String(data[i][5]),
      uploadedAt: String(data[i][6])
    });
  }
  return list;
}

function addTemplate(namaDokumen, base64Data, fileName, mimeType) {
  const uploadRes = uploadBase64ToDrive(base64Data, 'TEMPLATE_' + fileName, mimeType, 'Template Dokumen');
  const ss = getTargetSpreadsheet();
  const sh = ss.getSheetByName(SHEET_NAMES.TEMPLATES);
  const id = 'TPL-' + new Date().getTime();
  const nowStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'Asia/Jakarta', 'yyyy-MM-dd HH:mm');
  sh.appendRow([id, namaDokumen, fileName, uploadRes.fileUrl, uploadRes.fileId, mimeType, nowStr]);
  return { success: true, templates: getTemplates() };
}

function deleteTemplate(id) {
  const ss = getTargetSpreadsheet();
  const sh = ss.getSheetByName(SHEET_NAMES.TEMPLATES);
  const data = sh.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(id)) {
      sh.deleteRow(i + 1);
      break;
    }
  }
  return { success: true, templates: getTemplates() };
}

function getSettings() {
  const ss = getTargetSpreadsheet();
  const sh = ss.getSheetByName(SHEET_NAMES.SETTINGS);
  const data = sh.getDataRange().getValues();
  const settings = getDefaultSettingsObj();
  for (let i = 1; i < data.length; i++) {
    const k = String(data[i][0]);
    if (k) settings[k] = String(data[i][1] !== undefined ? data[i][1] : '');
  }
  return settings;
}

function saveSettings(newSettings) {
  const ss = getTargetSpreadsheet();
  const sh = ss.getSheetByName(SHEET_NAMES.SETTINGS);
  if (newSettings.spreadsheetUrl) {
    PropertiesService.getScriptProperties().setProperty('SPREADSHEET_URL', newSettings.spreadsheetUrl);
  }
  sh.clearContents();
  sh.appendRow(['Key', 'Value']);
  Object.keys(newSettings).forEach(k => {
    sh.appendRow([k, String(newSettings[k] !== undefined ? newSettings[k] : '')]);
  });
  return { success: true, settings: getSettings() };
}

function getPublicBranding() {
  initDatabase();
  const s = getSettings();
  return {
    appName: s.appName,
    instansiName: s.instansiName,
    appNameFontSize: s.appNameFontSize,
    appNameFontFamily: s.appNameFontFamily,
    themeColorId: s.themeColorId,
    appLogoType: s.appLogoType,
    appLogoPresetId: s.appLogoPresetId,
    appLogoCustomBase64: s.appLogoCustomBase64,
    appLogoSize: s.appLogoSize,
    loginImageBase64: s.loginImageBase64,
    loginImageSize: s.loginImageSize,
    loginBgColor1: s.loginBgColor1,
    loginBgColor2: s.loginBgColor2,
    loginBgImageBase64: s.loginBgImageBase64,
    loginCardBgColor: s.loginCardBgColor,
    loginCardTextColor: s.loginCardTextColor,
    loginCardBgImageBase64: s.loginCardBgImageBase64,
    loginBottomLogoBase64: s.loginBottomLogoBase64,
    loginBottomLogoSize: s.loginBottomLogoSize,
    webAppApiUrl: s.webAppApiUrl || ''
  };
}

function downloadLaporanZip(items, selectedBagian) {
  if (!items || !items.length) {
    return { success: false, message: 'Tidak ada data dokumen untuk diunduh.' };
  }
  const blobs = [];
  const usedNames = {};
  const makeUniqueName = (rawName) => {
    let name = rawName;
    let counter = 1;
    while (usedNames[name]) {
      const dotIdx = rawName.lastIndexOf('.');
      if (dotIdx > -1) {
        name = rawName.slice(0, dotIdx) + '_' + counter + rawName.slice(dotIdx);
      } else {
        name = rawName + '_' + counter;
      }
      counter++;
    }
    usedNames[name] = true;
    return name;
  };

  const isSingleBagian = !!(selectedBagian && String(selectedBagian).trim());
  items.forEach(item => {
    const safeNomor = String(item.nomorPerjalanan || 'Dokumen').replace(/[\\/:*?"<>|]+/g, '_');
    const safeBagian = String(item.bagian || 'Umum').replace(/[\\/:*?"<>|]+/g, '_').trim();
    const prefix = isSingleBagian ? '' : (safeBagian + '/');
    if (item.sptFileId) {
      try {
        const f = DriveApp.getFileById(item.sptFileId);
        const orig = item.sptFileName || f.getName() || 'SPT.pdf';
        const blob = f.getBlob().setName(makeUniqueName(prefix + safeNomor + '_SPT_' + orig));
        blobs.push(blob);
      } catch (e) {}
    }
    if (item.sppdFileId) {
      try {
        const f = DriveApp.getFileById(item.sppdFileId);
        const orig = item.sppdFileName || f.getName() || 'SPPD.pdf';
        const blob = f.getBlob().setName(makeUniqueName(prefix + safeNomor + '_SPPD_' + orig));
        blobs.push(blob);
      } catch (e) {}
    }
  });

  if (blobs.length === 0) {
    return { success: false, message: 'Tidak ada file dokumen SPT/SPPD di Google Drive untuk diunduh.' };
  }

  const safeBagName = isSingleBagian ? ('_' + String(selectedBagian).replace(/[\\/:*?"<>|\s]+/g, '_')) : '_Semua_Bagian';
  const zipName = 'Dokumen_SPT_SPPD' + safeBagName + '_' + Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'Asia/Jakarta', 'yyyyMMdd_HHmmss') + '.zip';
  const zipBlob = Utilities.zip(blobs, zipName);
  return {
    success: true,
    base64: Utilities.base64Encode(zipBlob.getBytes()),
    fileName: zipName,
    count: blobs.length
  };
}

function doPost(e) {
  const ALLOWED_FNS = {
    loginUser: loginUser,
    getInitialAppData: getInitialAppData,
    getNumberingConfigs: getNumberingConfigs,
    saveNumberingConfig: saveNumberingConfig,
    getNextQueueNumberPreview: getNextQueueNumberPreview,
    submitPerjalananDinas: submitPerjalananDinas,
    updatePerjalananDinas: updatePerjalananDinas,
    deletePerjalananDinas: deletePerjalananDinas,
    getPerjalananDinasList: getPerjalananDinasList,
    uploadDocumentForRow: uploadDocumentForRow,
    getUsersList: getUsersList,
    saveUser: saveUser,
    deleteUser: deleteUser,
    getDropdowns: getDropdowns,
    addDropdownItem: addDropdownItem,
    updateDropdownItem: updateDropdownItem,
    importDropdownItems: importDropdownItems,
    deleteDropdownItem: deleteDropdownItem,
    sortDropdownCategory: sortDropdownCategory,
    getTemplates: getTemplates,
    addTemplate: addTemplate,
    deleteTemplate: deleteTemplate,
    getSettings: getSettings,
    saveSettings: saveSettings,
    getPublicBranding: getPublicBranding,
    downloadLaporanZip: downloadLaporanZip
  };
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const body = JSON.parse(raw);
    const fnName = String(body.fn || '');
    const args = Array.isArray(body.args) ? body.args : [];
    if (!ALLOWED_FNS[fnName]) {
      return ContentService.createTextOutput(JSON.stringify({
        success: false,
        message: 'Fungsi API tidak dikenal: ' + fnName
      })).setMimeType(ContentService.MimeType.JSON);
    }
    const result = ALLOWED_FNS[fnName].apply(null, args);
    return ContentService.createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({
      success: false,
      message: err.message || String(err)
    })).setMimeType(ContentService.MimeType.JSON);
  }
}
