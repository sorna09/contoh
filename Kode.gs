// =========================================================================
// KONFIGURASI SISTEM (FLEKSIBEL: MODE JSON & GOOGLE SHEETS)
// =========================================================================
const CONFIG = {
  // Pilih 'json' untuk testing/GitHub aman, atau 'sheets' untuk produksi Google Sheets
  STORAGE_MODE: 'json',

  // Folder terpisah agar mode 'json' tidak mencampuri folder produksi utama
  FOLDER_NAME_SHEETS: 'Sistem_Pengamatan_Buah_MD2',
  FOLDER_NAME_JSON: 'Sistem_Pengamatan_Buah_MD2_DEV',
  ADMIN_JSON_NAME: 'admin.json',

  MODULES: {
    distribusi: {
      sheetName: 'Database_Pengamatan_Buah_MD2',
      jsonFileName: 'db_distribusi.json',
      propKey: 'SHEET_ID_DISTRIBUSI',
      jsonPropKey: 'JSON_DB_ID_DISTRIBUSI',
      defaultSettings: {
        Doc: 'F/RD/20',
        Rev: '0',
        Page: '1 of 1',
        Date: '13 Juli 2017'
      }
    },
    destructive: {
      sheetName: 'Database_Destructive_Panen',
      jsonFileName: 'db_destructive.json',
      propKey: 'SHEET_ID_DESTRUCTIVE',
      jsonPropKey: 'JSON_DB_ID_DESTRUCTIVE',
      defaultSettings: {
        Doc: 'F/RD/09',
        Rev: '0',
        Page: '1',
        Date: '17 Nov 2026'
      }
    }
  }
};

function isJsonMode() {
  return String(CONFIG.STORAGE_MODE || '').trim().toLowerCase() === 'json';
}

function getActiveFolderName() {
  return isJsonMode() ? CONFIG.FOLDER_NAME_JSON : CONFIG.FOLDER_NAME_SHEETS;
}

function normalizeFormType(formType) {
  return String(formType || '').trim().toLowerCase() === 'destructive'
    ? 'destructive'
    : 'distribusi';
}

function getModuleConfig(formType) {
  return normalizeFormType(formType) === 'destructive'
    ? CONFIG.MODULES.destructive
    : CONFIG.MODULES.distribusi;
}

function doGet(e) {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('Sistem Pengamatan Buah MD2 - PT. GGP')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function getPageContent(pageName) {
  const allowedPages = {
    'FormInputDistribusi': 'FormInputDistribusi',
    'FormDestructivePanen': 'FormDestructivePanen',
    'EditData': 'EditData',
    'Admin': 'Admin'
  };
  const target = allowedPages[pageName];
  if (!target) throw new Error('Halaman tidak ditemukan: ' + pageName);
  return HtmlService.createHtmlOutputFromFile(target).getContent();
}

function setupAwal() {
  initSystem('distribusi');
  initSystem('destructive');
  Logger.log('Kedua database berhasil diinisialisasi (' + CONFIG.STORAGE_MODE + ') di folder ' + getActiveFolderName());
}

function getOrCreateAppFolder() {
  const folderName = getActiveFolderName();
  const propKey = isJsonMode() ? 'APP_FOLDER_ID_JSON' : 'APP_FOLDER_ID';
  const props = PropertiesService.getScriptProperties();
  const savedFolderId = props.getProperty(propKey);

  if (savedFolderId) {
    try {
      const f = DriveApp.getFolderById(savedFolderId);
      if (!f.isTrashed()) return f;
    } catch (e) {}
  }

  const folders = DriveApp.getFoldersByName(folderName);
  const folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(folderName);
  props.setProperty(propKey, folder.getId());
  return folder;
}

// =========================================================================
// ADAPTER PENYIMPANAN JSON (UNTUK BACKUP / GITHUB / TESTING AMAN)
// =========================================================================
function createDefaultJsonDbObject(type) {
  const mod = getModuleConfig(type);
  return {
    settings: Object.assign({}, mod.defaultSettings),
    masterSubmissions: [],
    detailRows: []
  };
}

function getJsonDbFile(formType) {
  const type = normalizeFormType(formType);
  const mod = getModuleConfig(type);
  const props = PropertiesService.getScriptProperties();
  const savedId = props.getProperty(mod.jsonPropKey);

  if (savedId) {
    try {
      const f = DriveApp.getFileById(savedId);
      if (!f.isTrashed()) return f;
    } catch (e) {}
  }

  const folder = getOrCreateAppFolder();
  const files = folder.getFilesByName(mod.jsonFileName);
  while (files.hasNext()) {
    const f = files.next();
    if (!f.isTrashed()) {
      props.setProperty(mod.jsonPropKey, f.getId());
      return f;
    }
  }

  const initialContent = JSON.stringify(createDefaultJsonDbObject(type), null, 2);
  const created = folder.createFile(mod.jsonFileName, initialContent, MimeType.PLAIN_TEXT);
  props.setProperty(mod.jsonPropKey, created.getId());
  return created;
}

function readJsonDb(formType) {
  const type = normalizeFormType(formType);
  const file = getJsonDbFile(type);
  const raw = file.getBlob().getDataAsString().trim();
  if (!raw) return createDefaultJsonDbObject(type);

  const parsed = JSON.parse(raw);
  const def = createDefaultJsonDbObject(type);
  return {
    settings: Object.assign({}, def.settings, parsed.settings || {}),
    masterSubmissions: Array.isArray(parsed.masterSubmissions) ? parsed.masterSubmissions : [],
    detailRows: Array.isArray(parsed.detailRows) ? parsed.detailRows : []
  };
}

function writeJsonDb(formType, dbObj) {
  const type = normalizeFormType(formType);
  const file = getJsonDbFile(type);
  file.setContent(JSON.stringify(dbObj, null, 2));
}

// =========================================================================
// ADAPTER PENYIMPANAN GOOGLE SHEETS (PRODUKSI)
// =========================================================================
function getAppSpreadsheet(formType) {
  const type = normalizeFormType(formType);
  const mod = getModuleConfig(type);
  const props = PropertiesService.getScriptProperties();
  const savedId = props.getProperty(mod.propKey);

  if (savedId) {
    try {
      return SpreadsheetApp.openById(savedId);
    } catch (e) {}
  }

  const folder = getOrCreateAppFolder();
  const files = folder.getFilesByName(mod.sheetName);
  while (files.hasNext()) {
    const f = files.next();
    if (!f.isTrashed()) {
      props.setProperty(mod.propKey, f.getId());
      return SpreadsheetApp.openById(f.getId());
    }
  }

  const newSS = SpreadsheetApp.create(mod.sheetName);
  DriveApp.getFileById(newSS.getId()).moveTo(folder);
  props.setProperty(mod.propKey, newSS.getId());
  return newSS;
}

function formatDateWIB(val, pattern) {
  if (!val) return '';
  if (val instanceof Date && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, 'GMT+7', pattern || 'dd-MM-yyyy');
  }
  const s = String(val).trim();
  if (/^\d{4}-\d{2}-\d{2}/.test(s)) {
    const parts = s.substring(0, 10).split('-');
    if ((pattern || 'dd-MM-yyyy') === 'dd-MM-yyyy') {
      return `${parts[2]}-${parts[1]}-${parts[0]}`;
    }
    return s.substring(0, 10);
  }
  return s;
}

function formatDateInputISO(val) {
  if (!val) return '';
  if (val instanceof Date && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, 'GMT+7', 'yyyy-MM-dd');
  }
  const s = String(val).trim();
  if (/^\d{4}-\d{2}-\d{2}/.test(s)) return s.substring(0, 10);
  const m = s.match(/^(\d{2})-(\d{2})-(\d{4})$/);
  if (m) return `${m[3]}-${m[2]}-${m[1]}`;
  return '';
}

function initSystem(formType) {
  const type = normalizeFormType(formType);
  if (isJsonMode()) {
    getJsonDbFile(type);
    findAdminJsonFile();
    return;
  }

  const mod = getModuleConfig(type);
  const ss = getAppSpreadsheet(type);

  let masterSheet = ss.getSheetByName('Master_Submissions');
  if (!masterSheet) {
    masterSheet = ss.insertSheet('Master_Submissions');
    masterSheet.appendRow([
      'Submission_ID', 'Timestamp', 'Percobaan', 'Lokasi',
      'Tgl_Pengamatan', 'Umur_Tanaman', 'Total_Baris', 'Doc', 'Rev', 'Page', 'Doc_Date'
    ]);
    masterSheet.setFrozenRows(1);
  }

  let detailSheet = ss.getSheetByName('Detail_Rows');
  if (type === 'destructive') {
    if (!detailSheet) {
      detailSheet = ss.insertSheet('Detail_Rows');
      detailSheet.appendRow([
        'Submission_ID', 'No', 'Treat',
        'DLeaf_P', 'DLeaf_L', 'DLeaf_Index', 'DLeaf_Warna', 'DLeaf_Brt',
        'Berat_Total_Tan', 'Berat_Btg',
        'Daun_Brt', 'Daun_Jml',
        'Buah_Berat', 'Buah_Msk',
        'Crown_Berat', 'Crown_Ket',
        'Sucker_Brt', 'Sucker_Jml',
        'Keterangan'
      ]);
      detailSheet.setFrozenRows(1);
    }
  } else {
    if (!detailSheet) {
      detailSheet = ss.insertSheet('Detail_Rows');
      detailSheet.appendRow([
        'Submission_ID', 'No', 'Treat', 'Berat_Buah', 'Berat_Crown',
        'Panjang_Buah', 'Panjang_Crown', 'Diameter', 'Kemasakan',
        'Sigma_Mata', 'Grade', 'Apung', 'Tenggelam', 'Keterangan'
      ]);
      detailSheet.setFrozenRows(1);
    } else if (detailSheet.getLastColumn() < 14) {
      detailSheet.getRange(1, 14).setValue('Keterangan');
    }
  }

  let setSheet = ss.getSheetByName('Settings');
  if (!setSheet) {
    setSheet = ss.insertSheet('Settings');
    setSheet.appendRow(['Key', 'Value']);
    setSheet.appendRow(['Doc', mod.defaultSettings.Doc]);
    setSheet.appendRow(['Rev', mod.defaultSettings.Rev]);
    setSheet.appendRow(['Page', mod.defaultSettings.Page]);
    setSheet.appendRow(['Date', mod.defaultSettings.Date]);
  }

  findAdminJsonFile();
}

function getDocSettings(formType) {
  const type = normalizeFormType(formType);
  const mod = getModuleConfig(type);
  const cache = CacheService.getScriptCache();
  const cacheKey = 'doc_settings_' + CONFIG.STORAGE_MODE + '_' + type;
  const cached = cache.get(cacheKey);
  if (cached) return JSON.parse(cached);

  if (isJsonMode()) {
    const db = readJsonDb(type);
    const settings = Object.assign({}, mod.defaultSettings, db.settings || {});
    cache.put(cacheKey, JSON.stringify(settings), 600);
    return settings;
  }

  const ss = getAppSpreadsheet(type);
  let sheet = ss.getSheetByName('Settings');
  if (!sheet) { initSystem(type); sheet = ss.getSheetByName('Settings'); }

  const data = sheet.getDataRange().getValues();
  const settings = Object.assign({}, mod.defaultSettings);
  for (let i = 1; i < data.length; i++) {
    if (data[i][0]) settings[data[i][0]] = data[i][1];
  }
  cache.put(cacheKey, JSON.stringify(settings), 600);
  return settings;
}

function updateDocSettings(newSettings, formType) {
  const type = normalizeFormType(formType);
  const cacheKey = 'doc_settings_' + CONFIG.STORAGE_MODE + '_' + type;

  if (isJsonMode()) {
    const db = readJsonDb(type);
    db.settings = Object.assign({}, db.settings, newSettings || {});
    writeJsonDb(type, db);
    CacheService.getScriptCache().put(cacheKey, JSON.stringify(db.settings), 600);
    return { success: true, message: 'Header dokumen (JSON) berhasil diperbarui!' };
  }

  const ss = getAppSpreadsheet(type);
  let sheet = ss.getSheetByName('Settings');
  if (!sheet) { initSystem(type); sheet = ss.getSheetByName('Settings'); }

  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    const key = data[i][0];
    if (newSettings && newSettings[key] !== undefined) {
      sheet.getRange(i + 1, 2).setValue(newSettings[key]);
    }
  }
  CacheService.getScriptCache().put(cacheKey, JSON.stringify(newSettings || {}), 600);
  return { success: true, message: 'Header dokumen berhasil diperbarui!' };
}

function findAdminJsonFile() {
  const props = PropertiesService.getScriptProperties();
  const savedId = props.getProperty('ADMIN_JSON_ID');
  if (savedId) {
    try {
      const f = DriveApp.getFileById(savedId);
      if (!f.isTrashed()) return f;
    } catch (e) {}
  }

  const folder = getOrCreateAppFolder();
  const folderFiles = folder.getFilesByName(CONFIG.ADMIN_JSON_NAME);
  while (folderFiles.hasNext()) {
    const f = folderFiles.next();
    if (!f.isTrashed() && !f.getBlob().getDataAsString().trim().startsWith('%PDF')) {
      props.setProperty('ADMIN_JSON_ID', f.getId());
      return f;
    }
  }

  const allFiles = DriveApp.getFilesByName(CONFIG.ADMIN_JSON_NAME);
  while (allFiles.hasNext()) {
    const f = allFiles.next();
    if (!f.isTrashed() && !f.getBlob().getDataAsString().trim().startsWith('%PDF')) {
      props.setProperty('ADMIN_JSON_ID', f.getId());
      return f;
    }
  }

  const defaultAdmin = JSON.stringify({
    admins: [{ username: "admin", password: "123", nama: "Administrator Utama" }]
  }, null, 2);
  const created = folder.createFile(CONFIG.ADMIN_JSON_NAME, defaultAdmin, MimeType.PLAIN_TEXT);
  props.setProperty('ADMIN_JSON_ID', created.getId());
  return created;
}

function readAdminList(forceRefresh) {
  const cache = CacheService.getScriptCache();
  if (!forceRefresh) {
    const cached = cache.get('admin_list_cache');
    if (cached) return JSON.parse(cached);
  }
  const file = findAdminJsonFile();
  if (!file) throw new Error('File admin.json tidak ditemukan.');
  const jsonData = JSON.parse(file.getBlob().getDataAsString());
  const adminList = Array.isArray(jsonData) ? jsonData : (jsonData.admins || []);
  cache.put('admin_list_cache', JSON.stringify(adminList), 300);
  return adminList;
}

function verifyAdminLogin(username, password) {
  try {
    const cleanU = String(username || '').trim();
    const cleanP = String(password || '').trim();
    let adminList = readAdminList(false);
    let found = adminList.find(a =>
      String(a.username || '').trim() === cleanU &&
      String(a.password || '').trim() === cleanP
    );
    if (!found) {
      adminList = readAdminList(true);
      found = adminList.find(a =>
        String(a.username || '').trim() === cleanU &&
        String(a.password || '').trim() === cleanP
      );
    }
    return found
      ? { success: true, nama: found.nama || found.username }
      : { success: false, message: 'Username atau Password salah!' };
  } catch (e) {
    CacheService.getScriptCache().remove('admin_list_cache');
    return { success: false, message: 'Error membaca admin.json: ' + e.message };
  }
}

function loginAndGetDashboard(username, password, formType) {
  try {
    const auth = verifyAdminLogin(username, password);
    if (!auth || !auth.success) {
      return {
        success: false,
        message: (auth && auth.message) || 'Username atau Password salah!'
      };
    }
    const bundle = getDashboardBundle(formType || 'distribusi');
    return {
      success: true,
      nama: String(auth.nama || auth.username || 'Admin'),
      bundle: JSON.parse(JSON.stringify(bundle || {}))
    };
  } catch (err) {
    return {
      success: false,
      message: 'Gagal memuat dashboard: ' + (err && err.message ? err.message : String(err))
    };
  }
}

function buildDetailRowsArray(type, subId, validRows) {
  if (type === 'destructive') {
    return validRows.map(r => [
      subId, r.no, r.treat || '',
      r.dleafP || '', r.dleafL || '', r.dleafIndex || '', r.dleafWarna || '', r.dleafBrt || '',
      r.beratTotalTan || '', r.beratBtg || '',
      r.daunBrt || '', r.daunJml || '',
      r.buahBerat || '', r.buahMsk || '',
      r.crownBerat || '', r.crownKet || '',
      r.suckerBrt || '', r.suckerJml || '',
      r.keterangan || ''
    ]);
  }
  return validRows.map(r => [
    subId, r.no, r.treat || '', r.beratBuah || '', r.beratCrown || '',
    r.panjangBuah || '', r.panjangCrown || '', r.diameter || '', r.kemasakan || '',
    r.sigmaMata || '', r.grade || '', r.apung ? 'v' : '', r.tenggelam ? 'v' : '', r.keterangan || ''
  ]);
}

function buildDetailObjectsForJson(type, subId, validRows) {
  if (type === 'destructive') {
    return validRows.map(r => ({
      Submission_ID: subId,
      No: r.no,
      Treat: r.treat || '',
      DLeaf_P: r.dleafP || '',
      DLeaf_L: r.dleafL || '',
      DLeaf_Index: r.dleafIndex || '',
      DLeaf_Warna: r.dleafWarna || '',
      DLeaf_Brt: r.dleafBrt || '',
      Berat_Total_Tan: r.beratTotalTan || '',
      Berat_Btg: r.beratBtg || '',
      Daun_Brt: r.daunBrt || '',
      Daun_Jml: r.daunJml || '',
      Buah_Berat: r.buahBerat || '',
      Buah_Msk: r.buahMsk || '',
      Crown_Berat: r.crownBerat || '',
      Crown_Ket: r.crownKet || '',
      Sucker_Brt: r.suckerBrt || '',
      Sucker_Jml: r.suckerJml || '',
      Keterangan: r.keterangan || ''
    }));
  }
  return validRows.map(r => ({
    Submission_ID: subId,
    No: r.no,
    Treat: r.treat || '',
    Berat_Buah: r.beratBuah || '',
    Berat_Crown: r.beratCrown || '',
    Panjang_Buah: r.panjangBuah || '',
    Panjang_Crown: r.panjangCrown || '',
    Diameter: r.diameter || '',
    Kemasakan: r.kemasakan || '',
    Sigma_Mata: r.sigmaMata || '',
    Grade: r.grade || '',
    Apung: r.apung ? 'v' : '',
    Tenggelam: r.tenggelam ? 'v' : '',
    Keterangan: r.keterangan || ''
  }));
}

function filterValidRows(type, rows) {
  if (type === 'destructive') {
    return (rows || []).filter(r =>
      r.treat || r.dleafP || r.dleafL || r.dleafIndex || r.dleafWarna || r.dleafBrt ||
      r.beratTotalTan || r.beratBtg || r.daunBrt || r.daunJml ||
      r.buahBerat || r.buahMsk || r.crownBerat || r.crownKet ||
      r.suckerBrt || r.suckerJml || r.keterangan
    );
  }
  return (rows || []).filter(r =>
    r.treat || r.beratBuah || r.beratCrown || r.panjangBuah || r.panjangCrown ||
    r.diameter || r.kemasakan || r.sigmaMata || r.grade || r.apung || r.tenggelam || r.keterangan
  );
}

function submitFormObservation(payload, formType) {
  const safePayload = (payload && typeof payload === 'object') ? payload : {};
  const type = normalizeFormType(formType || safePayload.formType);
  const mod = getModuleConfig(type);

  const validRows = filterValidRows(type, safePayload.rows);
  if (validRows.length === 0) {
    return { success: false, message: 'Minimal isi 1 baris data tabel sebelum mengirim!' };
  }

  const docSettings = getDocSettings(type);
  const subId = 'SUB-' + Utilities.formatDate(new Date(), 'GMT+7', 'yyyyMMdd-HHmmss') + '-' + Math.floor(Math.random() * 100);
  const timestamp = Utilities.formatDate(new Date(), 'GMT+7', 'yyyy-MM-dd HH:mm:ss');

  if (isJsonMode()) {
    const db = readJsonDb(type);
    db.masterSubmissions.push({
      Submission_ID: subId,
      Timestamp: timestamp,
      Percobaan: safePayload.percobaan || '',
      Lokasi: safePayload.lokasi || '',
      Tgl_Pengamatan: safePayload.tglPengamatan || '',
      Umur_Tanaman: safePayload.umurTanaman || '',
      Total_Baris: validRows.length,
      Doc: docSettings.Doc || mod.defaultSettings.Doc,
      Rev: docSettings.Rev || mod.defaultSettings.Rev,
      Page: docSettings.Page || mod.defaultSettings.Page,
      Doc_Date: docSettings.Date || mod.defaultSettings.Date
    });
    const newDetails = buildDetailObjectsForJson(type, subId, validRows);
    db.detailRows = db.detailRows.concat(newDetails);
    writeJsonDb(type, db);
    return { success: true, submissionId: subId };
  }

  const ss = getAppSpreadsheet(type);
  let masterSheet = ss.getSheetByName('Master_Submissions');
  let detailSheet = ss.getSheetByName('Detail_Rows');
  if (!masterSheet || !detailSheet) {
    initSystem(type);
    masterSheet = ss.getSheetByName('Master_Submissions');
    detailSheet = ss.getSheetByName('Detail_Rows');
  } else if (type === 'distribusi' && detailSheet.getLastColumn() < 14) {
    detailSheet.getRange(1, 14).setValue('Keterangan');
  }

  masterSheet.appendRow([
    subId, timestamp, safePayload.percobaan || '', safePayload.lokasi || '',
    safePayload.tglPengamatan || '', safePayload.umurTanaman || '', validRows.length,
    docSettings.Doc || mod.defaultSettings.Doc,
    docSettings.Rev || mod.defaultSettings.Rev,
    docSettings.Page || mod.defaultSettings.Page,
    docSettings.Date || mod.defaultSettings.Date
  ]);

  const rowsToInsert = buildDetailRowsArray(type, subId, validRows);
  if (rowsToInsert.length > 0) {
    const startRow = detailSheet.getLastRow() + 1;
    detailSheet.getRange(startRow, 1, rowsToInsert.length, rowsToInsert[0].length).setValues(rowsToInsert);
  }
  SpreadsheetApp.flush();

  return { success: true, submissionId: subId };
}

// =========================================================================
// FITUR KOREKSI / EDIT DATA TERKIRIM (TANPA MENGGANDAKAN DATA)
// =========================================================================
function searchSubmissionsForEdit(formType, keyword) {
  const type = normalizeFormType(formType);
  const dash = getAdminDashboardData(type);
  const kw = String(keyword || '').trim().toLowerCase();

  const matches = (dash.submissions || []).filter(item => {
    if (!kw) return true;
    return (
      String(item.lokasi || '').toLowerCase().includes(kw) ||
      String(item.tglPengamatan || '').toLowerCase().includes(kw) ||
      String(item.percobaan || '').toLowerCase().includes(kw) ||
      String(item.timestamp || '').toLowerCase().includes(kw)
    );
  });

  return { success: true, formType: type, items: matches };
}

function getSubmissionForEdit(subId, formType) {
  try {
    const type = normalizeFormType(formType);
    const targetId = String(subId || '').trim();
    if (!targetId) {
      return { success: false, message: 'ID data kosong.' };
    }

    const exp = getExportDataPayload([targetId], type);
    if (!exp || !exp.success || !Array.isArray(exp.records) || exp.records.length === 0) {
      return { success: false, message: 'Data pengamatan tidak ditemukan untuk ID: ' + targetId };
    }

    const rec = exp.records[0];
    const isoDate = formatDateInputISO(rec.tglPengamatan);

    const safeRows = (Array.isArray(rec.rows) ? rec.rows : []).map((r, idx) => {
      const cleaned = {};
      Object.keys(r || {}).forEach(k => {
        const v = r[k];
        if (v === null || v === undefined) {
          cleaned[k] = '';
        } else if (typeof v === 'boolean' || typeof v === 'number') {
          cleaned[k] = v;
        } else {
          cleaned[k] = String(v);
        }
      });
      if (!cleaned.no) cleaned.no = idx + 1;
      return cleaned;
    });

    const cleanRecord = {
      formType: type,
      subId: String(rec.subId || targetId),
      percobaan: String(rec.percobaan || ''),
      lokasi: String(rec.lokasi || ''),
      tglPengamatan: String(rec.tglPengamatan || ''),
      tglPengamatanIso: String(isoDate || ''),
      umurTanaman: String(rec.umurTanaman || ''),
      doc: String(rec.doc || ''),
      rev: String(rec.rev || ''),
      page: String(rec.page || ''),
      docDate: String(rec.docDate || ''),
      rows: safeRows
    };

    return JSON.parse(JSON.stringify({
      success: true,
      formType: type,
      record: cleanRecord
    }));
  } catch (err) {
    return {
      success: false,
      message: 'Gagal membaca detail data: ' + (err && err.message ? err.message : String(err))
    };
  }
}

function updateSubmittedObservation(payload, formType) {
  try {
    const type = normalizeFormType(formType);
    const subId = String((payload && payload.subId) || '').trim();
    if (!subId) {
      return { success: false, message: 'ID data (Submission_ID) tidak valid.' };
    }

    const validRows = filterValidRows(type, payload.rows);
    if (validRows.length === 0) {
      return { success: false, message: 'Minimal isi 1 baris data tabel sebelum menyimpan perubahan!' };
    }

    const updatedAt = Utilities.formatDate(new Date(), 'GMT+7', 'yyyy-MM-dd HH:mm:ss');

    if (isJsonMode()) {
      const db = readJsonDb(type);
      const mIdx = db.masterSubmissions.findIndex(m => String(m.Submission_ID || '').trim() === subId);
      if (mIdx === -1) {
        return { success: false, message: 'Data induk di database JSON tidak ditemukan.' };
      }

      db.masterSubmissions[mIdx].Timestamp = updatedAt;
      db.masterSubmissions[mIdx].Percobaan = String(payload.percobaan || '');
      db.masterSubmissions[mIdx].Lokasi = String(payload.lokasi || '');
      db.masterSubmissions[mIdx].Tgl_Pengamatan = String(payload.tglPengamatan || '');
      db.masterSubmissions[mIdx].Umur_Tanaman = String(payload.umurTanaman || '');
      db.masterSubmissions[mIdx].Total_Baris = validRows.length;

      const keptDetails = db.detailRows.filter(d => String(d.Submission_ID || '').trim() !== subId);
      const updatedDetails = buildDetailObjectsForJson(type, subId, validRows);
      db.detailRows = keptDetails.concat(updatedDetails);

      writeJsonDb(type, db);
      return { success: true, message: 'Perubahan data (JSON) berhasil disimpan tanpa menggandakan data!' };
    }

    const ss = getAppSpreadsheet(type);
    const masterSheet = ss.getSheetByName('Master_Submissions');
    const detailSheet = ss.getSheetByName('Detail_Rows');
    if (!masterSheet || !detailSheet) {
      return { success: false, message: 'Sheet database tidak ditemukan.' };
    }

    const masterLastRow = masterSheet.getLastRow();
    let masterRowIndex = -1;
    if (masterLastRow > 1) {
      const ids = masterSheet.getRange(2, 1, masterLastRow - 1, 1).getValues();
      for (let i = 0; i < ids.length; i++) {
        if (String(ids[i][0] || '').trim() === subId) {
          masterRowIndex = i + 2;
          break;
        }
      }
    }

    if (masterRowIndex === -1) {
      return { success: false, message: 'Data induk di Master_Submissions tidak ditemukan.' };
    }

    masterSheet.getRange(masterRowIndex, 2, 1, 6).setValues([[
      updatedAt,
      String(payload.percobaan || ''),
      String(payload.lokasi || ''),
      String(payload.tglPengamatan || ''),
      String(payload.umurTanaman || ''),
      validRows.length
    ]]);

    const detailLastRow = detailSheet.getLastRow();
    const numCols = Math.max(detailSheet.getLastColumn(), type === 'destructive' ? 19 : 14);
    const newDetailRows = buildDetailRowsArray(type, subId, validRows).map(row => {
      const padded = row.slice();
      while (padded.length < numCols) padded.push('');
      return padded.slice(0, numCols);
    });

    if (detailLastRow > 1) {
      const existingAll = detailSheet.getRange(2, 1, detailLastRow - 1, numCols).getValues();
      const keptRows = existingAll.filter(r => String(r[0] || '').trim() !== subId);
      const combinedRows = keptRows.concat(newDetailRows);

      detailSheet.getRange(2, 1, detailLastRow - 1, numCols).clearContent();
      if (combinedRows.length > 0) {
        detailSheet.getRange(2, 1, combinedRows.length, numCols).setValues(combinedRows);
      }
    } else if (newDetailRows.length > 0) {
      detailSheet.getRange(2, 1, newDetailRows.length, numCols).setValues(newDetailRows);
    }

    SpreadsheetApp.flush();
    return { success: true, message: 'Perubahan data berhasil disimpan tanpa menggandakan data!' };
  } catch (err) {
    return {
      success: false,
      message: 'Gagal menyimpan perubahan: ' + (err && err.message ? err.message : String(err))
    };
  }
}

function getAdminDashboardData(formType) {
  const type = normalizeFormType(formType);
  const todayStr = Utilities.formatDate(new Date(), 'GMT+7', 'yyyy-MM-dd');

  if (isJsonMode()) {
    const db = readJsonDb(type);
    const list = [];
    let todayCount = 0;

    (db.masterSubmissions || []).forEach(m => {
      if (!m || !m.Submission_ID) return;
      const ts = String(m.Timestamp || '');
      if (ts.startsWith(todayStr)) todayCount++;

      list.push({
        subId: String(m.Submission_ID).trim(),
        timestamp: ts,
        percobaan: String(m.Percobaan || ''),
        lokasi: String(m.Lokasi || ''),
        tglPengamatan: formatDateWIB(m.Tgl_Pengamatan, 'dd-MM-yyyy'),
        umurTanaman: String(m.Umur_Tanaman || ''),
        totalBaris: Number(m.Total_Baris || 0),
        doc: String(m.Doc || ''),
        rev: String(m.Rev || ''),
        page: String(m.Page || ''),
        docDate: formatDateWIB(m.Doc_Date, 'dd-MM-yyyy')
      });
    });

    return { totalAll: list.length, totalToday: todayCount, submissions: list.reverse() };
  }

  const ss = getAppSpreadsheet(type);
  let masterSheet = ss.getSheetByName('Master_Submissions');
  if (!masterSheet) { initSystem(type); masterSheet = ss.getSheetByName('Master_Submissions'); }

  const lastRow = masterSheet.getLastRow();
  if (lastRow <= 1) {
    return { totalAll: 0, totalToday: 0, submissions: [] };
  }

  const data = masterSheet.getRange(2, 1, lastRow - 1, 11).getValues();
  const list = [];
  let todayCount = 0;

  for (let i = 0; i < data.length; i++) {
    const row = data[i];
    if (!row[0]) continue;
    const ts = String(row[1]);
    if (ts.startsWith(todayStr)) todayCount++;

    list.push({
      subId: String(row[0]).trim(),
      timestamp: ts,
      percobaan: String(row[2] || ''),
      lokasi: String(row[3] || ''),
      tglPengamatan: formatDateWIB(row[4], 'dd-MM-yyyy'),
      umurTanaman: String(row[5] || ''),
      totalBaris: Number(row[6] || 0),
      doc: String(row[7] || ''),
      rev: String(row[8] || ''),
      page: String(row[9] || ''),
      docDate: formatDateWIB(row[10], 'dd-MM-yyyy')
    });
  }

  return { totalAll: list.length, totalToday: todayCount, submissions: list.reverse() };
}

function getDashboardBundle(formType) {
  const type = normalizeFormType(formType);
  const settings = getDocSettings(type);
  const dash = getAdminDashboardData(type);
  return {
    formType: type,
    settings: settings,
    totalAll: dash.totalAll,
    totalToday: dash.totalToday,
    submissions: dash.submissions
  };
}

function getExportDataPayload(subIds, formType) {
  const type = normalizeFormType(formType);
  const mod = getModuleConfig(type);

  if (isJsonMode()) {
    const db = readJsonDb(type);
    const detailBySubId = {};

    (db.detailRows || []).forEach(r => {
      const id = String(r.Submission_ID || '').trim();
      if (!id) return;
      if (!detailBySubId[id]) detailBySubId[id] = [];

      if (type === 'destructive') {
        detailBySubId[id].push({
          no: r.No, treat: r.Treat || '',
          dleafP: r.DLeaf_P || '', dleafL: r.DLeaf_L || '', dleafIndex: r.DLeaf_Index || '',
          dleafWarna: r.DLeaf_Warna || '', dleafBrt: r.DLeaf_Brt || '',
          beratTotalTan: r.Berat_Total_Tan || '', beratBtg: r.Berat_Btg || '',
          daunBrt: r.Daun_Brt || '', daunJml: r.Daun_Jml || '',
          buahBerat: r.Buah_Berat || '', buahMsk: r.Buah_Msk || '',
          crownBerat: r.Crown_Berat || '', crownKet: r.Crown_Ket || '',
          suckerBrt: r.Sucker_Brt || '', suckerJml: r.Sucker_Jml || '',
          keterangan: r.Keterangan || ''
        });
      } else {
        detailBySubId[id].push({
          no: r.No, treat: r.Treat || '',
          beratBuah: r.Berat_Buah || '', beratCrown: r.Berat_Crown || '',
          panjangBuah: r.Panjang_Buah || '', panjangCrown: r.Panjang_Crown || '',
          diameter: r.Diameter || '', kemasakan: r.Kemasakan || '',
          sigmaMata: r.Sigma_Mata || '', grade: r.Grade || '',
          apung: r.Apung || '', tenggelam: r.Tenggelam || '',
          keterangan: r.Keterangan || ''
        });
      }
    });

    let requestedIds = Array.isArray(subIds) ? subIds.map(x => String(x || '').trim()).filter(Boolean) : [];
    if (requestedIds.length === 0) {
      requestedIds = (db.masterSubmissions || []).map(r => String(r.Submission_ID || '').trim()).filter(Boolean);
    }

    const records = [];
    requestedIds.forEach(id => {
      const mRow = (db.masterSubmissions || []).find(r => String(r.Submission_ID || '').trim() === id);
      if (!mRow) return;

      records.push({
        formType: type,
        subId: String(mRow.Submission_ID).trim(),
        percobaan: String(mRow.Percobaan || ''),
        lokasi: String(mRow.Lokasi || ''),
        tglPengamatan: formatDateWIB(mRow.Tgl_Pengamatan, 'dd-MM-yyyy'),
        umurTanaman: String(mRow.Umur_Tanaman || ''),
        doc: String(mRow.Doc || mod.defaultSettings.Doc),
        rev: String(mRow.Rev !== undefined && mRow.Rev !== null ? mRow.Rev : mod.defaultSettings.Rev),
        page: String(mRow.Page || mod.defaultSettings.Page),
        docDate: formatDateWIB(mRow.Doc_Date, 'dd-MM-yyyy'),
        rows: detailBySubId[id] || []
      });
    });

    return { success: true, formType: type, records: records };
  }

  const ss = getAppSpreadsheet(type);
  const masterSheet = ss.getSheetByName('Master_Submissions');
  const detailSheet = ss.getSheetByName('Detail_Rows');

  const masterData = (masterSheet && masterSheet.getLastRow() > 1)
    ? masterSheet.getRange(2, 1, masterSheet.getLastRow() - 1, 11).getValues()
    : [];

  const expectedCols = type === 'destructive' ? 19 : 14;
  const actualCols = detailSheet ? Math.max(detailSheet.getLastColumn(), expectedCols) : expectedCols;
  const detailData = (detailSheet && detailSheet.getLastRow() > 1)
    ? detailSheet.getRange(2, 1, detailSheet.getLastRow() - 1, actualCols).getValues()
    : [];

  const detailBySubId = {};
  for (let i = 0; i < detailData.length; i++) {
    const r = detailData[i];
    const id = String(r[0] || '').trim();
    if (!id) continue;
    if (!detailBySubId[id]) detailBySubId[id] = [];

    if (type === 'destructive') {
      detailBySubId[id].push({
        no: r[1], treat: r[2],
        dleafP: r[3], dleafL: r[4], dleafIndex: r[5], dleafWarna: r[6], dleafBrt: r[7],
        beratTotalTan: r[8], beratBtg: r[9],
        daunBrt: r[10], daunJml: r[11],
        buahBerat: r[12], buahMsk: r[13],
        crownBerat: r[14], crownKet: r[15],
        suckerBrt: r[16], suckerJml: r[17],
        keterangan: r[18] || ''
      });
    } else {
      detailBySubId[id].push({
        no: r[1], treat: r[2], beratBuah: r[3], beratCrown: r[4],
        panjangBuah: r[5], panjangCrown: r[6], diameter: r[7],
        kemasakan: r[8], sigmaMata: r[9], grade: r[10],
        apung: r[11], tenggelam: r[12], keterangan: r[13] || ''
      });
    }
  }

  let requestedIds = Array.isArray(subIds) ? subIds.map(x => String(x || '').trim()).filter(Boolean) : [];
  if (requestedIds.length === 0) {
    requestedIds = masterData.map(r => String(r[0] || '').trim()).filter(Boolean);
  }

  const records = [];
  requestedIds.forEach(id => {
    const mRow = masterData.find(r => String(r[0] || '').trim() === id);
    if (!mRow) return;

    records.push({
      formType: type,
      subId: String(mRow[0]).trim(),
      percobaan: String(mRow[2] || ''),
      lokasi: String(mRow[3] || ''),
      tglPengamatan: formatDateWIB(mRow[4], 'dd-MM-yyyy'),
      umurTanaman: String(mRow[5] || ''),
      doc: String(mRow[7] || mod.defaultSettings.Doc),
      rev: String(mRow[8] || mod.defaultSettings.Rev),
      page: String(mRow[9] || mod.defaultSettings.Page),
      docDate: formatDateWIB(mRow[10], 'dd-MM-yyyy'),
      rows: detailBySubId[id] || []
    });
  });

  return { success: true, formType: type, records: records };
}

function getLogoBase64() {
  try {
    const cache = CacheService.getScriptCache();
    const cachedLogo = cache.get('logo_base64_cache');
    if (cachedLogo) return JSON.parse(cachedLogo);

    const props = PropertiesService.getScriptProperties();
    const savedLogoId = props.getProperty('LOGO_FILE_ID');
    if (savedLogoId) {
      try {
        const f = DriveApp.getFileById(savedLogoId);
        if (!f.isTrashed()) {
          const mimeType = f.getName().toLowerCase().endsWith('.png') ? 'image/png' : 'image/jpeg';
          const result = {
            found: true,
            mimeType: mimeType,
            base64: Utilities.base64Encode(f.getBlob().getBytes())
          };
          cache.put('logo_base64_cache', JSON.stringify(result), 600);
          return result;
        }
      } catch (e) {}
    }

    const folder = getOrCreateAppFolder();
    const candidates = ['logo.jpg', 'logo.jpeg', 'logo.png'];
    for (let i = 0; i < candidates.length; i++) {
      const name = candidates[i];
      let files = folder.getFilesByName(name);
      if (!files.hasNext()) files = DriveApp.getFilesByName(name);
      while (files.hasNext()) {
        const f = files.next();
        if (!f.isTrashed()) {
          props.setProperty('LOGO_FILE_ID', f.getId());
          const mimeType = name.endsWith('.png') ? 'image/png' : 'image/jpeg';
          const result = {
            found: true,
            mimeType: mimeType,
            base64: Utilities.base64Encode(f.getBlob().getBytes())
          };
          cache.put('logo_base64_cache', JSON.stringify(result), 600);
          return result;
        }
      }
    }
  } catch (e) {}

  return { found: false };
}

function doPost(e) {
  try {
    let rawBody = '';
    if (e && e.postData && typeof e.postData.contents === 'string' && e.postData.contents.trim()) {
      rawBody = e.postData.contents.trim();
    } else if (e && e.parameter && typeof e.parameter.data === 'string' && e.parameter.data.trim()) {
      rawBody = e.parameter.data.trim();
    }

    if (!rawBody) {
      return ContentService
        .createTextOutput(JSON.stringify({ success: false, message: 'Data kiriman kosong.' }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    const data = JSON.parse(rawBody);
    const formType = normalizeFormType(data.formType || (data.payload && data.payload.formType));
    const payload = (data.payload && typeof data.payload === 'object') ? data.payload : data;

    const result = submitFormObservation(payload, formType);
    return ContentService
      .createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({
        success: false,
        message: 'Gagal memproses data di server: ' + (err && err.message ? err.message : String(err))
      }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function clearAllSubmissions(formType) {
  const type = normalizeFormType(formType);

  if (isJsonMode()) {
    const db = readJsonDb(type);
    db.masterSubmissions = [];
    db.detailRows = [];
    writeJsonDb(type, db);
    return { success: true, message: 'Semua data riwayat pengamatan (JSON) berhasil dihapus!' };
  }

  const ss = getAppSpreadsheet(type);
  const masterSheet = ss.getSheetByName('Master_Submissions');
  const detailSheet = ss.getSheetByName('Detail_Rows');

  if (masterSheet && masterSheet.getLastRow() > 1) {
    masterSheet.deleteRows(2, masterSheet.getLastRow() - 1);
  }
  if (detailSheet && detailSheet.getLastRow() > 1) {
    detailSheet.deleteRows(2, detailSheet.getLastRow() - 1);
  }
  SpreadsheetApp.flush();

  return { success: true, message: 'Semua data riwayat pengamatan berhasil dihapus!' };
}
