/**
 * Code.gs
 * Backend Google Apps Script untuk Aplikasi Administrasi & Penilaian PAI SD (Kelas 1-6)
 * Terintegrasi penuh dengan Google Sheets Database, Antigravity IDE / clasp,
 * Backup Drive JSON, dan Reset Aman dengan Konfirmasi Ganda + Auto-Backup.
 */

const SHEET_NAMES = {
  IDENTITAS: 'Identitas_Sekolah',
  KELAS: 'Data_Kelas',
  TP: 'TP',
  ATP: 'ATP',
  FORMATIF: 'Formatif',
  SUMATIF: 'Sumatif',
  NILAI_AKHIR: 'Nilai_Akhir'
};

function doGet(e) {
  ensureDatabaseInitialized_();
  const viewMode = (e && e.parameter && e.parameter.mode) ? String(e.parameter.mode).toLowerCase() : '';
  let htmlOut = HtmlService.createHtmlOutputFromFile('Index');
  if (viewMode === 'hp' || viewMode === 'laptop' || viewMode === 'auto') {
    const raw = htmlOut.getContent().replace(
      "window.__GAS_INITIAL_MODE__ = '';",
      "window.__GAS_INITIAL_MODE__ = '" + viewMode + "';"
    );
    htmlOut = HtmlService.createHtmlOutput(raw);
  }
  return htmlOut
    .setTitle('Aplikasi PAI SD - Perangkat & Penilaian (HP & Laptop)')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no');
}

/**
 * Endpoint JSON RPC bebas CORS untuk Frontend Native Vercel (text/plain POST)
 */
function doPost(e) {
  try {
    ensureDatabaseInitialized_();
    const rawBody = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const body = JSON.parse(rawBody);
    const action = String(body.action || '').trim();
    const args = Array.isArray(body.args) ? body.args : [];

    const allowedActions = {
      setupDatabase: setupDatabase,
      getDatabaseInfo: getDatabaseInfo,
      getInitialState: getInitialState,
      saveIdentitas: saveIdentitas,
      saveDataKelas: saveDataKelas,
      saveTpList: saveTpList,
      saveAtpList: saveAtpList,
      saveFormatifMap: saveFormatifMap,
      saveSumatifMap: saveSumatifMap,
      createBackupNow: createBackupNow,
      restoreBackupWithAutoBackup: restoreBackupWithAutoBackup,
      resetDataWithAutoBackup: resetDataWithAutoBackup
    };

    if (!Object.prototype.hasOwnProperty.call(allowedActions, action)) {
      throw new Error('Aksi API tidak dikenali: ' + action);
    }

    const result = allowedActions[action].apply(null, args);
    return ContentService
      .createTextOutput(JSON.stringify({ ok: true, data: result }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    const errMsg = (err && err.message) ? err.message : String(err || 'Server Error');
    return ContentService
      .createTextOutput(JSON.stringify({ ok: false, error: errMsg }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

/**
 * Fungsi publik agar mudah dipilih dan dijalankan langsung dari toolbar Google Apps Script
 */
function setupDatabase() {
  ensureDatabaseInitialized_();
  const ss = getSpreadsheet_();
  Logger.log('Database PAI SD (Kelas 1-6 / Fase A, B, C) siap! URL: ' + ss.getUrl());
  return {
    ok: true,
    spreadsheetId: ss.getId(),
    spreadsheetUrl: ss.getUrl()
  };
}

/**
 * Mengembalikan metadata & tautan database Sheets untuk Antigravity IDE / clasp / Web App
 */
function getDatabaseInfo() {
  const ss = getSpreadsheet_();
  const sheets = ss.getSheets().map(s => ({
    name: s.getName(),
    rows: s.getLastRow(),
    cols: s.getLastColumn()
  }));
  return {
    spreadsheetId: ss.getId(),
    spreadsheetUrl: ss.getUrl(),
    sheets: sheets
  };
}

function getSpreadsheet_() {
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) return active;
  const props = PropertiesService.getScriptProperties();
  let ssId = props.getProperty('DB_SPREADSHEET_ID');
  if (ssId) {
    try { return SpreadsheetApp.openById(ssId); } catch (err) {}
  }
  const newSs = SpreadsheetApp.create('DB_Aplikasi_PAI_SD_GAS');
  props.setProperty('DB_SPREADSHEET_ID', newSs.getId());
  return newSs;
}

function ensureDatabaseInitialized_() {
  const ss = getSpreadsheet_();

  let shId = ss.getSheetByName(SHEET_NAMES.IDENTITAS);
  if (!shId) {
    shId = ss.insertSheet(SHEET_NAMES.IDENTITAS);
    const idRows = [
      ['Key', 'Value'],
      ['namaSekolah', 'SDN Pelita Jaya'],
      ['npsn', '20221500'],
      ['alamatSekolah', 'Kota Sukabumi, Jawa Barat'],
      ['kepalaSekolah', 'Saepul Bahri, S. Pd., M. Pd.'],
      ['nipKepsek', '-'],
      ['guruPai', 'Rubi Babullah, S.Pd.'],
      ['nipGuru', '-'],
      ['tahunAjaran', '2026/2027'],
      ['semesterAktif', '1'],
      ['kktp', '75']
    ];
    shId.getRange(1, 1, idRows.length, 2).setValues(idRows);
  }

  let shKls = ss.getSheetByName(SHEET_NAMES.KELAS);
  if (!shKls) {
    shKls = ss.insertSheet(SHEET_NAMES.KELAS);
    const klsInit = [
      ['ID', 'Kelas', 'Fase', 'Rombel', 'NISN', 'Nama_Siswa', 'JK'],
      ['SIS-6-1', '6', 'Fase C', '6A', '0148273910', 'Ahmad Fauzi', 'L'],
      ['SIS-6-2', '6', 'Fase C', '6A', '0149382711', 'Aisyah Humaira', 'P'],
      ['SIS-6-3', '6', 'Fase C', '6A', '0147561922', 'Bima Pratama', 'L']
    ];
    shKls.getRange(1, 1, klsInit.length, 7).setValues(klsInit);
  }

  let shTp = ss.getSheetByName(SHEET_NAMES.TP);
  if (!shTp) {
    shTp = ss.insertSheet(SHEET_NAMES.TP);
    const tpInit = [[
      'No', 'Elemen_Kode', 'Elemen_Nama', 'Level_SOLO', 'Kode_TP', 'Kode_Ringkas',
      'Kelas', 'Semester', 'TP', 'IKTP', 'KKO', 'Fokus_Materi', 'Cakupan_Materi', 'JP', 'Pertemuan'
    ]];
    const sourceTp = (typeof SEED_SEMUA_FASE !== 'undefined' && SEED_SEMUA_FASE.tpSemuaFase)
      ? SEED_SEMUA_FASE.tpSemuaFase
      : ((typeof SEED_FASE_C !== 'undefined' && SEED_FASE_C.tpFaseC) ? SEED_FASE_C.tpFaseC : []);
    sourceTp.forEach(item => {
      const elCode = mapElemenToCode_(item.elemen);
      const shortTp = extractShortTp_(item.kodeTp);
      const pert = Number(item.pertemuan || 1);
      tpInit.push([
        item.no, elCode, mapCodeToElemenName_(elCode), item.levelSolo, item.kodeTp, shortTp,
        String(item.kelas), String(item.semester), item.tp, item.iktp, item.kko,
        item.fokusMateri, item.cakupanMateri, pert * 4, pert
      ]);
    });
    shTp.getRange(1, 1, tpInit.length, 15).setValues(tpInit);
  }

  let shAtp = ss.getSheetByName(SHEET_NAMES.ATP);
  if (!shAtp) {
    shAtp = ss.insertSheet(SHEET_NAMES.ATP);
    const atpInit = [[
      'No', 'Level_SOLO', 'Kode_TP', 'TP', 'Fokus_Materi', 'Cakupan_Materi',
      'Kelas', 'Semester', 'JP', 'Pertemuan', 'Dimensi_Profil'
    ]];
    const sourceAtp = (typeof SEED_SEMUA_FASE !== 'undefined' && SEED_SEMUA_FASE.atpSemuaFase)
      ? SEED_SEMUA_FASE.atpSemuaFase
      : ((typeof SEED_FASE_C !== 'undefined' && SEED_FASE_C.atpFaseC) ? SEED_FASE_C.atpFaseC : []);
    sourceAtp.forEach(item => {
      const klsAngka = item.kelas === 'V' ? '5' : (item.kelas === 'VI' ? '6' : String(item.kelas));
      const pert = Number(item.pertemuan || 1);
      atpInit.push([
        item.no, item.levelSolo, item.kodeTp, item.tp, item.fokusMateri, item.cakupanMateri,
        klsAngka, String(item.semester), pert * 4, pert, item.dimensiProfil
      ]);
    });
    shAtp.getRange(1, 1, atpInit.length, 11).setValues(atpInit);
  }

  let shForm = ss.getSheetByName(SHEET_NAMES.FORMATIF);
  if (!shForm) {
    shForm = ss.insertSheet(SHEET_NAMES.FORMATIF);
    shForm.appendRow(['Kelas', 'Semester', 'NISN', 'Kode_TP', 'Nilai']);
  }

  let shSum = ss.getSheetByName(SHEET_NAMES.SUMATIF);
  if (!shSum) {
    shSum = ss.insertSheet(SHEET_NAMES.SUMATIF);
    shSum.appendRow(['Kelas', 'Semester', 'NISN', 'STS', 'SAS']);
  }

  const defSheet = ss.getSheetByName('Sheet1');
  if (defSheet && ss.getSheets().length > 1) ss.deleteSheet(defSheet);
}

function mapElemenToCode_(name) {
  const n = String(name || '').toLowerCase();
  if (n.indexOf('qur') !== -1 || n === 'aqh') return 'AQH';
  if (n.indexOf('akidah') !== -1 || n === 'akd') return 'AKD';
  if (n.indexOf('akhlak') !== -1 || n === 'akl') return 'AKL';
  if (n.indexOf('fikih') !== -1 || n === 'fkh') return 'FKH';
  if (n.indexOf('sejarah') !== -1 || n === 'spi') return 'SPI';
  return 'AQH';
}

function mapCodeToElemenName_(code) {
  const map = {
    'AQH': "Al-Qur'an Hadis",
    'AKD': 'Akidah',
    'AKL': 'Akhlak',
    'FKH': 'Fikih',
    'SPI': 'Sejarah Peradaban Islam'
  };
  return map[code] || code;
}

function extractShortTp_(kodeTp) {
  const m = String(kodeTp || '').match(/(\d+)\s*$/);
  return m ? ('TP ' + m[1]) : String(kodeTp || '');
}

function getFaseByKelas_(kelas) {
  const k = String(kelas);
  if (k === '1' || k === '2') return 'Fase A';
  if (k === '3' || k === '4') return 'Fase B';
  return 'Fase C';
}

function getInitialState() {
  ensureDatabaseInitialized_();
  const ss = getSpreadsheet_();

  const idRows = ss.getSheetByName(SHEET_NAMES.IDENTITAS).getDataRange().getValues();
  const identitas = {};
  for (let i = 1; i < idRows.length; i++) {
    if (idRows[i][0]) identitas[String(idRows[i][0])] = String(idRows[i][1] || '');
  }

  const klsRows = ss.getSheetByName(SHEET_NAMES.KELAS).getDataRange().getValues();
  const siswaList = [];
  for (let i = 1; i < klsRows.length; i++) {
    if (!klsRows[i][4] && !klsRows[i][5]) continue;
    siswaList.push({
      id: String(klsRows[i][0] || ('SIS-' + i)),
      kelas: String(klsRows[i][1] || '6'),
      fase: String(klsRows[i][2] || getFaseByKelas_(klsRows[i][1])),
      rombel: String(klsRows[i][3] || ''),
      nisn: String(klsRows[i][4] || ''),
      nama: String(klsRows[i][5] || ''),
      jk: String(klsRows[i][6] || 'L')
    });
  }

  const tpRows = ss.getSheetByName(SHEET_NAMES.TP).getDataRange().getValues();
  const tpList = [];
  for (let i = 1; i < tpRows.length; i++) {
    if (!tpRows[i][4]) continue;
    const elCode = mapElemenToCode_(tpRows[i][1] || tpRows[i][2]);
    const pert = Number(tpRows[i][14] || 1);
    tpList.push({
      no: Number(tpRows[i][0] || i),
      elemenKode: elCode,
      elemenNama: String(tpRows[i][2] || mapCodeToElemenName_(elCode)),
      levelSolo: String(tpRows[i][3] || 'Unistructural'),
      kodeTp: String(tpRows[i][4] || ''),
      kodeRingkas: String(tpRows[i][5] || extractShortTp_(tpRows[i][4])),
      kelas: String(tpRows[i][6] || '6'),
      semester: String(tpRows[i][7] || '1'),
      tp: String(tpRows[i][8] || ''),
      iktp: String(tpRows[i][9] || ''),
      kko: String(tpRows[i][10] || ''),
      fokusMateri: String(tpRows[i][11] || ''),
      cakupanMateri: String(tpRows[i][12] || ''),
      jp: pert * 4,
      pertemuan: pert
    });
  }

  const atpRows = ss.getSheetByName(SHEET_NAMES.ATP).getDataRange().getValues();
  const atpList = [];
  for (let i = 1; i < atpRows.length; i++) {
    if (!atpRows[i][2]) continue;
    const pert = Number(atpRows[i][9] || 1);
    atpList.push({
      no: Number(atpRows[i][0] || i),
      levelSolo: String(atpRows[i][1] || 'U'),
      kodeTp: String(atpRows[i][2] || ''),
      tp: String(atpRows[i][3] || ''),
      fokusMateri: String(atpRows[i][4] || ''),
      cakupanMateri: String(atpRows[i][5] || ''),
      kelas: String(atpRows[i][6] || '6'),
      semester: String(atpRows[i][7] || '1'),
      jp: pert * 4,
      pertemuan: pert,
      dimensiProfil: String(atpRows[i][10] || '')
    });
  }

  const formRows = ss.getSheetByName(SHEET_NAMES.FORMATIF).getDataRange().getValues();
  const formatifMap = {};
  for (let i = 1; i < formRows.length; i++) {
    const k = String(formRows[i][0]);
    const s = String(formRows[i][1]);
    const nisn = String(formRows[i][2]);
    const kodeTp = String(formRows[i][3]);
    const val = formRows[i][4];
    if (nisn && kodeTp && val !== '' && val !== null) {
      formatifMap[k + '|' + s + '|' + nisn + '|' + kodeTp] = Number(val);
    }
  }

  const sumRows = ss.getSheetByName(SHEET_NAMES.SUMATIF).getDataRange().getValues();
  const sumatifMap = {};
  for (let i = 1; i < sumRows.length; i++) {
    const k = String(sumRows[i][0]);
    const s = String(sumRows[i][1]);
    const nisn = String(sumRows[i][2]);
    if (nisn) {
      sumatifMap[k + '|' + s + '|' + nisn] = {
        sts: sumRows[i][3] === '' || sumRows[i][3] === null ? '' : Number(sumRows[i][3]),
        sas: sumRows[i][4] === '' || sumRows[i][4] === null ? '' : Number(sumRows[i][4])
      };
    }
  }

  return {
    spreadsheetId: ss.getId(),
    spreadsheetUrl: ss.getUrl(),
    identitas: identitas,
    siswaList: siswaList,
    tpList: tpList,
    atpList: atpList,
    formatifMap: formatifMap,
    sumatifMap: sumatifMap
  };
}

function saveIdentitas(payload) {
  const ss = getSpreadsheet_();
  const sh = ss.getSheetByName(SHEET_NAMES.IDENTITAS);
  sh.clearContents();
  const rows = [['Key', 'Value']];
  Object.keys(payload).forEach(k => rows.push([k, String(payload[k] || '')]));
  sh.getRange(1, 1, rows.length, 2).setValues(rows);
  return { ok: true };
}

function saveDataKelas(siswaList) {
  const ss = getSpreadsheet_();
  const sh = ss.getSheetByName(SHEET_NAMES.KELAS);
  sh.clearContents();
  sh.appendRow(['ID', 'Kelas', 'Fase', 'Rombel', 'NISN', 'Nama_Siswa', 'JK']);
  const rows = siswaList.map((s, idx) => [
    s.id || ('SIS-' + (idx + 1)),
    String(s.kelas || '6'),
    s.fase || getFaseByKelas_(s.kelas),
    String(s.rombel || ''),
    String(s.nisn || ''),
    String(s.nama || ''),
    String(s.jk || 'L')
  ]);
  if (rows.length > 0) sh.getRange(2, 1, rows.length, 7).setValues(rows);
  return { ok: true, count: rows.length };
}

function saveTpList(tpList) {
  const ss = getSpreadsheet_();
  const sh = ss.getSheetByName(SHEET_NAMES.TP);
  sh.clearContents();
  sh.appendRow([
    'No', 'Elemen_Kode', 'Elemen_Nama', 'Level_SOLO', 'Kode_TP', 'Kode_Ringkas',
    'Kelas', 'Semester', 'TP', 'IKTP', 'KKO', 'Fokus_Materi', 'Cakupan_Materi', 'JP', 'Pertemuan'
  ]);
  const rows = tpList.map((t, idx) => {
    const elCode = mapElemenToCode_(t.elemenKode || t.elemenNama);
    const pert = Number(t.pertemuan || 1);
    return [
      idx + 1, elCode, mapCodeToElemenName_(elCode), String(t.levelSolo || 'Unistructural'),
      String(t.kodeTp || ''), t.kodeRingkas || extractShortTp_(t.kodeTp),
      String(t.kelas || '6'), String(t.semester || '1'), String(t.tp || ''),
      String(t.iktp || ''), String(t.kko || ''), String(t.fokusMateri || ''),
      String(t.cakupanMateri || ''), pert * 4, pert
    ];
  });
  if (rows.length > 0) sh.getRange(2, 1, rows.length, 15).setValues(rows);
  return { ok: true, count: rows.length };
}

function saveAtpList(atpList) {
  const ss = getSpreadsheet_();
  const sh = ss.getSheetByName(SHEET_NAMES.ATP);
  sh.clearContents();
  sh.appendRow([
    'No', 'Level_SOLO', 'Kode_TP', 'TP', 'Fokus_Materi', 'Cakupan_Materi',
    'Kelas', 'Semester', 'JP', 'Pertemuan', 'Dimensi_Profil'
  ]);
  const rows = atpList.map((a, idx) => {
    const pert = Number(a.pertemuan || 1);
    return [
      idx + 1, String(a.levelSolo || 'U'), String(a.kodeTp || ''), String(a.tp || ''),
      String(a.fokusMateri || ''), String(a.cakupanMateri || ''), String(a.kelas || '6'),
      String(a.semester || '1'), pert * 4, pert, String(a.dimensiProfil || '')
    ];
  });
  if (rows.length > 0) sh.getRange(2, 1, rows.length, 11).setValues(rows);
  return { ok: true, count: rows.length };
}

function saveFormatifMap(formatifMap) {
  const ss = getSpreadsheet_();
  const sh = ss.getSheetByName(SHEET_NAMES.FORMATIF);
  sh.clearContents();
  sh.appendRow(['Kelas', 'Semester', 'NISN', 'Kode_TP', 'Nilai']);
  const rows = [];
  Object.keys(formatifMap).forEach(key => {
    const parts = key.split('|');
    const val = formatifMap[key];
    if (parts.length === 4 && val !== '' && val !== null && !isNaN(Number(val))) {
      rows.push([parts[0], parts[1], parts[2], parts[3], Number(val)]);
    }
  });
  if (rows.length > 0) sh.getRange(2, 1, rows.length, 5).setValues(rows);
  return { ok: true, count: rows.length };
}

function saveSumatifMap(sumatifMap) {
  const ss = getSpreadsheet_();
  const sh = ss.getSheetByName(SHEET_NAMES.SUMATIF);
  sh.clearContents();
  sh.appendRow(['Kelas', 'Semester', 'NISN', 'STS', 'SAS']);
  const rows = [];
  Object.keys(sumatifMap).forEach(key => {
    const parts = key.split('|');
    const obj = sumatifMap[key] || {};
    if (parts.length === 3) {
      rows.push([
        parts[0], parts[1], parts[2],
        obj.sts === '' || obj.sts === null ? '' : Number(obj.sts),
        obj.sas === '' || obj.sas === null ? '' : Number(obj.sas)
      ]);
    }
  });
  if (rows.length > 0) sh.getRange(2, 1, rows.length, 5).setValues(rows);
  return { ok: true, count: rows.length };
}

function createBackupNow(scopeOption, filterKelas, filterSemester) {
  const fullState = getInitialState();
  const scope = String(scopeOption || 'ALL_DATA').toUpperCase();
  const stamp = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyyMMdd_HHmmss');
  const sekolah = (fullState.identitas.namaSekolah || 'SD_PAI').replace(/[^a-zA-Z0-9_-]/g, '_');

  let exportData = fullState;
  let scopeLabel = 'SEMUA_KELAS_1-6_SEMUA_SEMESTER_1-2';
  let fileTag = 'FULL_SEMUA_KELAS_SEMESTER';

  if (scope === 'ACTIVE_CLASS' && filterKelas) {
    const kStr = String(filterKelas);
    const filteredForm = {};
    Object.keys(fullState.formatifMap || {}).forEach(k => {
      if (k.split('|')[0] === kStr) filteredForm[k] = fullState.formatifMap[k];
    });
    const filteredSum = {};
    Object.keys(fullState.sumatifMap || {}).forEach(k => {
      if (k.split('|')[0] === kStr) filteredSum[k] = fullState.sumatifMap[k];
    });
    exportData = {
      spreadsheetId: fullState.spreadsheetId,
      spreadsheetUrl: fullState.spreadsheetUrl,
      identitas: fullState.identitas,
      siswaList: (fullState.siswaList || []).filter(s => String(s.kelas) === kStr),
      tpList: (fullState.tpList || []).filter(t => String(t.kelas) === kStr),
      atpList: (fullState.atpList || []).filter(a => String(a.kelas) === kStr),
      formatifMap: filteredForm,
      sumatifMap: filteredSum
    };
    scopeLabel = 'KELAS_' + kStr + '_SEMUA_SEMESTER';
    fileTag = 'KELAS_' + kStr;
  } else if (scope === 'ACTIVE_CLASS_SMT' && filterKelas && filterSemester) {
    const kStr = String(filterKelas);
    const sStr = String(filterSemester);
    const filteredForm = {};
    Object.keys(fullState.formatifMap || {}).forEach(k => {
      const p = k.split('|');
      if (p[0] === kStr && p[1] === sStr) filteredForm[k] = fullState.formatifMap[k];
    });
    const filteredSum = {};
    Object.keys(fullState.sumatifMap || {}).forEach(k => {
      const p = k.split('|');
      if (p[0] === kStr && p[1] === sStr) filteredSum[k] = fullState.sumatifMap[k];
    });
    exportData = {
      spreadsheetId: fullState.spreadsheetId,
      spreadsheetUrl: fullState.spreadsheetUrl,
      identitas: fullState.identitas,
      siswaList: (fullState.siswaList || []).filter(s => String(s.kelas) === kStr),
      tpList: (fullState.tpList || []).filter(t => String(t.kelas) === kStr && String(t.semester) === sStr),
      atpList: (fullState.atpList || []).filter(a => String(a.kelas) === kStr && String(a.semester) === sStr),
      formatifMap: filteredForm,
      sumatifMap: filteredSum
    };
    scopeLabel = 'KELAS_' + kStr + '_SEMESTER_' + sStr;
    fileTag = 'KELAS_' + kStr + '_SMT_' + sStr;
  }

  const fileName = 'Backup_PAI_' + fileTag + '_' + sekolah + '_' + stamp + '.json';
  const summary = {
    kelasTercakup: ['1', '2', '3', '4', '5', '6'],
    semesterTercakup: ['1', '2'],
    totalSiswa: (exportData.siswaList || []).length,
    totalTp: (exportData.tpList || []).length,
    totalAtp: (exportData.atpList || []).length,
    totalNilaiFormatif: Object.keys(exportData.formatifMap || {}).length,
    totalNilaiSumatif: Object.keys(exportData.sumatifMap || {}).length
  };
  if (scope !== 'ALL_DATA' && filterKelas) {
    summary.kelasTercakup = [String(filterKelas)];
    if (scope === 'ACTIVE_CLASS_SMT' && filterSemester) {
      summary.semesterTercakup = [String(filterSemester)];
    }
  }

  const content = JSON.stringify({
    exportedAt: new Date().toISOString(),
    app: 'Aplikasi PAI SD GAS (8 Tab - Fase A, B, C)',
    backupScope: scope,
    backupScopeLabel: scopeLabel,
    summary: summary,
    data: exportData
  }, null, 2);

  const file = DriveApp.createFile(fileName, content, MimeType.PLAIN_TEXT);
  return {
    ok: true,
    scope: scope,
    scopeLabel: scopeLabel,
    summary: summary,
    fileName: fileName,
    fileUrl: file.getUrl(),
    jsonContent: content
  };
}

function restoreBackupWithAutoBackup(rawBackupObj, restoreMode) {
  ensureDatabaseInitialized_();
  const parsed = (typeof rawBackupObj === 'string') ? JSON.parse(rawBackupObj) : (rawBackupObj || {});
  const incoming = (parsed && typeof parsed === 'object' && parsed.data && typeof parsed.data === 'object')
    ? parsed.data
    : parsed;

  if (!incoming || typeof incoming !== 'object') {
    throw new Error('Format file backup JSON tidak valid.');
  }

  const hasValidField = incoming.identitas || Array.isArray(incoming.siswaList) ||
    Array.isArray(incoming.tpList) || Array.isArray(incoming.atpList) ||
    incoming.formatifMap || incoming.sumatifMap;

  if (!hasValidField) {
    throw new Error('File JSON tidak berisi struktur data Backup Aplikasi PAI SD.');
  }

  // Wajib auto-backup data lama ke Google Drive sebelum menimpa/menggabungkan
  const safetyBackup = createBackupNow();
  const mode = String(restoreMode || 'REPLACE').toUpperCase();

  if (mode === 'MERGE') {
    const curr = getInitialState();

    const mergedIdentitas = Object.assign({}, curr.identitas || {}, incoming.identitas || {});
    saveIdentitas(mergedIdentitas);

    const siswaByKey = {};
    const mergedSiswa = [];
    (curr.siswaList || []).forEach(s => {
      const key = String(s.kelas || '') + '|' + String(s.nisn || s.id || '');
      siswaByKey[key] = mergedSiswa.length;
      mergedSiswa.push(s);
    });
    (incoming.siswaList || []).forEach(s => {
      const key = String(s.kelas || '') + '|' + String(s.nisn || s.id || '');
      if (siswaByKey[key] !== undefined) {
        mergedSiswa[siswaByKey[key]] = s;
      } else {
        siswaByKey[key] = mergedSiswa.length;
        mergedSiswa.push(s);
      }
    });
    saveDataKelas(mergedSiswa);

    if (Array.isArray(incoming.tpList) && incoming.tpList.length > 0) {
      const tpByKey = {};
      const mergedTp = [];
      (curr.tpList || []).forEach(t => {
        const key = String(t.kelas) + '|' + String(t.semester) + '|' + String(t.kodeTp);
        tpByKey[key] = mergedTp.length;
        mergedTp.push(t);
      });
      incoming.tpList.forEach(t => {
        const key = String(t.kelas) + '|' + String(t.semester) + '|' + String(t.kodeTp);
        if (tpByKey[key] !== undefined) mergedTp[tpByKey[key]] = t;
        else {
          tpByKey[key] = mergedTp.length;
          mergedTp.push(t);
        }
      });
      saveTpList(mergedTp);
    }

    if (Array.isArray(incoming.atpList) && incoming.atpList.length > 0) {
      const atpByKey = {};
      const mergedAtp = [];
      (curr.atpList || []).forEach(a => {
        const key = String(a.kelas) + '|' + String(a.semester) + '|' + String(a.kodeTp);
        atpByKey[key] = mergedAtp.length;
        mergedAtp.push(a);
      });
      incoming.atpList.forEach(a => {
        const key = String(a.kelas) + '|' + String(a.semester) + '|' + String(a.kodeTp);
        if (atpByKey[key] !== undefined) mergedAtp[atpByKey[key]] = a;
        else {
          atpByKey[key] = mergedAtp.length;
          mergedAtp.push(a);
        }
      });
      saveAtpList(mergedAtp);
    }

    saveFormatifMap(Object.assign({}, curr.formatifMap || {}, incoming.formatifMap || {}));
    saveSumatifMap(Object.assign({}, curr.sumatifMap || {}, incoming.sumatifMap || {}));
  } else {
    // Mode REPLACE (Pulihkan Penuh sesuai isi file backup)
    if (incoming.identitas && typeof incoming.identitas === 'object') {
      saveIdentitas(incoming.identitas);
    }
    if (Array.isArray(incoming.siswaList)) {
      saveDataKelas(incoming.siswaList);
    }
    if (Array.isArray(incoming.tpList) && incoming.tpList.length > 0) {
      saveTpList(incoming.tpList);
    }
    if (Array.isArray(incoming.atpList) && incoming.atpList.length > 0) {
      saveAtpList(incoming.atpList);
    }
    if (incoming.formatifMap && typeof incoming.formatifMap === 'object') {
      saveFormatifMap(incoming.formatifMap);
    }
    if (incoming.sumatifMap && typeof incoming.sumatifMap === 'object') {
      saveSumatifMap(incoming.sumatifMap);
    }
  }

  return {
    ok: true,
    mode: mode,
    safetyBackupFileName: safetyBackup.fileName,
    safetyBackupFileUrl: safetyBackup.fileUrl,
    newState: getInitialState()
  };
}

function resetDataWithAutoBackup(targetScope, filterKelas, filterSemester) {
  const backupRes = createBackupNow();
  const state = getInitialState();

  if (targetScope === 'ALL') {
    saveDataKelas([]);
    saveFormatifMap({});
    saveSumatifMap({});
  } else if (targetScope === 'KELAS' && filterKelas) {
    const kStr = String(filterKelas);
    saveDataKelas(state.siswaList.filter(s => String(s.kelas) !== kStr));
    const newForm = {};
    Object.keys(state.formatifMap).forEach(k => {
      if (k.split('|')[0] !== kStr) newForm[k] = state.formatifMap[k];
    });
    saveFormatifMap(newForm);
    const newSum = {};
    Object.keys(state.sumatifMap).forEach(k => {
      if (k.split('|')[0] !== kStr) newSum[k] = state.sumatifMap[k];
    });
    saveSumatifMap(newSum);
  } else if (targetScope === 'FORMATIF') {
    const newForm = {};
    Object.keys(state.formatifMap).forEach(k => {
      const p = k.split('|');
      const matchK = !filterKelas || p[0] === String(filterKelas);
      const matchS = !filterSemester || p[1] === String(filterSemester);
      if (!(matchK && matchS)) newForm[k] = state.formatifMap[k];
    });
    saveFormatifMap(newForm);
  } else if (targetScope === 'SUMATIF') {
    const newSum = {};
    Object.keys(state.sumatifMap).forEach(k => {
      const p = k.split('|');
      const matchK = !filterKelas || p[0] === String(filterKelas);
      const matchS = !filterSemester || p[1] === String(filterSemester);
      if (!(matchK && matchS)) newSum[k] = state.sumatifMap[k];
    });
    saveSumatifMap(newSum);
  } else if (targetScope === 'TP_ATP_DEFAULT') {
    const ss = getSpreadsheet_();
    const shTp = ss.getSheetByName(SHEET_NAMES.TP);
    const shAtp = ss.getSheetByName(SHEET_NAMES.ATP);
    if (shTp) ss.deleteSheet(shTp);
    if (shAtp) ss.deleteSheet(shAtp);
    ensureDatabaseInitialized_();
  }

  return {
    ok: true,
    backupFileName: backupRes.fileName,
    backupFileUrl: backupRes.fileUrl,
    newState: getInitialState()
  };
}
