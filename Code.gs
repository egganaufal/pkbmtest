/*************************************************
 * PKBM ABSEN QR - FINAL HYBRID BACKEND
 * FINAL PACKAGE
 * - Dropdown guru stabil
 * - Menu Absen QR aktif
 * - Cetak kartu QR siswa aktif
 * - Apps Script cadangan: upload foto QR + input manual
 * - Backend siap untuk frontend hosting biasa
 *************************************************/

const SPREADSHEET_ID = '';

const SHEETS = {
  SETTINGS: 'PENGATURAN',
  STUDENTS: 'SISWA',
  TEACHERS: 'GURU',
  ATTENDANCE: 'ABSENSI'
};

const DEFAULT_SESSIONS = ['Pagi', 'Siang', 'Malam'];

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Absen QR')
    .addItem('Buka Aplikasi', 'openWebAppDialog')
    .addItem('Buka Frontend Hosting', 'openHostedFrontendDialog')
    .addItem('Lihat URL Web App', 'showWebAppUrl')
    .addSeparator()
    .addItem('Cetak Kartu QR Siswa', 'openStudentQrCards')
    .addSeparator()
    .addItem('Cek Data Guru', 'debugTeachers')
    .addItem('Cek Data Aplikasi', 'debugBootstrap')
    .addToUi();
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

function doGet(e) {
  try {
    const action = clean_(e && e.parameter ? e.parameter.action : '');

    if (action === 'bootstrap') {
      return jsonOutput_(ok_(getBootstrapData_()));
    }

    if (action === 'teachers') {
      const teachers = getTeachers_();
      return jsonOutput_(ok_({
        teachers: teachers,
        teacherOptions: teachers,
        guruList: teachers
      }));
    }

    if (action === 'students') {
      const students = getStudentsLite_();
      return jsonOutput_(ok_({
        students: students,
        siswaList: students
      }));
    }

    if (action === 'health') {
      return jsonOutput_(ok_({
        status: 'ok',
        app: 'PKBM Absen QR',
        time: new Date().toISOString()
      }));
    }

    return HtmlService
      .createHtmlOutputFromFile('Scanner')
      .setTitle('Absen QR PKBM')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  } catch (err) {
    return jsonOutput_(fail_(err));
  }
}

function doPost(e) {
  try {
    const payload = parseRequestBody_(e);
    const action = clean_(payload.action || 'saveAttendance');

    if (action === 'saveAttendance' || action === 'save') {
      return jsonOutput_(ok_(saveAttendance_(payload)));
    }

    if (action === 'bootstrap') {
      return jsonOutput_(ok_(getBootstrapData_()));
    }

    return jsonOutput_(fail_('Action POST tidak dikenali.'));
  } catch (err) {
    return jsonOutput_(fail_(err));
  }
}

function getBootstrapData() {
  return getBootstrapData_();
}

function getInitialData() {
  return getBootstrapData_();
}

function getAppData() {
  return getBootstrapData_();
}

function getTeachers() {
  return getTeachers_();
}

function getTeacherOptions() {
  return getTeachers_();
}

function getGuruList() {
  return getTeachers_();
}

function getStudentsLite() {
  return getStudentsLite_();
}

function saveManualEntry(payload) {
  payload = payload || {};
  payload.source = payload.source || 'manual';
  return saveAttendance_(payload);
}

function saveAttendanceApi(payload) {
  payload = payload || {};
  return saveAttendance_(payload);
}

function openWebAppDialog() {
  const settings = getSettingsMap_();
  const webAppUrl = settings['URL Web App'] || settings['Web App URL'] || '';

  if (!webAppUrl) {
    SpreadsheetApp.getUi().alert('URL Web App belum diisi di sheet PENGATURAN.');
    return;
  }

  const html = HtmlService.createHtmlOutput(
    '<div style="font-family:Arial,sans-serif;padding:16px;">' +
      '<h3 style="margin-top:0;">Buka Aplikasi Absen QR</h3>' +
      '<p><a href="' + safeHtml_(webAppUrl) + '" target="_blank">Klik di sini untuk membuka aplikasi cadangan Apps Script</a></p>' +
      '<p style="font-size:12px;color:#666;">Jika tidak terbuka, salin URL berikut:</p>' +
      '<textarea style="width:100%;height:90px;">' + safeHtml_(webAppUrl) + '</textarea>' +
    '</div>'
  ).setWidth(560).setHeight(240);

  SpreadsheetApp.getUi().showModalDialog(html, 'Absen QR');
}

function openHostedFrontendDialog() {
  const settings = getSettingsMap_();
  const hostedUrl = settings['Hosted Frontend URL'] || settings['Frontend URL'] || '';

  if (!hostedUrl) {
    SpreadsheetApp.getUi().alert('Hosted Frontend URL belum diisi di sheet PENGATURAN.');
    return;
  }

  const html = HtmlService.createHtmlOutput(
    '<div style="font-family:Arial,sans-serif;padding:16px;">' +
      '<h3 style="margin-top:0;">Buka Frontend Hosting</h3>' +
      '<p><a href="' + safeHtml_(hostedUrl) + '" target="_blank">Klik di sini untuk membuka frontend hosting</a></p>' +
      '<p style="font-size:12px;color:#666;">Jika tidak terbuka, salin URL berikut:</p>' +
      '<textarea style="width:100%;height:90px;">' + safeHtml_(hostedUrl) + '</textarea>' +
    '</div>'
  ).setWidth(560).setHeight(240);

  SpreadsheetApp.getUi().showModalDialog(html, 'Frontend Hosting');
}

function showWebAppUrl() {
  const settings = getSettingsMap_();
  const webAppUrl = settings['URL Web App'] || settings['Web App URL'] || '';
  SpreadsheetApp.getUi().alert(webAppUrl ? ('URL Web App:\n\n' + webAppUrl) : 'URL Web App belum diisi di sheet PENGATURAN.');
}

function debugTeachers() {
  try {
    const teachers = getTeachers_();
    SpreadsheetApp.getUi().alert(teachers.length ? 'Guru aktif:\n\n- ' + teachers.join('\n- ') : 'Tidak ada guru aktif yang terbaca dari sheet GURU.');
  } catch (err) {
    SpreadsheetApp.getUi().alert('Error cek guru:\n' + getErrorMessage_(err));
  }
}

function debugBootstrap() {
  try {
    const data = getBootstrapData_();
    SpreadsheetApp.getUi().alert(
      'Data aplikasi terbaca.\n\n' +
      'Sekolah: ' + (data.schoolName || '-') + '\n' +
      'TA: ' + (data.academicYear || '-') + '\n' +
      'Jumlah guru aktif: ' + (data.teachers ? data.teachers.length : 0) + '\n' +
      'Jumlah siswa: ' + (data.studentCount || 0) + '\n' +
      'Sesi: ' + (data.sessions || []).join(', ')
    );
  } catch (err) {
    SpreadsheetApp.getUi().alert('Error cek aplikasi:\n' + getErrorMessage_(err));
  }
}

function openStudentQrCards() {
  const students = getStudentsForQrCards_();
  if (!students.length) {
    SpreadsheetApp.getUi().alert('Tidak ada data siswa untuk dicetak kartunya.');
    return;
  }

  const tpl = HtmlService.createTemplateFromFile('Cards');
  tpl.studentsJson = JSON.stringify(students);
  tpl.schoolName = getSchoolName_();
  tpl.academicYear = getAcademicYear_();

  const html = tpl.evaluate()
    .setWidth(1200)
    .setHeight(820)
    .setTitle('Cetak Kartu QR Siswa')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);

  SpreadsheetApp.getUi().showModalDialog(html, 'Cetak Kartu QR Siswa');
}

function getBootstrapData_() {
  const settings = getSettingsMap_();
  const teachers = getTeachers_();
  const students = getStudentsLite_();
  const sessions = getSessionOptions_(settings);

  const schoolName = settings['Nama Lembaga'] || settings['Nama Sekolah'] || settings['Sekolah'] || 'PKBM';
  const academicYear = settings['Tahun Ajaran'] || settings['TA'] || '';
  const timezone = settings['Zona Waktu'] || Session.getScriptTimeZone();
  const hostedFrontendUrl = settings['Hosted Frontend URL'] || settings['Frontend URL'] || '';
  const webAppUrl = settings['URL Web App'] || settings['Web App URL'] || '';
  const defaultSession = settings['Sesi Default'] || sessions[0] || 'Pagi';

  return {
    appName: 'Absen QR Siswa',
    schoolName: schoolName,
    namaLembaga: schoolName,
    academicYear: academicYear,
    tahunAjaran: academicYear,
    timezone: timezone,
    hostedFrontendUrl: hostedFrontendUrl,
    frontendUrl: hostedFrontendUrl,
    webAppUrl: webAppUrl,
    defaultSession: defaultSession,
    sesiDefault: defaultSession,
    sessions: sessions,
    sessionOptions: sessions,
    sesiList: sessions,
    teachers: teachers,
    teacherOptions: teachers,
    guruList: teachers,
    students: students,
    siswaList: students,
    studentCount: students.length,
    today: formatDateInput_(new Date()),
    tanggalHariIni: formatDateInput_(new Date())
  };
}

function saveAttendance_(payload) {
  const lock = LockService.getDocumentLock();
  lock.waitLock(30000);

  try {
    payload = payload || {};

    const dateStr = clean_(payload.date || payload.tanggal || formatDateInput_(new Date()));
    const session = clean_(payload.session || payload.sesi || getDefaultSession_());
    const teacher = clean_(payload.teacher || payload.guru);
    const rawCode = clean_(payload.code || payload.qr || payload.nis || payload.input);
    const note = clean_(payload.note || payload.keterangan);
    const manualStatus = clean_(payload.status || payload.statusManual || 'Otomatis');
    const source = normalizeSource_(payload.source || 'manual');

    if (!dateStr) throw new Error('Tanggal wajib diisi.');
    if (!session) throw new Error('Sesi wajib diisi.');
    if (!teacher) throw new Error('Guru wajib dipilih.');
    if (!rawCode) throw new Error('QR / NIS wajib diisi.');

    validateTeacher_(teacher);

    const student = findStudentByCode_(rawCode);
    if (!student) {
      throw new Error('Data siswa tidak ditemukan. Pastikan QR / NIS sesuai dengan data di sheet SISWA.');
    }

    const attendanceSheet = getOrCreateAttendanceSheet_();
    ensureAttendanceHeader_(attendanceSheet);

    const duplicate = findDuplicateAttendance_(attendanceSheet, {
      dateKey: normalizeDateKey_(dateStr),
      session: session,
      teacher: teacher,
      nis: student.nis
    });

    if (duplicate.found) {
      return {
        saved: false,
        duplicate: true,
        message: 'Siswa ini sudah tercatat untuk tanggal, sesi, dan guru yang sama.',
        student: student,
        existingRow: duplicate.rowNumber
      };
    }

    const statusFinal = resolveAttendanceStatus_(manualStatus, source);

    attendanceSheet.appendRow([
      new Date(),
      dateStr,
      session,
      teacher,
      student.nis,
      student.name,
      student.className,
      rawCode,
      statusFinal,
      note,
      source
    ]);

    return {
      saved: true,
      duplicate: false,
      message: 'Absensi berhasil disimpan.',
      student: student,
      attendance: {
        tanggal: dateStr,
        sesi: session,
        guru: teacher,
        status: statusFinal,
        sumber: source
      }
    };
  } finally {
    lock.releaseLock();
  }
}

function resolveAttendanceStatus_(manualStatus, source) {
  const s = clean_(manualStatus).toLowerCase();
  if (!s || s === 'otomatis') {
    if (source === 'manual') return 'Manual';
    if (source === 'photo' || source === 'upload') return 'QR Foto';
    if (source === 'camera' || source === 'live-camera') return 'QR Kamera';
    return 'Hadir';
  }
  return clean_(manualStatus);
}

function normalizeSource_(source) {
  const s = clean_(source).toLowerCase();
  if (['camera', 'live-camera', 'kamera', 'qr-kamera'].indexOf(s) > -1) return 'camera';
  if (['photo', 'upload', 'foto', 'gambar', 'qr-foto'].indexOf(s) > -1) return 'photo';
  return 'manual';
}

function getTeachers_() {
  const sh = getSheetRequired_(SHEETS.TEACHERS);
  const values = sh.getDataRange().getDisplayValues();
  if (!values || !values.length) return [];

  let headerIndex = detectHeaderRow_(values, ['Nama Guru', 'Guru', 'Nama']);
  if (headerIndex === -1) headerIndex = 1;

  const headers = values[headerIndex] || [];
  const out = [];

  for (let i = headerIndex + 1; i < values.length; i++) {
    const row = values[i];
    if (!row || isRowEmpty_(row)) continue;

    const rowObj = { headers: headers, values: row, rowNumber: i + 1 };
    const name = firstValue_(rowObj, ['Nama Guru', 'Guru', 'Nama', 'Nama Ustadz', 'Nama Pengajar'], 1);
    const activeRaw = firstValue_(rowObj, ['Aktif', 'Status Aktif', 'Status'], 4);
    const active = normalizeActiveFlexible_(activeRaw);

    if (!name) continue;
    const lowerName = clean_(name).toLowerCase();
    if (['nama guru', 'guru', 'nama', 'nama ustadz', 'nama pengajar'].indexOf(lowerName) > -1) continue;
    if (active !== 'TIDAK') out.push(name);
  }

  return unique_(out).sort();
}

function validateTeacher_(teacherName) {
  const teachers = getTeachers_();
  if (!teachers.length) throw new Error('Daftar guru kosong. Cek sheet GURU.');
  if (teachers.indexOf(teacherName) === -1) throw new Error('Guru yang dipilih tidak aktif atau tidak ditemukan di sheet GURU.');
}

function normalizeActiveFlexible_(value) {
  const text = clean_(value).toUpperCase();
  if (!text) return 'YA';
  if (['TIDAK', 'NO', 'N', 'NONAKTIF', 'NON AKTIF', '0', 'FALSE', 'OFF'].indexOf(text) > -1) return 'TIDAK';
  return 'YA';
}

function getStudentsLite_() {
  return getStudentsForQrCards_().map(function(s) {
    return { nis: s.nis, name: s.name, className: s.className };
  });
}

function getStudentsForQrCards_() {
  const rows = getStudentRows_();
  return rows.map(function(r) {
    const nis = firstValue_(r, ['NIS', 'No Induk', 'Nomor Induk', 'ID Siswa'], -1);
    const name = firstValue_(r, ['Nama Siswa', 'Nama Lengkap', 'Nama', 'Siswa'], -1);
    const className = firstValue_(r, ['Paket', 'Kelas', 'Paket/Kelas', 'Rombel', 'Program'], -1);
    return {
      nis: nis,
      name: name,
      className: className,
      qrText: buildStudentQrText_(nis, name, className)
    };
  }).filter(function(x) {
    return clean_(x.nis) && clean_(x.name);
  });
}

function getStudentRows_() {
  const sh = getSheetRequired_(SHEETS.STUDENTS);
  const values = sh.getDataRange().getDisplayValues();
  if (!values || !values.length) return [];

  let headerIndex = detectHeaderRow_(values, ['NIS', 'Nama Siswa', 'Nama Lengkap', 'Nama']);
  if (headerIndex === -1) headerIndex = 1;

  const headers = values[headerIndex] || [];
  const out = [];

  for (let i = headerIndex + 1; i < values.length; i++) {
    const row = values[i];
    if (!row || isRowEmpty_(row)) continue;

    const rowObj = { headers: headers, values: row, rowNumber: i + 1 };
    const nis = firstValue_(rowObj, ['NIS', 'No Induk', 'Nomor Induk', 'ID Siswa'], -1);
    const name = firstValue_(rowObj, ['Nama Siswa', 'Nama Lengkap', 'Nama', 'Siswa'], -1);

    if (!clean_(nis) || !clean_(name)) continue;

    const lowerNis = clean_(nis).toLowerCase();
    const lowerName = clean_(name).toLowerCase();
    if (['nis', 'no induk', 'nomor induk', 'id siswa'].indexOf(lowerNis) > -1) continue;
    if (['nama siswa', 'nama lengkap', 'nama', 'siswa'].indexOf(lowerName) > -1) continue;

    out.push(rowObj);
  }

  return out;
}

function findStudentByCode_(inputCode) {
  const needle = normalizeCode_(inputCode);
  if (!needle) return null;

  const rows = getStudentRows_();
  for (let i = 0; i < rows.length; i++) {
    const r = rows[i];
    const nis = clean_(firstValue_(r, ['NIS', 'No Induk', 'Nomor Induk', 'ID Siswa'], -1));
    const name = clean_(firstValue_(r, ['Nama Siswa', 'Nama Lengkap', 'Nama', 'Siswa'], -1));
    const className = clean_(firstValue_(r, ['Paket', 'Kelas', 'Paket/Kelas', 'Rombel', 'Program'], -1));
    const qrText = buildStudentQrText_(nis, name, className);

    const qrCandidates = [
      firstValue_(r, ['QR', 'Kode QR', 'QR Code', 'Isi QR', 'Data QR', 'QR Siswa'], -1),
      nis,
      qrText
    ].map(function(v) {
      return normalizeCode_(v);
    }).filter(String);

    if (qrCandidates.indexOf(needle) > -1) {
      return { nis: nis, name: name, className: className };
    }

    const parts = needle.split('|');
    if (parts.length >= 2) {
      const nisFromQr = normalizeCode_(parts[1]);
      if (nisFromQr && nisFromQr === normalizeCode_(nis)) {
        return { nis: nis, name: name, className: className };
      }
    }
  }

  return null;
}

function buildStudentQrText_(nis, name, className) {
  return ['PKBM', clean_(nis), clean_(name), clean_(className)].join('|');
}

function getOrCreateAttendanceSheet_() {
  const ss = getSpreadsheet_();
  let sh = ss.getSheetByName(SHEETS.ATTENDANCE);
  if (!sh) sh = ss.insertSheet(SHEETS.ATTENDANCE);
  return sh;
}

function ensureAttendanceHeader_(sh) {
  const title = 'DATA ABSENSI';
  const headers = ['Timestamp Simpan', 'Tanggal', 'Sesi', 'Guru', 'NIS', 'Nama Siswa', 'Paket / Kelas', 'QR/NIS Input', 'Status', 'Keterangan', 'Sumber Input'];

  if (clean_(sh.getRange('A1').getDisplayValue()) !== title) {
    try { sh.getRange('A1:K1').breakApart(); } catch (e) {}
    sh.getRange('A1:K1').merge();
    sh.getRange('A1').setValue(title);
  }

  const current = sh.getRange(2, 1, 1, headers.length).getDisplayValues()[0];
  if (headers.join('|') !== current.join('|')) {
    sh.getRange(2, 1, 1, headers.length).setValues([headers]);
  }
}

function findDuplicateAttendance_(sh, params) {
  const lastRow = sh.getLastRow();
  if (lastRow < 3) return { found: false };

  const values = sh.getRange(3, 1, lastRow - 2, 11).getDisplayValues();
  for (let i = 0; i < values.length; i++) {
    const row = values[i];
    const dateKey = normalizeDateKey_(row[1]);
    const session = clean_(row[2]);
    const teacher = clean_(row[3]);
    const nis = clean_(row[4]);

    if (
      dateKey === normalizeDateKey_(params.dateKey) &&
      session === clean_(params.session) &&
      teacher === clean_(params.teacher) &&
      nis === clean_(params.nis)
    ) {
      return { found: true, rowNumber: i + 3 };
    }
  }
  return { found: false };
}

function getSettingsMap_() {
  const sh = getSpreadsheet_().getSheetByName(SHEETS.SETTINGS);
  if (!sh) return {};

  const values = sh.getDataRange().getDisplayValues();
  const out = {};
  for (let i = 3; i < values.length; i++) {
    const row = values[i];
    const key = clean_(row[0]);
    const value = clean_(row[1]);
    if (key) out[key] = value;
  }
  return out;
}

function getSessionOptions_(settingsMap) {
  const explicitList = clean_(settingsMap['Daftar Sesi'] || settingsMap['Sesi'] || '');
  if (explicitList) {
    const arr = explicitList.split(',').map(function(x) { return clean_(x); }).filter(String);
    if (arr.length) return arr;
  }

  const sessionDefault = clean_(settingsMap['Sesi Default']);
  if (sessionDefault) {
    const pool = DEFAULT_SESSIONS.slice();
    if (pool.indexOf(sessionDefault) === -1) pool.unshift(sessionDefault);
    return unique_(pool);
  }

  return DEFAULT_SESSIONS;
}

function getDefaultSession_() {
  const settings = getSettingsMap_();
  return clean_(settings['Sesi Default']) || DEFAULT_SESSIONS[0];
}

function getSchoolName_() {
  const settings = getSettingsMap_();
  return settings['Nama Lembaga'] || settings['Nama Sekolah'] || settings['Sekolah'] || 'PKBM';
}

function getAcademicYear_() {
  const settings = getSettingsMap_();
  return settings['Tahun Ajaran'] || settings['TA'] || '';
}

function getSpreadsheet_() {
  return SpreadsheetApp.getActiveSpreadsheet();
}

function getSheetRequired_(sheetName) {
  const sh = getSpreadsheet_().getSheetByName(sheetName);
  if (!sh) throw new Error('Sheet "' + sheetName + '" tidak ditemukan.');
  return sh;
}

function detectHeaderRow_(values, requiredKeywords) {
  const maxRows = Math.min(values.length, 8);
  for (let i = 0; i < maxRows; i++) {
    const row = (values[i] || []).map(clean_);
    const joined = row.join(' | ').toLowerCase();
    let hits = 0;
    for (let j = 0; j < requiredKeywords.length; j++) {
      if (joined.indexOf(String(requiredKeywords[j]).toLowerCase()) > -1) hits++;
    }
    if (hits > 0) return i;
  }
  return -1;
}

function firstValue_(rowObj, possibleHeaders, fallbackIndex) {
  const headers = (rowObj.headers || []).map(clean_);
  const values = rowObj.values || [];

  for (let i = 0; i < possibleHeaders.length; i++) {
    const wanted = String(possibleHeaders[i]).toLowerCase();
    for (let c = 0; c < headers.length; c++) {
      if (String(headers[c]).toLowerCase() === wanted) {
        return clean_(values[c]);
      }
    }
  }

  if (typeof fallbackIndex === 'number' && fallbackIndex >= 0 && fallbackIndex < values.length) {
    return clean_(values[fallbackIndex]);
  }
  return '';
}

function clean_(value) {
  return value == null ? '' : String(value).trim();
}

function normalizeCode_(value) {
  return clean_(value).replace(/\s+/g, '').toUpperCase();
}

function unique_(arr) {
  const seen = {};
  const out = [];
  (arr || []).forEach(function(v) {
    const k = clean_(v);
    if (!k) return;
    if (!seen[k]) {
      seen[k] = true;
      out.push(k);
    }
  });
  return out;
}

function isRowEmpty_(row) {
  return !row || row.join('').trim() === '';
}

function formatDateInput_(date) {
  return Utilities.formatDate(date, Session.getScriptTimeZone(), 'dd/MM/yyyy');
}

function normalizeDateKey_(dateValue) {
  const text = clean_(dateValue);
  if (!text) return '';

  const m1 = text.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (m1) {
    const d = ('0' + m1[1]).slice(-2);
    const m = ('0' + m1[2]).slice(-2);
    const y = m1[3];
    return y + '-' + m + '-' + d;
  }

  const m2 = text.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
  if (m2) {
    const y = m2[1];
    const m = ('0' + m2[2]).slice(-2);
    const d = ('0' + m2[3]).slice(-2);
    return y + '-' + m + '-' + d;
  }

  return text;
}

function parseRequestBody_(e) {
  if (!e) return {};
  if (e.postData && e.postData.contents) {
    const text = e.postData.contents;
    try {
      return JSON.parse(text);
    } catch (err) {
      return e.parameter || {};
    }
  }
  return e.parameter || {};
}

function safeHtml_(text) {
  return String(text || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function getErrorMessage_(err) {
  return err && err.message ? err.message : String(err);
}

function ok_(data) {
  return { success: true, data: data };
}

function fail_(err) {
  return { success: false, message: getErrorMessage_(err) };
}

function jsonOutput_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
