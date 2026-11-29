/**
 * SMART HOME VISIT - Google Apps Script backend
 *
 * Setup:
 * 1) Paste this file into Apps Script and run setupSystem() once.
 *    It uses the bound spreadsheet or creates one automatically and remembers it.
 * 2) Approve the Google permission prompt.
 * 3) Deploy as a Web app once. To update the current URL, edit the existing
 *    deployment and select a new version; the standalone HTML already has its URL.
 *
 * Standalone HTML currently uses JSONP GET so it can run outside Apps Script.
 * Google documents JSONP as read-only and for non-sensitive data only. Do not
 * send identifiable health information through this public standalone API.
 * Use an authenticated, server-side integration before using real patient data.
 */

const CONFIG = Object.freeze({
  VISIT_SHEET: 'HomeVisits',
  PATIENT_SHEET: 'Patients'
});
const SPREADSHEET_PROPERTY_KEY = 'SMART_HOME_VISIT_SPREADSHEET_ID';

const VISIT_HEADERS = Object.freeze([
  'timestamp', 'visitDate', 'patientId', 'patientName', 'village', 'patientType', 'officer',
  'bp', 'pulse', 'temperature', 'weight', 'bloodSugar', 'adl', 'riskLevel', 'generalCondition',
  'problems', 'intervention', 'environment', 'referral', 'nextVisitDate', 'followupOfficer',
  'notes', 'latitude', 'longitude'
]);
const PATIENT_HEADERS = Object.freeze([
  'patientId', 'patientName', 'village', 'patientType', 'createdAt', 'updatedAt'
]);
const REQUIRED_VISIT_FIELDS = Object.freeze(['visitDate', 'patientId', 'officer', 'riskLevel']);
const NUMERIC_LIMITS = Object.freeze({
  pulse: [0, 250], temperature: [30, 45], weight: [0, 400], bloodSugar: [0, 1000],
  adl: [0, 20], latitude: [-90, 90], longitude: [-180, 180]
});
const TEXT_LIMITS = Object.freeze({
  patientId: 80, patientName: 160, village: 200, patientType: 80, officer: 160, bp: 30,
  riskLevel: 30, generalCondition: 100, problems: 2000, intervention: 2000,
  environment: 100, referral: 160, followupOfficer: 160, notes: 2000
});

/** Web app read API; JSONP is used by the standalone HTML. */
function doGet(e) {
  const params = e && e.parameter ? e.parameter : {};
  const callback = String(params.callback || '');
  let result;
  try {
    result = routeRequest_(String(params.action || ''), params.payload || '');
  } catch (error) {
    result = errorResult_(error);
  }
  return output_(result, callback);
}

/** JSON POST endpoint for trusted/server-side clients; browser CORS is not enabled. */
function doPost(e) {
  let result;
  try {
    const params = e && e.parameter ? e.parameter : {};
    const rawBody = e && e.postData && e.postData.contents ? e.postData.contents : '{}';
    const body = JSON.parse(rawBody);
    const action = String(params.action || body.action || '');
    const payload = params.payload ? JSON.parse(params.payload) : (body.payload || body.data || '');
    result = routeRequest_(action, payload);
  } catch (error) {
    result = errorResult_(error);
  }
  return ContentService.createTextOutput(json_(result))
    .setMimeType(ContentService.MimeType.JSON);
}

function routeRequest_(action, rawPayload) {
  if (action === 'health') {
    const sheets = ensureSheets_();
    return { ok: true, message: 'SMART HOME VISIT API is running', spreadsheet: sheets.spreadsheet.getName() };
  }
  if (action === 'getData') return getData_();
  if (action === 'saveVisit') return saveVisit_(parsePayload_(rawPayload));
  throw new Error('ไม่พบ action ที่ร้องขอ');
}

function errorResult_(error) {
  const message = error && error.message ? error.message : String(error);
  console.error(message);
  return { ok: false, error: message };
}

function output_(result, callback) {
  const body = json_(result);
  // Only accept a simple JS identifier. This prevents callback injection.
  if (/^cb_[0-9]+_[0-9]+$/.test(callback)) {
    return ContentService.createTextOutput(callback + '(' + body + ');')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(body).setMimeType(ContentService.MimeType.JSON);
}

function json_(value) {
  return JSON.stringify(value)
    .replace(/</g, '\\u003c')
    .replace(/>/g, '\\u003e')
    .replace(/&/g, '\\u0026')
    .replace(/\u2028/g, '\\u2028')
    .replace(/\u2029/g, '\\u2029');
}

function parsePayload_(payload) {
  if (payload && typeof payload === 'object' && !Array.isArray(payload)) return payload;
  if (typeof payload !== 'string' || !payload.trim()) return {};
  const parsed = JSON.parse(payload);
  if (!parsed || typeof parsed !== 'object' || Array.isArray(parsed)) {
    throw new Error('รูปแบบข้อมูลที่ส่งมาไม่ถูกต้อง');
  }
  return parsed;
}

function getSpreadsheet_() {
  const properties = PropertiesService.getScriptProperties();
  const id = String(properties.getProperty(SPREADSHEET_PROPERTY_KEY) || '').trim();
  if (id) {
    try {
      return SpreadsheetApp.openById(id);
    } catch (error) {
      throw new Error('เปิดชีตที่บันทึกไว้ไม่ได้ กรุณาตรวจสิทธิ์บัญชี Google ที่ Deploy');
    }
  }
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) {
    properties.setProperty(SPREADSHEET_PROPERTY_KEY, active.getId());
    return active;
  }
  throw new Error('ยังไม่ได้ตั้งระบบ กรุณาเลือก setupSystem แล้วกด Run หนึ่งครั้ง');
}

function ensureSheets_() {
  const spreadsheet = getSpreadsheet_();
  const visits = ensureSheet_(spreadsheet, CONFIG.VISIT_SHEET, VISIT_HEADERS);
  const patients = ensureSheet_(spreadsheet, CONFIG.PATIENT_SHEET, PATIENT_HEADERS);
  return { spreadsheet: spreadsheet, visits: visits, patients: patients };
}

/** Create missing tabs/headers, and stop safely if existing columns conflict. */
function ensureSheet_(spreadsheet, name, headers) {
  let sheet = spreadsheet.getSheetByName(name);
  if (!sheet) sheet = spreadsheet.insertSheet(name);

  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers.slice()]);
  } else {
    const width = Math.max(sheet.getLastColumn(), headers.length);
    const existing = sheet.getRange(1, 1, 1, width).getDisplayValues()[0];
    headers.forEach(function (header, index) {
      const current = String(existing[index] || '').trim();
      if (current === header) return;
      if (current) {
        throw new Error('หัวคอลัมน์ชีต ' + name + ' คอลัมน์ ' + (index + 1) +
          ' ไม่ตรงกับระบบ กรุณาตรวจแถวแรกก่อนใช้งาน');
      }
      const dataRows = sheet.getLastRow() - 1;
      if (dataRows > 0) {
        const hasData = sheet.getRange(2, index + 1, dataRows, 1).getDisplayValues()
          .some(function (row) { return row[0] !== ''; });
        if (hasData) {
          throw new Error('พบข้อมูลใต้หัวคอลัมน์ที่หายไปในชีต ' + name +
            ' คอลัมน์ ' + (index + 1) + ' กรุณาตรวจสอบก่อนเพิ่มหัวคอลัมน์');
        }
      }
      sheet.getRange(1, index + 1).setValue(header);
    });
  }

  sheet.setFrozenRows(1);
  sheet.getRange(1, 1, 1, headers.length)
    .setBackground('#10243B').setFontColor('#FFFFFF').setFontWeight('bold');
  return sheet;
}

/**
 * เลือกฟังก์ชันนี้แล้วกด Run เพียงครั้งเดียว
 * ใช้ชีตปัจจุบันถ้า Apps Script ผูกกับ Google Sheets อยู่แล้ว
 * ถ้ายังไม่มีชีต จะสร้าง Google Sheets ใหม่และจำ ID ให้อัตโนมัติ
 */
function setupSystem() {
  const properties = PropertiesService.getScriptProperties();
  const savedId = String(properties.getProperty(SPREADSHEET_PROPERTY_KEY) || '').trim();
  let spreadsheet = null;
  if (savedId) {
    spreadsheet = SpreadsheetApp.openById(savedId);
  } else {
    spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    if (!spreadsheet) {
      spreadsheet = SpreadsheetApp.create('SMART HOME VISIT - ข้อมูลเยี่ยมบ้าน');
    }
    properties.setProperty(SPREADSHEET_PROPERTY_KEY, spreadsheet.getId());
  }
  const visits = ensureSheet_(spreadsheet, CONFIG.VISIT_SHEET, VISIT_HEADERS);
  const patients = ensureSheet_(spreadsheet, CONFIG.PATIENT_SHEET, PATIENT_HEADERS);
  SpreadsheetApp.flush();
  const webAppUrl = ScriptApp.getService().getUrl();
  const message = 'ตั้งค่าชีตเรียบร้อยแล้ว: ' + spreadsheet.getUrl() +
    ' | แท็บ: ' + visits.getName() + ', ' + patients.getName() +
    (webAppUrl ? ' | Web app: ' + webAppUrl : ' | ขั้นต่อไป: Deploy เป็น Web app หนึ่งครั้ง');
  Logger.log(message);
  return message;
}

// Alias for older setup instructions.
function setupSheet() {
  return setupSystem();
}

function getData_() {
  const sheets = ensureSheets_();
  return {
    ok: true,
    visits: readObjects_(sheets.visits, VISIT_HEADERS),
    patients: readObjects_(sheets.patients, PATIENT_HEADERS)
  };
}

function readObjects_(sheet, headers) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  const values = sheet.getRange(2, 1, lastRow - 1, headers.length).getValues();
  return values.filter(function (row) {
    return row.some(function (value) { return value !== '' && value !== null; });
  }).map(function (row) {
    const object = {};
    headers.forEach(function (header, index) {
      const value = row[index];
      object[header] = value instanceof Date
        ? Utilities.formatDate(value, Session.getScriptTimeZone(), 'yyyy-MM-dd')
        : value;
    });
    return object;
  });
}

function saveVisit_(input) {
  if (!input || typeof input !== 'object' || Array.isArray(input)) {
    throw new Error('ข้อมูลแบบฟอร์มไม่ถูกต้อง');
  }
  const data = normalizeVisit_(input);
  const sheets = ensureSheets_();
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const row = VISIT_HEADERS.map(function (header) {
      return safeSheetValue_(header === 'timestamp' ? new Date() : data[header]);
    });
    sheets.visits.appendRow(row);
    upsertPatient_(sheets.patients, data);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  return { ok: true, message: 'บันทึกข้อมูลสำเร็จ' };
}

function normalizeVisit_(input) {
  const data = {};
  VISIT_HEADERS.forEach(function (field) { data[field] = ''; });
  data.timestamp = new Date();

  Object.keys(TEXT_LIMITS).forEach(function (field) {
    data[field] = sanitizeText_(input[field], TEXT_LIMITS[field], field);
  });
  Object.keys(NUMERIC_LIMITS).forEach(function (field) {
    data[field] = parseNumber_(input[field], field, NUMERIC_LIMITS[field]);
  });
  data.visitDate = normalizeDate_(input.visitDate, 'visitDate', true);
  data.nextVisitDate = normalizeDate_(input.nextVisitDate, 'nextVisitDate', false);

  REQUIRED_VISIT_FIELDS.forEach(function (field) {
    if (!String(data[field] || '').trim()) throw new Error('กรุณากรอกข้อมูลที่จำเป็น: ' + field);
  });
  if (['ปกติ', 'ติดตาม', 'เร่งด่วน'].indexOf(data.riskLevel) < 0) {
    throw new Error('ระดับการติดตามไม่ถูกต้อง');
  }
  return data;
}

function sanitizeText_(value, limit, field) {
  if (value === null || value === undefined) return '';
  if (typeof value === 'object') throw new Error('ข้อมูลไม่ถูกต้องในช่อง ' + field);
  const text = String(value).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\u007F]/g, '').trim();
  if (text.length > limit) throw new Error('ข้อมูลในช่อง ' + field + ' ยาวเกิน ' + limit + ' ตัวอักษร');
  return text;
}

function parseNumber_(value, field, bounds) {
  if (value === null || value === undefined || String(value).trim() === '') return '';
  const number = Number(value);
  if (!Number.isFinite(number) || number < bounds[0] || number > bounds[1]) {
    throw new Error('ค่าตัวเลขในช่อง ' + field + ' ไม่อยู่ในช่วงที่กำหนด');
  }
  return number;
}

function normalizeDate_(value, field, required) {
  const text = String(value || '').trim();
  if (!text) {
    if (required) throw new Error('กรุณากรอกวันที่เยี่ยมบ้าน');
    return '';
  }
  const match = /^(\d{4})-(\d{2})-(\d{2})$/.exec(text);
  if (!match) throw new Error('รูปแบบวันที่ในช่อง ' + field + ' ไม่ถูกต้อง');
  const year = Number(match[1]), month = Number(match[2]), day = Number(match[3]);
  const check = new Date(Date.UTC(year, month - 1, day));
  if (check.getUTCFullYear() !== year || check.getUTCMonth() !== month - 1 || check.getUTCDate() !== day) {
    throw new Error('วันที่ในช่อง ' + field + ' ไม่มีอยู่จริง');
  }
  return text;
}

function safeSheetValue_(value) {
  if (typeof value === 'string' && /^[=+\-@]/.test(value)) return "'" + value;
  return value;
}

function upsertPatient_(sheet, data) {
  const patientId = data.patientId;
  const lastRow = sheet.getLastRow();
  let rowNumber = 0;
  if (lastRow >= 2) {
    const ids = sheet.getRange(2, 1, lastRow - 1, 1).getDisplayValues();
    const index = ids.findIndex(function (row) { return row[0] === patientId; });
    if (index >= 0) rowNumber = index + 2;
  }

  const now = new Date();
  if (!rowNumber) {
    sheet.appendRow([
      safeSheetValue_(patientId), safeSheetValue_(data.patientName), safeSheetValue_(data.village),
      safeSheetValue_(data.patientType), now, now
    ]);
    return;
  }
  const createdAt = sheet.getRange(rowNumber, 5).getValue() || now;
  sheet.getRange(rowNumber, 1, 1, PATIENT_HEADERS.length).setValues([[
    safeSheetValue_(patientId), safeSheetValue_(data.patientName), safeSheetValue_(data.village),
    safeSheetValue_(data.patientType), createdAt, now
  ]]);
}