/**
 * Yercaud e-Sevai — Apps Script backend
 * Reads/writes the "Applications", "Users" and "Notifications" sheets.
 * Function names match exactly what Index.html calls via google.script.run.
 */

const SHEET_NAMES = {
  APPLICATIONS: 'Applications',
  USERS: 'Users',
  NOTIFICATIONS: 'Notifications'
};

// Columns in these sheets hold nested objects/arrays, so they're stored as
// JSON strings in the cell and parsed back into objects on read.
const JSON_FIELDS = {
  Applications: ['documents', 'clearances', 'timeline', 'auditLog']
};

// Expected headers per sheet — used by setupSheets_() to create sheets
// that don't exist yet, and as the canonical column order for new sheets.
const SHEET_HEADERS = {
  Applications: ['id', 'applicationNumber', 'applicantId', 'applicantName', 'phone', 'address', 'village', 'block', 'surveyNumber', 'landType', 'landClassification', 'submissionDate', 'status', 'documents', 'clearances', 'timeline', 'auditLog', 'displaySeq'],
  Users: ['id', 'name', 'username', 'password', 'email', 'phone', 'role', 'department', 'designation'],
  Notifications: ['id', 'kind', 'title', 'message', 'timestamp', 'read', 'appId', 'appNumber', 'targetDept', 'targetRole', 'targetUserId']
};

/* ------------------------------------------------------------------ */
/* Web app entry point                                                 */
/* ------------------------------------------------------------------ */

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index').setTitle('Yercaud e-Sevai — Construction Permission Portal').addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/* ------------------------------------------------------------------ */
/* One-time setup — run this manually from the Apps Script editor to   */
/* create any missing sheet + header row. Safe to re-run; it will not  */
/* touch a sheet that already exists.                                  */
/* ------------------------------------------------------------------ */

function setupSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  Object.keys(SHEET_HEADERS).forEach(name => {
    let sheet = ss.getSheetByName(name);
    if (!sheet) {
      sheet = ss.insertSheet(name);
    }
    if (sheet.getLastRow() === 0) {
      sheet.getRange(1, 1, 1, SHEET_HEADERS[name].length).setValues([SHEET_HEADERS[name]]);
      sheet.setFrozenRows(1);
    }
  });
}

/* ------------------------------------------------------------------ */
/* Generic sheet <-> object helpers                                    */
/* ------------------------------------------------------------------ */

function getSheet_(name) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if (!sheet) {
    throw new Error('Sheet "' + name + '" not found. Run setupSheets() once from the Apps Script editor first.');
  }
  return sheet;
}

function getHeaders_(sheet) {
  const lastCol = sheet.getLastColumn();
  if (lastCol === 0) return [];
  return sheet.getRange(1, 1, 1, lastCol).getValues()[0];
}

function rowToObject_(headers, row, sheetName) {
  const jsonFields = JSON_FIELDS[sheetName] || [];
  const obj = {};
  headers.forEach((key, i) => {
    if (!key) return;
    let value = row[i];
    if (jsonFields.indexOf(key) !== -1) {
      if (value === '' || value === null || value === undefined) {
        value = undefined;
      } else {
        try {
          value = JSON.parse(value);
        } catch (e) {
          // leave the raw string if it somehow isn't valid JSON
        }
      }
    } else if (key === 'read') {
      value = value === true || value === 'true' || value === 'TRUE';
    } else if (value === '') {
      value = undefined;
    }
    obj[key] = value;
  });
  return obj;
}

function objectToRow_(headers, obj, sheetName) {
  const jsonFields = JSON_FIELDS[sheetName] || [];
  return headers.map(key => {
    const value = obj[key];
    if (value === undefined || value === null) return '';
    if (jsonFields.indexOf(key) !== -1) return JSON.stringify(value);
    return value;
  });
}

function listRows_(sheetName) {
  const sheet = getSheet_(sheetName);
  const headers = getHeaders_(sheet);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  const values = sheet.getRange(2, 1, lastRow - 1, headers.length).getValues();
  return values.filter(row => row.some(cell => cell !== '' && cell !== null)).map(row => rowToObject_(headers, row, sheetName));
}

function findRowIndexById_(sheet, headers, id) {
  const idCol = headers.indexOf('id');
  if (idCol === -1) return -1;
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return -1;
  const ids = sheet.getRange(2, idCol + 1, lastRow - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    if (ids[i][0] === id) return i + 2; // +1 for 1-indexing, +1 for header row
  }
  return -1;
}

function appendRow_(sheetName, obj) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = getSheet_(sheetName);
    const headers = getHeaders_(sheet);
    sheet.appendRow(objectToRow_(headers, obj, sheetName));
    return obj;
  } finally {
    lock.releaseLock();
  }
}

function updateRow_(sheetName, obj) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = getSheet_(sheetName);
    const headers = getHeaders_(sheet);
    const rowIndex = findRowIndexById_(sheet, headers, obj.id);
    if (rowIndex === -1) {
      sheet.appendRow(objectToRow_(headers, obj, sheetName));
      return obj;
    }
    const existingValues = sheet.getRange(rowIndex, 1, 1, headers.length).getValues()[0];
    const existing = rowToObject_(headers, existingValues, sheetName);
    const merged = Object.assign({}, existing, obj);
    sheet.getRange(rowIndex, 1, 1, headers.length).setValues([objectToRow_(headers, merged, sheetName)]);
    return merged;
  } finally {
    lock.releaseLock();
  }
}

/* ------------------------------------------------------------------ */
/* Applications                                                        */
/* ------------------------------------------------------------------ */

function gasListApplications() {
  return { rows: listRows_(SHEET_NAMES.APPLICATIONS) };
}

function gasCreateApplication(application) {
  return appendRow_(SHEET_NAMES.APPLICATIONS, application);
}

function gasUpdateApplication(application) {
  return updateRow_(SHEET_NAMES.APPLICATIONS, application);
}

function gasSeedApplications(applications) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = getSheet_(SHEET_NAMES.APPLICATIONS);
    const headers = getHeaders_(sheet);
    const existingIds = new Set(listRows_(SHEET_NAMES.APPLICATIONS).map(a => a.id));
    const toInsert = (applications || []).filter(a => !existingIds.has(a.id));
    if (toInsert.length > 0) {
      const rows = toInsert.map(a => objectToRow_(headers, a, SHEET_NAMES.APPLICATIONS));
      sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, headers.length).setValues(rows);
    }
    return { seeded: toInsert.length };
  } finally {
    lock.releaseLock();
  }
}

/* ------------------------------------------------------------------ */
/* Notifications                                                       */
/* ------------------------------------------------------------------ */

function gasListNotifications() {
  return { rows: listRows_(SHEET_NAMES.NOTIFICATIONS) };
}

function gasCreateNotification(notification) {
  return appendRow_(SHEET_NAMES.NOTIFICATIONS, notification);
}

function gasUpdateNotification(notification) {
  return updateRow_(SHEET_NAMES.NOTIFICATIONS, notification);
}

/* ------------------------------------------------------------------ */
/* Users                                                               */
/* ------------------------------------------------------------------ */

function gasListUsers() {
  return { rows: listRows_(SHEET_NAMES.USERS) };
}

function gasCreateUser(user) {
  return appendRow_(SHEET_NAMES.USERS, user);
}

function gasUpdateUser(user) {
  return updateRow_(SHEET_NAMES.USERS, user);
}
