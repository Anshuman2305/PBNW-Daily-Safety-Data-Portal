/**
 * ============================================================================
 * PBNW Daily Safety Data Portal — Google Apps Script Backend
 * Internal Safety Organisation (ISO), NML HQ
 * ============================================================================
 *
 * SETUP INSTRUCTIONS:
 * 1. Create a new Google Sheet (e.g., "PBNW Daily Safety Data Database").
 * 2. Open Extensions -> Apps Script.
 * 3. Replace the default Code.gs content with this entire script and save.
 * 4. Click Deploy -> New deployment -> Select type: "Web app".
 *    - Description: PBNW Safety Portal API
 *    - Execute as: Me
 *    - Who has access: Anyone (or "Anyone within <your domain>" if strictly internal)
 * 5. Authorize the script when prompted and copy the Web App URL (ends in /exec).
 * 6. Paste that Web App URL into config.js (for all GitHub Pages users) OR
 *    into the portal's "Google Sheet Sync" settings modal.
 *
 * NOTE: Whenever you edit this script later, choose Deploy -> Manage deployments
 * -> Edit (pencil icon) -> Version: "New version" -> Deploy, so your /exec URL
 * stays the same and reflects the updated code.
 */

const CONFIG = {
  PROJECT_NAME: 'PBNW',
  TIMEZONE: 'Asia/Kolkata',
  // Leave blank if this script is bound to your Google Sheet (Extensions -> Apps Script).
  // If using a standalone Apps Script project, paste the Google Sheet ID here:
  SPREADSHEET_ID: '',
  // Optional: set a shared secret token (e.g. 'pbnw-iso-2026') to restrict API writes/reads.
  // Leave empty '' for open team access via the deployed Web App URL.
  API_TOKEN: '',
  REPORTS_SHEET: 'Daily_Reports',
  REGISTER_SHEET: 'Safety_Data_Register'
};

const PARAMETERS = [
  { id: 1,  label: 'Pep Talks/Tool Box Talks (Nos/Nos.)', type: 'pair' },
  { id: 2,  label: 'Spot Safety Appreciation Awards (Nos.)', type: 'number' },
  { id: 3,  label: 'Safety Initiative of the Day (Nos.)', type: 'number' },
  { id: 4,  label: 'VTC Updates', type: 'number' },
  { id: 5,  label: 'Special Classes (Nos.)', type: 'number' },
  { id: 6,  label: 'Unsafe Acts/Unsafe Condition (Nos./Nos.)', type: 'pair' },
  { id: 7,  label: 'Hazard Notifications (Nos.)', type: 'number' },
  { id: 8,  label: 'Alcohol Tests (Nos./Nos.)', type: 'number' },
  { id: 9,  label: 'Security Incidents (Nos.)', type: 'number' },
  { id: 10, label: 'Law & Order Issues (Nos.)', type: 'number' },
  { id: 11, label: 'CCTV Surveillance (No. in working condition/Nos. Installed)', type: 'flex' },
  { id: 12, label: 'Fire Incidents (Nos.)', type: 'number' },
  { id: 13, label: 'Near Miss/First Aid Injuries/Serious Bodily Injury/Reportable Injury/Fatal Injuries (NM/FA/SB/RP/FI)', type: 'flex' }
];

const REPORTS_HEADERS = [
  'Date',
  'Project',
  'Updated At',
  'Pep / TBT Total',
  'Awards Total',
  'Initiatives Total',
  'UA / UC Total',
  'Alcohol Tests Total',
  'CCTV Status',
  'Incidents / Injuries Total'
];

const REGISTER_HEADERS = [
  'Date',
  'Project',
  'Sl. No.',
  'Key Safety Parameter',
  'Mine Area',
  'Outside Mine Area',
  'Total',
  'Remarks',
  'Updated At'
];

// ============================================================================
// GOOGLE SHEETS CUSTOM MENU
// ============================================================================

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('PBNW Safety Portal')
    .addItem('Initialize / Repair Sheets', 'initializeDatabaseSheets')
    .addItem('Seed Sample Record (30/11/2026)', 'seedSampleRecordFromMenu')
    .addToUi();
}

function initializeDatabaseSheets() {
  const ss = getSpreadsheet_();
  const records = getAllRecords_(ss);
  const reportsSheet = ensureReportsSheet_(ss);
  const registerSheet = ensureRegisterSheet_(ss);

  // Re-sync existing records with updated Date/Time formatting and remove legacy Rows JSON column
  if (Object.keys(records).length > 0) {
    upsertRecords_(Object.keys(records).map(function (k) { return records[k]; }));
  } else {
    removeExtraColumns_(reportsSheet, REPORTS_HEADERS.length);
    removeExtraColumns_(registerSheet, REGISTER_HEADERS.length);
  }

  SpreadsheetApp.getUi().alert('PBNW Safety Portal sheets ("Daily_Reports" and "Safety_Data_Register") are initialized and formatted.');
}

function seedSampleRecordFromMenu() {
  const sample = {
    date: '2026-11-30',
    project: CONFIG.PROJECT_NAME,
    updatedAt: new Date().toISOString(),
    rows: [
      { id: 1,  mine: '4/3', outside: '0/1', total: '4/4', remarks: '' },
      { id: 2,  mine: '0',   outside: '0',   total: '0',   remarks: '' },
      { id: 3,  mine: '0',   outside: '0',   total: '0',   remarks: '' },
      { id: 4,  mine: '0',   outside: '0',   total: '0',   remarks: '' },
      { id: 5,  mine: '0',   outside: '0',   total: '0',   remarks: '' },
      { id: 6,  mine: '0/4', outside: '1/1', total: '1/5', remarks: '' },
      { id: 7,  mine: '0',   outside: '0',   total: '0',   remarks: '' },
      { id: 8,  mine: '76',  outside: '18',  total: '94',  remarks: '' },
      { id: 9,  mine: '0',   outside: '0',   total: '0',   remarks: '' },
      { id: 10, mine: '0',   outside: '0',   total: '0',   remarks: '' },
      { id: 11, mine: '30',  outside: '0',   total: '30',  remarks: '' },
      { id: 12, mine: '0',   outside: '0',   total: '0',   remarks: '' },
      { id: 13, mine: '0',   outside: '0',   total: '0',   remarks: '' }
    ]
  };
  upsertRecords_([sample]);
  SpreadsheetApp.getUi().alert('Sample record for 30/11/2026 has been written to Google Sheets.');
}

// ============================================================================
// HTTP HANDLERS (doGet / doPost)
// ============================================================================

function doGet(e) {
  try {
    const params = (e && e.parameter) || {};
    const action = String(params.action || 'getAll').trim();
    const token = String(params.token || '').trim();

    if (!isAuthorized_(token)) {
      return jsonResponse_({ ok: false, error: 'Unauthorized: invalid or missing API token.' });
    }

    const ss = getSpreadsheet_();

    if (action === 'ping') {
      const records = getAllRecords_(ss);
      return jsonResponse_({
        ok: true,
        app: 'PBNW Daily Safety Data Portal',
        project: CONFIG.PROJECT_NAME,
        spreadsheetName: ss.getName(),
        spreadsheetUrl: ss.getUrl(),
        recordCount: Object.keys(records).length,
        serverTime: new Date().toISOString()
      });
    }

    if (action === 'getAll') {
      const records = getAllRecords_(ss);
      return jsonResponse_({
        ok: true,
        project: CONFIG.PROJECT_NAME,
        spreadsheetName: ss.getName(),
        spreadsheetUrl: ss.getUrl(),
        records: records,
        serverTime: new Date().toISOString()
      });
    }

    return jsonResponse_({ ok: false, error: 'Unsupported GET action: ' + action });
  } catch (err) {
    return jsonResponse_({ ok: false, error: err && err.message ? err.message : String(err) });
  }
}

function doPost(e) {
  try {
    const rawBody = e && e.postData && e.postData.contents ? e.postData.contents : '{}';
    const payload = JSON.parse(rawBody);
    const action = String(payload.action || '').trim();
    const token = String(payload.token || (e && e.parameter && e.parameter.token) || '').trim();

    if (!isAuthorized_(token)) {
      return jsonResponse_({ ok: false, error: 'Unauthorized: invalid or missing API token.' });
    }

    if (action === 'ping') {
      const ss = getSpreadsheet_();
      const records = getAllRecords_(ss);
      return jsonResponse_({
        ok: true,
        project: CONFIG.PROJECT_NAME,
        spreadsheetName: ss.getName(),
        spreadsheetUrl: ss.getUrl(),
        recordCount: Object.keys(records).length
      });
    }

    if (action === 'upsert') {
      if (!payload.record) {
        return jsonResponse_({ ok: false, error: 'Missing record payload.' });
      }
      const saved = upsertRecords_([payload.record]);
      return jsonResponse_({
        ok: true,
        action: 'upsert',
        date: saved[0].date,
        record: saved[0],
        serverTime: new Date().toISOString()
      });
    }

    if (action === 'bulkUpsert') {
      const list = Array.isArray(payload.records) ? payload.records : [];
      if (list.length === 0) {
        return jsonResponse_({ ok: true, action: 'bulkUpsert', count: 0 });
      }
      const saved = upsertRecords_(list);
      return jsonResponse_({
        ok: true,
        action: 'bulkUpsert',
        count: saved.length,
        serverTime: new Date().toISOString()
      });
    }

    if (action === 'delete') {
      const date = parseSheetDateToIso_(payload.date);
      if (!date) {
        return jsonResponse_({ ok: false, error: 'Invalid date format. Expected YYYY-MM-DD or DD/MM/YYYY.' });
      }
      const removed = deleteRecord_(date);
      return jsonResponse_({
        ok: true,
        action: 'delete',
        date: date,
        removed: removed,
        serverTime: new Date().toISOString()
      });
    }

    return jsonResponse_({ ok: false, error: 'Unsupported POST action: ' + action });
  } catch (err) {
    return jsonResponse_({ ok: false, error: err && err.message ? err.message : String(err) });
  }
}

// ============================================================================
// DATABASE READ / WRITE OPERATIONS
// ============================================================================

function getSpreadsheet_() {
  const propId = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
  const id = (CONFIG.SPREADSHEET_ID || propId || '').trim();
  if (id) {
    return SpreadsheetApp.openById(id);
  }
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (!active) {
    throw new Error('No active Google Spreadsheet found. Bind this script to a Google Sheet or set CONFIG.SPREADSHEET_ID.');
  }
  return active;
}

function isAuthorized_(token) {
  const propToken = PropertiesService.getScriptProperties().getProperty('API_TOKEN');
  const expected = String(CONFIG.API_TOKEN || propToken || '').trim();
  if (!expected) return true;
  return token === expected;
}

function ensureReportsSheet_(ss) {
  let sheet = ss.getSheetByName(CONFIG.REPORTS_SHEET);
  if (!sheet) {
    sheet = ss.insertSheet(CONFIG.REPORTS_SHEET);
  }
  const headerRange = sheet.getRange(1, 1, 1, REPORTS_HEADERS.length);
  const existingHeaders = sheet.getLastRow() >= 1
    ? sheet.getRange(1, 1, 1, Math.min(sheet.getLastColumn() || REPORTS_HEADERS.length, REPORTS_HEADERS.length)).getDisplayValues()[0]
    : [];
  const needsHeader = sheet.getLastRow() === 0 || existingHeaders.join('|') !== REPORTS_HEADERS.join('|');
  if (needsHeader) {
    headerRange.setValues([REPORTS_HEADERS]);
    styleHeaderRow_(headerRange, sheet, [115, 85, 200, 130, 115, 130, 120, 145, 115, 165]);
  }
  return sheet;
}

function ensureRegisterSheet_(ss) {
  let sheet = ss.getSheetByName(CONFIG.REGISTER_SHEET);
  if (!sheet) {
    sheet = ss.insertSheet(CONFIG.REGISTER_SHEET);
  }
  const headerRange = sheet.getRange(1, 1, 1, REGISTER_HEADERS.length);
  const existingHeaders = sheet.getLastRow() >= 1
    ? sheet.getRange(1, 1, 1, Math.min(sheet.getLastColumn() || REGISTER_HEADERS.length, REGISTER_HEADERS.length)).getDisplayValues()[0]
    : [];
  const needsHeader = sheet.getLastRow() === 0 || existingHeaders.join('|') !== REGISTER_HEADERS.join('|');
  if (needsHeader) {
    headerRange.setValues([REGISTER_HEADERS]);
    styleHeaderRow_(headerRange, sheet, [115, 80, 70, 420, 120, 140, 110, 220, 200]);
  }
  return sheet;
}

function removeExtraColumns_(sheet, expectedCols) {
  const lastCol = sheet.getLastColumn();
  if (lastCol > expectedCols) {
    sheet.deleteColumns(expectedCols + 1, lastCol - expectedCols);
  }
}

function styleHeaderRow_(headerRange, sheet, widths) {
  headerRange
    .setBackground('#FED7AA')
    .setFontColor('#000000')
    .setFontWeight('bold')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle')
    .setBorder(true, true, true, true, true, true, '#000000', SpreadsheetApp.BorderStyle.SOLID);
  sheet.setFrozenRows(1);
  sheet.setRowHeight(1, 30);
  if (Array.isArray(widths)) {
    widths.forEach(function (w, idx) {
      sheet.setColumnWidth(idx + 1, w);
    });
  }
}

function getAllRecords_(ss) {
  const regSheet = ensureRegisterSheet_(ss);
  const regLastRow = regSheet.getLastRow();
  const records = {};

  if (regLastRow >= 2) {
    const regValues = regSheet.getRange(2, 1, regLastRow - 1, REGISTER_HEADERS.length).getDisplayValues();
    const grouped = {};

    regValues.forEach(function (r) {
      const isoDate = parseSheetDateToIso_(r[0]);
      if (!isoDate) return;
      if (!grouped[isoDate]) {
        grouped[isoDate] = {
          date: isoDate,
          project: String(r[1] || CONFIG.PROJECT_NAME).trim() || CONFIG.PROJECT_NAME,
          updatedAt: parseUpdatedAtToIso_(r[8]),
          rows: []
        };
      }
      const rowUpdatedIso = parseUpdatedAtToIso_(r[8]);
      if (rowUpdatedIso && (!grouped[isoDate].updatedAt || rowUpdatedIso > grouped[isoDate].updatedAt)) {
        grouped[isoDate].updatedAt = rowUpdatedIso;
      }
      const id = parseInt(r[2], 10);
      if (!isNaN(id)) {
        grouped[isoDate].rows.push({
          id: id,
          mine: String(r[4] || '0'),
          outside: String(r[5] || '0'),
          total: String(r[6] || '0'),
          remarks: String(r[7] || '')
        });
      }
    });

    Object.keys(grouped).forEach(function (isoDate) {
      records[isoDate] = normalizeRecord_(grouped[isoDate]);
    });
  }

  // Backward-compatible fallback: if legacy 11th column ("Rows JSON") exists in Daily_Reports
  // for any date not yet in Safety_Data_Register, recover it seamlessly.
  const reportsSheet = ensureReportsSheet_(ss);
  const repLastRow = reportsSheet.getLastRow();
  const repLastCol = reportsSheet.getLastColumn();
  if (repLastRow >= 2 && repLastCol >= 11) {
    const legacyValues = reportsSheet.getRange(2, 1, repLastRow - 1, 11).getDisplayValues();
    legacyValues.forEach(function (row) {
      const isoDate = parseSheetDateToIso_(row[0]);
      if (!isoDate || records[isoDate]) return;
      const rawJson = String(row[10] || '').trim();
      if (!rawJson) return;
      try {
        const parsedRows = JSON.parse(rawJson);
        if (Array.isArray(parsedRows)) {
          records[isoDate] = normalizeRecord_({
            date: isoDate,
            project: String(row[1] || CONFIG.PROJECT_NAME).trim() || CONFIG.PROJECT_NAME,
            updatedAt: parseUpdatedAtToIso_(row[2]),
            rows: parsedRows
          });
        }
      } catch (e) {
        // Ignore invalid legacy JSON
      }
    });
  }

  return records;
}

function upsertRecords_(incomingList) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = getSpreadsheet_();
    const reportsSheet = ensureReportsSheet_(ss);
    const registerSheet = ensureRegisterSheet_(ss);

    const normalizedList = incomingList.map(function (rec) {
      return normalizeRecord_(rec);
    });

    // Load all existing records, then apply incoming updates
    const allRecords = getAllRecords_(ss);
    normalizedList.forEach(function (rec) {
      allRecords[rec.date] = rec;
    });

    writeAllRecordsToSheets_(reportsSheet, registerSheet, allRecords);
    return normalizedList;
  } finally {
    lock.releaseLock();
  }
}

function deleteRecord_(date) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = getSpreadsheet_();
    const reportsSheet = ensureReportsSheet_(ss);
    const registerSheet = ensureRegisterSheet_(ss);

    const isoDate = parseSheetDateToIso_(date);
    if (!isoDate) return false;

    const allRecords = getAllRecords_(ss);
    const existed = Boolean(allRecords[isoDate]);
    delete allRecords[isoDate];

    writeAllRecordsToSheets_(reportsSheet, registerSheet, allRecords);
    return existed;
  } finally {
    lock.releaseLock();
  }
}

function writeAllRecordsToSheets_(reportsSheet, registerSheet, allRecords) {
  const sortedDates = Object.keys(allRecords).sort().reverse(); // Newest YYYY-MM-DD first

  // 1. Write Daily_Reports (10 columns, NO Rows JSON column)
  removeExtraColumns_(reportsSheet, REPORTS_HEADERS.length);
  const reportRows = sortedDates.map(function (d) {
    return buildReportsSheetRow_(allRecords[d]);
  });
  writeTableBody_(reportsSheet, REPORTS_HEADERS.length, reportRows, [
    '@', '@', '@', '@', '0', '0', '@', '0', '@', '0'
  ]);

  // 2. Write Safety_Data_Register (9 columns, 13 rows per date)
  removeExtraColumns_(registerSheet, REGISTER_HEADERS.length);
  const regRows = [];
  sortedDates.forEach(function (d) {
    const rec = allRecords[d];
    const displayDate = formatDateDDMMYYYY_(rec.date);
    const displayUpdatedAt = formatUpdatedAtForSheet_(rec.updatedAt);

    rec.rows
      .slice()
      .sort(function (a, b) { return a.id - b.id; })
      .forEach(function (r) {
        const paramMeta = PARAMETERS.find(function (p) { return p.id === r.id; });
        regRows.push([
          displayDate,
          rec.project,
          String(r.id),
          paramMeta ? paramMeta.label : ('Parameter ' + r.id),
          String(r.mine),
          String(r.outside),
          String(r.total),
          String(r.remarks || ''),
          displayUpdatedAt
        ]);
      });
  });

  writeTableBody_(registerSheet, REGISTER_HEADERS.length, regRows, [
    '@', '@', '0', '@', '@', '@', '@', '@', '@'
  ]);
}

function writeTableBody_(sheet, numCols, rows, colFormats) {
  const existingLastRow = sheet.getLastRow();
  if (existingLastRow >= 2) {
    sheet.getRange(2, 1, existingLastRow - 1, numCols).clearContent();
  }
  if (!rows || rows.length === 0) {
    return;
  }
  const targetRange = sheet.getRange(2, 1, rows.length, numCols);
  // Apply plain-text '@' formats BEFORE writing values so '30/11/2026' and '4/3' never auto-convert!
  if (Array.isArray(colFormats)) {
    colFormats.forEach(function (fmt, colIdx) {
      if (fmt) {
        sheet.getRange(2, colIdx + 1, rows.length, 1).setNumberFormat(fmt);
      }
    });
  }
  targetRange.setValues(rows);
  targetRange.setVerticalAlignment('middle');
}

function buildReportsSheetRow_(rec) {
  const rowMap = {};
  rec.rows.forEach(function (r) { rowMap[r.id] = r; });

  const pepTbt = (rowMap[1] && rowMap[1].total) || '0/0';
  const awards = parseNum_(rowMap[2] && rowMap[2].total);
  const initiatives = parseNum_(rowMap[3] && rowMap[3].total);
  const uauc = (rowMap[6] && rowMap[6].total) || '0/0';
  const alcohol = parseNum_(rowMap[8] && rowMap[8].total);
  const cctv = (rowMap[11] && rowMap[11].total) || '0';
  const incidents =
    parseNum_(rowMap[9] && rowMap[9].total) +
    parseNum_(rowMap[10] && rowMap[10].total) +
    parseNum_(rowMap[12] && rowMap[12].total) +
    sumAllSegments_(rowMap[13] && rowMap[13].total);

  return [
    formatDateDDMMYYYY_(rec.date),
    rec.project,
    formatUpdatedAtForSheet_(rec.updatedAt),
    pepTbt,
    awards,
    initiatives,
    uauc,
    alcohol,
    cctv,
    incidents
  ];
}

// ============================================================================
// DATE, TIME & NORMALIZATION HELPERS
// ============================================================================

function normalizeRecord_(rec) {
  const isoDate = parseSheetDateToIso_(rec && rec.date);
  if (!isoDate) {
    throw new Error('Invalid record date "' + ((rec && rec.date) || '') + '". Expected YYYY-MM-DD or DD/MM/YYYY.');
  }
  const updatedAt = parseUpdatedAtToIso_(rec && rec.updatedAt) || new Date().toISOString();
  const incomingRows = Array.isArray(rec && rec.rows) ? rec.rows : [];
  const byId = {};
  incomingRows.forEach(function (r) {
    if (r && r.id != null) byId[Number(r.id)] = r;
  });

  const rows = PARAMETERS.map(function (param) {
    const src = byId[param.id] || {};
    const defaultVal = param.type === 'pair' ? '0/0' : '0';
    const mine = String(src.mine != null && String(src.mine).trim() !== '' ? src.mine : defaultVal).trim();
    const outside = String(src.outside != null && String(src.outside).trim() !== '' ? src.outside : defaultVal).trim();
    const total = sumSlashValues_(mine, outside);
    const remarks = String(src.remarks || '').trim();
    return {
      id: param.id,
      mine: mine,
      outside: outside,
      total: total,
      remarks: remarks
    };
  });

  return {
    date: isoDate,
    project: CONFIG.PROJECT_NAME,
    updatedAt: updatedAt,
    rows: rows
  };
}

/**
 * Parses YYYY-MM-DD, DD/MM/YYYY, or DD.MM.YYYY into canonical YYYY-MM-DD.
 */
function parseSheetDateToIso_(val) {
  const s = String(val || '').trim();
  if (/^\d{4}-\d{2}-\d{2}$/.test(s)) {
    return s;
  }
  const dmy = s.match(/^(\d{2})[\/.](\d{2})[\/.](\d{4})$/);
  if (dmy) {
    return dmy[3] + '-' + dmy[2] + '-' + dmy[1];
  }
  return '';
}

/**
 * Formats canonical YYYY-MM-DD into DD/MM/YYYY for Google Sheets display.
 */
function formatDateDDMMYYYY_(isoDate) {
  const iso = parseSheetDateToIso_(isoDate);
  if (!iso) return '';
  const parts = iso.split('-');
  return parts[2] + '/' + parts[1] + '/' + parts[0];
}

/**
 * Formats an ISO timestamp or Date into "DD/MM/YYYY, hh:mm:ss AM/PM" in IST (Asia/Kolkata).
 */
function formatUpdatedAtForSheet_(val) {
  const iso = parseUpdatedAtToIso_(val);
  const d = iso ? new Date(iso) : new Date();
  return Utilities.formatDate(d, CONFIG.TIMEZONE || 'Asia/Kolkata', 'dd/MM/yyyy, hh:mm:ss a');
}

/**
 * Parses ISO timestamps or "DD/MM/YYYY, hh:mm:ss AM/PM" (IST) into canonical ISO string.
 */
function parseUpdatedAtToIso_(val) {
  const s = String(val || '').trim();
  if (!s) return '';

  // Match DD/MM/YYYY, hh:mm(:ss) AM/PM or 24-hour DD/MM/YYYY, HH:mm(:ss)
  const m = s.match(/^(\d{2})[\/.](\d{2})[\/.](\d{4}),?\s+(\d{1,2}):(\d{2})(?::(\d{2}))?(?:\s*(AM|PM))?$/i);
  if (m) {
    const dd = m[1];
    const mm = m[2];
    const yyyy = m[3];
    let hh = parseInt(m[4], 10);
    const min = m[5];
    const sec = m[6] || '00';
    const ampm = m[7] ? m[7].toUpperCase() : '';

    if (ampm === 'PM' && hh < 12) hh += 12;
    if (ampm === 'AM' && hh === 12) hh = 0;

    const hhStr = (hh < 10 ? '0' : '') + hh;
    const istIso = yyyy + '-' + mm + '-' + dd + 'T' + hhStr + ':' + min + ':' + sec + '+05:30';
    const parsed = new Date(istIso);
    if (!isNaN(parsed.getTime())) {
      return parsed.toISOString();
    }
  }

  const d = new Date(s);
  if (!isNaN(d.getTime())) {
    return d.toISOString();
  }
  return '';
}

function parseNum_(val) {
  const n = parseInt(String(val == null ? '' : val).trim(), 10);
  return isNaN(n) ? 0 : Math.max(0, n);
}

function sumSlashValues_(valA, valB) {
  const strA = String(valA == null ? '0' : valA).trim() || '0';
  const strB = String(valB == null ? '0' : valB).trim() || '0';
  const partsA = strA.split('/').map(parseNum_);
  const partsB = strB.split('/').map(parseNum_);
  const maxLen = Math.max(partsA.length, partsB.length);
  const summed = [];
  for (var i = 0; i < maxLen; i++) {
    summed.push((partsA[i] || 0) + (partsB[i] || 0));
  }
  return summed.join('/');
}

function sumAllSegments_(val) {
  return String(val == null ? '0' : val)
    .trim()
    .split('/')
    .reduce(function (acc, p) { return acc + parseNum_(p); }, 0);
}

function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
