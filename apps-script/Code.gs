/**
 * ============================================================================
 * Customer Territory Change — Google Sheets Backend (Apps Script Web App)
 * ============================================================================
 * Replaces Firebase Realtime Database with Google Sheets.
 *
 * Tabs auto-created on first run:
 *   1. Depots      (Depot Code, Depot Name, Assign To, AG, ONCO, OPHTHA)
 *   2. Signatures  (Safe Key, Assign To, Signer Name, Sign Date)
 *   3. Summary     (Division, Done By, Signer Name, Sign Date)
 *   4. Settings    (Key, Value -> month, year, adminPinHash)
 *   5. UserPins    (Safe Key, Assign To, PIN Hash)
 *
 * Deploy as Web App:
 *   Execute as: Me
 *   Who has access: Anyone
 * ============================================================================
 */

var SHEET_NAMES = {
  DEPOTS: 'Depots',
  SIGNATURES: 'Signatures',
  SUMMARY: 'Summary',
  SETTINGS: 'Settings',
  USER_PINS: 'UserPins'
};

var DEFAULT_DEPOTS = [
  { code: '1313', name: 'Narayanganj', assignTo: 'Mamun' },
  { code: '1316', name: 'Sylhet',      assignTo: 'Mamun' },
  { code: '1331', name: 'Chandpur',    assignTo: 'Mamun' },
  { code: '1332', name: 'B.Baria',     assignTo: 'Mamun' },
  { code: '1335', name: 'Kushtia',     assignTo: 'Mamun' },
  { code: '1312', name: 'Uttara',      assignTo: 'Masud Rana' },
  { code: '1321', name: 'Rajshahi',    assignTo: 'Masud Rana' },
  { code: '1327', name: 'Faridpur',    assignTo: 'Masud Rana' },
  { code: '1323', name: 'Dinajpur',    assignTo: 'Monzur' },
  { code: '1328', name: "Cox's Bazar", assignTo: 'Monzur' },
  { code: '1333', name: 'Moulvibazar', assignTo: 'Monzur' },
  { code: '1334', name: 'Kishoregonj', assignTo: 'Monzur' },
  { code: '1336', name: 'Keraniganj',  assignTo: 'Monzur' },
  { code: '1311', name: 'Dhanmondi',   assignTo: 'Mostafij' },
  { code: '1317', name: 'Cumilla',     assignTo: 'Mostafij' },
  { code: '1322', name: 'Rangpur',     assignTo: 'Mostafij' },
  { code: '1329', name: 'Tangail',     assignTo: 'Mostafij' },
  { code: '1320', name: 'Bogura',      assignTo: 'Shahria' },
  { code: '1324', name: 'Jashore',     assignTo: 'Shahria' },
  { code: '1325', name: 'Khulna',      assignTo: 'Shahria' },
  { code: '1330', name: 'Pabna',       assignTo: 'Shahria' },
  { code: '1318', name: 'Noakhali',    assignTo: 'Siddique' },
  { code: '1326', name: 'Barishal',    assignTo: 'Siddique' },
  { code: '1319', name: 'Feni',        assignTo: 'Zubair' },
  { code: '1310', name: 'Paltan',      assignTo: 'Zubair' },
  { code: '1314', name: 'Mymensingh',  assignTo: 'Zubair' },
  { code: '1315', name: 'Chattagram',  assignTo: 'Zubair' }
];

// ============================================================================
// HTTP ENTRY POINTS
// ============================================================================

function doGet(e) {
  try {
    var action = (e && e.parameter && e.parameter.action) ? String(e.parameter.action) : 'getAll';

    if (action === 'ping') {
      ensureSheetsInitialized_();
      return jsonResponse_({
        ok: true,
        status: 'pong',
        serverTime: new Date().toISOString()
      });
    }

    ensureSheetsInitialized_();
    var payload = getFullPayload_();
    return jsonResponse_({
      ok: true,
      serverTime: new Date().toISOString(),
      data: payload
    });
  } catch (err) {
    return jsonResponse_({
      ok: false,
      error: err && err.message ? err.message : String(err)
    });
  }
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
  } catch (lockErr) {
    return jsonResponse_({
      ok: false,
      error: 'Server busy. Please retry in a moment.'
    });
  }

  try {
    ensureSheetsInitialized_();

    var rawBody = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    var req = JSON.parse(rawBody);
    var action = req.action || '';
    var p = req.payload || {};

    switch (action) {
      case 'updateCheck':
        handleBatchUpdateChecks_([{ code: p.code, category: p.category, checked: p.checked }]);
        break;

      case 'batchUpdateChecks':
        handleBatchUpdateChecks_(Array.isArray(p.items) ? p.items : []);
        break;

      case 'saveGroupSignature':
        handleSaveGroupSignature_(p);
        break;

      case 'updatePeriod':
        handleUpdatePeriod_(p);
        break;

      case 'updateSummaryDoneBy':
        handleUpdateSummaryDoneBy_(p);
        break;

      case 'saveDivisionSignature':
        handleSaveDivisionSignature_(p);
        break;

      case 'resetMonth':
        handleResetMonth_();
        break;

      case 'addDepot':
        handleAddDepot_(p);
        break;

      case 'updateDepot':
        handleUpdateDepot_(p);
        break;

      case 'deleteDepot':
        handleDeleteDepot_(p);
        break;

      case 'restoreDefaultDepots':
        handleRestoreDefaultDepots_();
        break;

      case 'setAdminPin':
        handleSetAdminPin_(p);
        break;

      case 'setUserPin':
        handleSetUserPin_(p);
        break;

      case 'revokeUserPin':
        handleRevokeUserPin_(p);
        break;

      case 'addEmployee':
        handleAddEmployee_(p);
        break;

      case 'renameEmployee':
        handleRenameEmployee_(p);
        break;

      case 'deleteEmployee':
        handleDeleteEmployee_(p);
        break;

      default:
        return jsonResponse_({ ok: false, error: 'Unknown action: ' + action });
    }

    SpreadsheetApp.flush();
    return jsonResponse_({
      ok: true,
      serverTime: new Date().toISOString(),
      data: getFullPayload_()
    });
  } catch (err) {
    return jsonResponse_({
      ok: false,
      error: err && err.message ? err.message : String(err)
    });
  } finally {
    try { lock.releaseLock(); } catch (ignore) {}
  }
}

/**
 * Optional: Run this once manually from the Apps Script editor to
 * pre-create and format all 5 tabs immediately.
 */
function setupSheets() {
  ensureSheetsInitialized_();
}

// ============================================================================
// INITIALIZATION & FORMATTING
// ============================================================================

function getSpreadsheet_() {
  return SpreadsheetApp.getActiveSpreadsheet();
}

function styleHeaderRow_(sheet, headers, colWidths) {
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  var headerRange = sheet.getRange(1, 1, 1, headers.length);
  headerRange
    .setBackground('#0f172a')
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setHorizontalAlignment('center');
  sheet.setFrozenRows(1);
  if (colWidths) {
    for (var i = 0; i < colWidths.length; i++) {
      sheet.setColumnWidth(i + 1, colWidths[i]);
    }
  }
}

function ensureSheetsInitialized_() {
  var ss = getSpreadsheet_();

  // 1. Depots
  var depotsSheet = ss.getSheetByName(SHEET_NAMES.DEPOTS);
  if (!depotsSheet) {
    depotsSheet = ss.insertSheet(SHEET_NAMES.DEPOTS);
    styleHeaderRow_(
      depotsSheet,
      ['Depot Code', 'Depot Name', 'Assign To', 'AG', 'ONCO', 'OPHTHA'],
      [110, 170, 140, 80, 80, 80]
    );
    depotsSheet.getRange('A:A').setNumberFormat('@');
    var initialRows = DEFAULT_DEPOTS.map(function (d) {
      return [String(d.code), String(d.name), String(d.assignTo), 'No', 'No', 'No'];
    });
    depotsSheet.getRange(2, 1, initialRows.length, 6).setValues(initialRows);
  } else if (depotsSheet.getLastRow() === 0) {
    styleHeaderRow_(
      depotsSheet,
      ['Depot Code', 'Depot Name', 'Assign To', 'AG', 'ONCO', 'OPHTHA'],
      [110, 170, 140, 80, 80, 80]
    );
    depotsSheet.getRange('A:A').setNumberFormat('@');
  }

  // 2. Signatures
  var sigSheet = ss.getSheetByName(SHEET_NAMES.SIGNATURES);
  if (!sigSheet) {
    sigSheet = ss.insertSheet(SHEET_NAMES.SIGNATURES);
    styleHeaderRow_(
      sigSheet,
      ['Safe Key', 'Assign To', 'Signer Name', 'Sign Date'],
      [140, 150, 180, 130]
    );
    sigSheet.getRange('A:D').setNumberFormat('@');
  } else if (sigSheet.getLastRow() === 0) {
    styleHeaderRow_(
      sigSheet,
      ['Safe Key', 'Assign To', 'Signer Name', 'Sign Date'],
      [140, 150, 180, 130]
    );
  }

  // 3. Summary
  var sumSheet = ss.getSheetByName(SHEET_NAMES.SUMMARY);
  if (!sumSheet) {
    sumSheet = ss.insertSheet(SHEET_NAMES.SUMMARY);
    styleHeaderRow_(
      sumSheet,
      ['Division', 'Done By', 'Signer Name', 'Sign Date'],
      [120, 200, 180, 130]
    );
    sumSheet.getRange('A:D').setNumberFormat('@');
    sumSheet.getRange(2, 1, 2, 4).setValues([
      ['Pharma', '', '', ''],
      ['DNR', '', '', '']
    ]);
  } else if (sumSheet.getLastRow() < 2) {
    styleHeaderRow_(
      sumSheet,
      ['Division', 'Done By', 'Signer Name', 'Sign Date'],
      [120, 200, 180, 130]
    );
    sumSheet.getRange(2, 1, 2, 4).setValues([
      ['Pharma', '', '', ''],
      ['DNR', '', '', '']
    ]);
  }

  // 4. Settings
  var settingsSheet = ss.getSheetByName(SHEET_NAMES.SETTINGS);
  if (!settingsSheet) {
    settingsSheet = ss.insertSheet(SHEET_NAMES.SETTINGS);
    styleHeaderRow_(settingsSheet, ['Key', 'Value'], [160, 460]);
    settingsSheet.getRange('A:B').setNumberFormat('@');
    settingsSheet.getRange(2, 1, 3, 2).setValues([
      ['month', 'December'],
      ['year', '2026'],
      ['adminPinHash', '']
    ]);
  } else if (settingsSheet.getLastRow() === 0) {
    styleHeaderRow_(settingsSheet, ['Key', 'Value'], [160, 460]);
    settingsSheet.getRange('A:B').setNumberFormat('@');
    settingsSheet.getRange(2, 1, 3, 2).setValues([
      ['month', 'December'],
      ['year', '2026'],
      ['adminPinHash', '']
    ]);
  }

  // 5. UserPins
  var pinsSheet = ss.getSheetByName(SHEET_NAMES.USER_PINS);
  if (!pinsSheet) {
    pinsSheet = ss.insertSheet(SHEET_NAMES.USER_PINS);
    styleHeaderRow_(pinsSheet, ['Safe Key', 'Assign To', 'PIN Hash'], [150, 160, 460]);
    pinsSheet.getRange('A:C').setNumberFormat('@');
  } else if (pinsSheet.getLastRow() === 0) {
    styleHeaderRow_(pinsSheet, ['Safe Key', 'Assign To', 'PIN Hash'], [150, 160, 460]);
    pinsSheet.getRange('A:C').setNumberFormat('@');
  }

  // Remove default empty "Sheet1" if we just created all 5 tabs and Sheet1 is blank
  var defaultSheet = ss.getSheetByName('Sheet1');
  if (defaultSheet && ss.getSheets().length > 5 && defaultSheet.getLastRow() === 0) {
    try { ss.deleteSheet(defaultSheet); } catch (ignore) {}
  }
}

// ============================================================================
// READ FULL PAYLOAD
// ============================================================================

function parseBool_(val) {
  if (val === true) return true;
  var s = String(val || '').trim().toLowerCase();
  return s === 'true' || s === 'yes' || s === '1';
}

function getFullPayload_() {
  var ss = getSpreadsheet_();

  // 1. Settings
  var settingsMap = {};
  var settingsSheet = ss.getSheetByName(SHEET_NAMES.SETTINGS);
  if (settingsSheet && settingsSheet.getLastRow() > 1) {
    var sVals = settingsSheet.getRange(2, 1, settingsSheet.getLastRow() - 1, 2).getValues();
    for (var i = 0; i < sVals.length; i++) {
      var k = String(sVals[i][0] || '').trim();
      if (k) settingsMap[k] = String(sVals[i][1] || '').trim();
    }
  }

  // 2. Depots & Checks
  var depots = [];
  var checks = {};
  var depotsSheet = ss.getSheetByName(SHEET_NAMES.DEPOTS);
  if (depotsSheet && depotsSheet.getLastRow() > 1) {
    var dVals = depotsSheet.getRange(2, 1, depotsSheet.getLastRow() - 1, 6).getValues();
    for (var d = 0; d < dVals.length; d++) {
      var code = String(dVals[d][0] || '').trim();
      var name = String(dVals[d][1] || '').trim();
      var assignTo = String(dVals[d][2] || '').trim();
      if (!code && !name) continue;
      depots.push({ code: code, name: name, assignTo: assignTo });
      checks[code] = {
        AG: parseBool_(dVals[d][3]),
        ONCO: parseBool_(dVals[d][4]),
        OPHTHA: parseBool_(dVals[d][5])
      };
    }
  }

  // 3. Group Signatures
  var groupSignatures = {};
  var sigSheet = ss.getSheetByName(SHEET_NAMES.SIGNATURES);
  if (sigSheet && sigSheet.getLastRow() > 1) {
    var sigVals = sigSheet.getRange(2, 1, sigSheet.getLastRow() - 1, 4).getValues();
    for (var s = 0; s < sigVals.length; s++) {
      var safeKey = String(sigVals[s][0] || '').trim();
      var sigName = String(sigVals[s][2] || '').trim();
      var sigDate = String(sigVals[s][3] || '').trim();
      if (safeKey && sigName) {
        groupSignatures[safeKey] = { name: sigName, date: sigDate };
      }
    }
  }

  // 4. Summary
  var summary = {
    Pharma: { doneBy: '', sigName: '', sigDate: '' },
    DNR:    { doneBy: '', sigName: '', sigDate: '' }
  };
  var sumSheet = ss.getSheetByName(SHEET_NAMES.SUMMARY);
  if (sumSheet && sumSheet.getLastRow() > 1) {
    var sumVals = sumSheet.getRange(2, 1, sumSheet.getLastRow() - 1, 4).getValues();
    for (var m = 0; m < sumVals.length; m++) {
      var divKey = String(sumVals[m][0] || '').trim();
      if (divKey === 'Pharma' || divKey === 'DNR') {
        summary[divKey] = {
          doneBy: String(sumVals[m][1] || '').trim(),
          sigName: String(sumVals[m][2] || '').trim(),
          sigDate: String(sumVals[m][3] || '').trim()
        };
      }
    }
  }

  // 5. User PINs & Registered Employee Directory
  var userPins = {};
  var employees = [];
  var empSeen = {};

  function addEmp_(nameStr) {
    var clean = String(nameStr || '').trim();
    if (!clean || clean.toLowerCase() === 'unassigned') return;
    var key = clean.toLowerCase();
    if (!empSeen[key]) {
      empSeen[key] = true;
      employees.push(clean);
    }
  }

  for (var di = 0; di < depots.length; di++) {
    addEmp_(depots[di].assignTo);
  }

  var pinsSheet = ss.getSheetByName(SHEET_NAMES.USER_PINS);
  if (pinsSheet && pinsSheet.getLastRow() > 1) {
    var pVals = pinsSheet.getRange(2, 1, pinsSheet.getLastRow() - 1, 3).getValues();
    for (var u = 0; u < pVals.length; u++) {
      var uKey = String(pVals[u][0] || '').trim();
      var uName = String(pVals[u][1] || '').trim();
      var uHash = String(pVals[u][2] || '').trim();
      if (uName) addEmp_(uName);
      if (uKey && uHash) userPins[uKey] = uHash;
    }
  }

  var adminPinHash = settingsMap.adminPinHash ? settingsMap.adminPinHash : null;

  return {
    state: {
      month: settingsMap.month || 'December',
      year: settingsMap.year || '2026',
      depots: depots,
      employees: employees,
      checks: checks,
      groupSignatures: groupSignatures,
      summary: summary
    },
    adminPinHash: adminPinHash,
    userPins: userPins
  };
}

// ============================================================================
// WRITE HANDLERS (Atomic & Conflict-Safe under ScriptLock)
// ============================================================================

function setSettingValue_(key, value) {
  var sheet = getSpreadsheet_().getSheetByName(SHEET_NAMES.SETTINGS);
  var lastRow = sheet.getLastRow();
  if (lastRow > 1) {
    var keys = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    for (var i = 0; i < keys.length; i++) {
      if (String(keys[i][0] || '').trim() === key) {
        sheet.getRange(i + 2, 2).setNumberFormat('@').setValue(String(value || ''));
        return;
      }
    }
  }
  sheet.appendRow([String(key), String(value || '')]);
  sheet.getRange(sheet.getLastRow(), 1, 1, 2).setNumberFormat('@');
}

function handleBatchUpdateChecks_(items) {
  if (!items || !items.length) return;
  var sheet = getSpreadsheet_().getSheetByName(SHEET_NAMES.DEPOTS);
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return;

  var data = sheet.getRange(2, 1, lastRow - 1, 6).getValues();
  var codeToRowIndex = {};
  for (var i = 0; i < data.length; i++) {
    codeToRowIndex[String(data[i][0] || '').trim()] = i;
  }

  var catColMap = { AG: 3, ONCO: 4, OPHTHA: 5 };
  var dirty = false;

  for (var j = 0; j < items.length; j++) {
    var item = items[j];
    var code = String(item.code || '').trim();
    var colIdx = catColMap[item.category];
    if (colIdx !== undefined && codeToRowIndex[code] !== undefined) {
      data[codeToRowIndex[code]][colIdx] = item.checked ? 'Yes' : 'No';
      dirty = true;
    }
  }

  if (dirty) {
    sheet.getRange(2, 4, data.length, 3).setValues(
      data.map(function (r) { return [r[3], r[4], r[5]]; })
    );
  }
}

function handleSaveGroupSignature_(p) {
  var safeKey = String(p.safeKey || '').trim();
  var assignTo = String(p.assignTo || '').trim();
  var name = String(p.name || '').trim();
  var date = String(p.date || '').trim();
  if (!safeKey) return;

  var sheet = getSpreadsheet_().getSheetByName(SHEET_NAMES.SIGNATURES);
  var lastRow = sheet.getLastRow();
  var existingRow = -1;

  if (lastRow > 1) {
    var keys = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    for (var i = 0; i < keys.length; i++) {
      if (String(keys[i][0] || '').trim() === safeKey) {
        existingRow = i + 2;
        break;
      }
    }
  }

  if (!name) {
    if (existingRow !== -1) sheet.deleteRow(existingRow);
    return;
  }

  if (existingRow !== -1) {
    sheet.getRange(existingRow, 1, 1, 4).setNumberFormat('@').setValues([[safeKey, assignTo, name, date]]);
  } else {
    sheet.appendRow([safeKey, assignTo, name, date]);
    sheet.getRange(sheet.getLastRow(), 1, 1, 4).setNumberFormat('@');
  }
}

function handleUpdatePeriod_(p) {
  if (p.month !== undefined) setSettingValue_('month', String(p.month).trim() || 'December');
  if (p.year !== undefined) setSettingValue_('year', String(p.year).trim() || '2026');
}

function findSummaryRow_(sheet, division) {
  var lastRow = sheet.getLastRow();
  if (lastRow > 1) {
    var vals = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    for (var i = 0; i < vals.length; i++) {
      if (String(vals[i][0] || '').trim() === division) return i + 2;
    }
  }
  sheet.appendRow([division, '', '', '']);
  return sheet.getLastRow();
}

function handleUpdateSummaryDoneBy_(p) {
  var division = String(p.division || '').trim();
  if (division !== 'Pharma' && division !== 'DNR') return;
  var sheet = getSpreadsheet_().getSheetByName(SHEET_NAMES.SUMMARY);
  var row = findSummaryRow_(sheet, division);
  sheet.getRange(row, 2).setNumberFormat('@').setValue(String(p.doneBy || '').trim());
}

function handleSaveDivisionSignature_(p) {
  var division = String(p.division || '').trim();
  if (division !== 'Pharma' && division !== 'DNR') return;
  var sigName = String(p.sigName || '').trim();
  var sigDate = sigName ? String(p.sigDate || '').trim() : '';
  var sheet = getSpreadsheet_().getSheetByName(SHEET_NAMES.SUMMARY);
  var row = findSummaryRow_(sheet, division);
  sheet.getRange(row, 3, 1, 2).setNumberFormat('@').setValues([[sigName, sigDate]]);
}

function handleResetMonth_() {
  var ss = getSpreadsheet_();

  // Clear all AG, ONCO, OPHTHA ticks in Depots
  var depotsSheet = ss.getSheetByName(SHEET_NAMES.DEPOTS);
  if (depotsSheet && depotsSheet.getLastRow() > 1) {
    var numDepots = depotsSheet.getLastRow() - 1;
    var emptyChecks = [];
    for (var i = 0; i < numDepots; i++) emptyChecks.push(['No', 'No', 'No']);
    depotsSheet.getRange(2, 4, numDepots, 3).setValues(emptyChecks);
  }

  // Clear all Signatures
  var sigSheet = ss.getSheetByName(SHEET_NAMES.SIGNATURES);
  if (sigSheet && sigSheet.getLastRow() > 1) {
    sigSheet.deleteRows(2, sigSheet.getLastRow() - 1);
  }

  // Clear Summary doneBy & signatures
  var sumSheet = ss.getSheetByName(SHEET_NAMES.SUMMARY);
  if (sumSheet) {
    var pRow = findSummaryRow_(sumSheet, 'Pharma');
    var dRow = findSummaryRow_(sumSheet, 'DNR');
    sumSheet.getRange(pRow, 2, 1, 3).setValues([['', '', '']]);
    sumSheet.getRange(dRow, 2, 1, 3).setValues([['', '', '']]);
  }
}

function handleAddDepot_(p) {
  var code = String(p.code || '').trim();
  var name = String(p.name || '').trim();
  var assignTo = String(p.assignTo || '').trim();
  if (!code || !name || !assignTo) return;

  var sheet = getSpreadsheet_().getSheetByName(SHEET_NAMES.DEPOTS);
  sheet.appendRow([code, name, assignTo, 'No', 'No', 'No']);
  sheet.getRange(sheet.getLastRow(), 1).setNumberFormat('@');
}

function handleUpdateDepot_(p) {
  var idx = Number(p.index);
  var sheet = getSpreadsheet_().getSheetByName(SHEET_NAMES.DEPOTS);
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return;

  var targetRow = -1;
  if (!isNaN(idx) && idx >= 0 && (idx + 2) <= lastRow) {
    var candidateCode = String(sheet.getRange(idx + 2, 1).getValue() || '').trim();
    if (!p.oldCode || candidateCode === String(p.oldCode).trim()) {
      targetRow = idx + 2;
    }
  }

  // Fallback search by oldCode if row indices shifted
  if (targetRow === -1 && p.oldCode) {
    var codes = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    for (var i = 0; i < codes.length; i++) {
      if (String(codes[i][0] || '').trim() === String(p.oldCode).trim()) {
        targetRow = i + 2;
        break;
      }
    }
  }

  if (targetRow === -1) return;
  sheet.getRange(targetRow, 1).setNumberFormat('@');
  sheet.getRange(targetRow, 1, 1, 3).setValues([[
    String(p.code || '').trim(),
    String(p.name || '').trim(),
    String(p.assignTo || '').trim()
  ]]);
}

function handleDeleteDepot_(p) {
  var idx = Number(p.index);
  var sheet = getSpreadsheet_().getSheetByName(SHEET_NAMES.DEPOTS);
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return;

  var targetRow = -1;
  if (!isNaN(idx) && idx >= 0 && (idx + 2) <= lastRow) {
    var candidateCode = String(sheet.getRange(idx + 2, 1).getValue() || '').trim();
    if (!p.code || candidateCode === String(p.code).trim()) {
      targetRow = idx + 2;
    }
  }

  if (targetRow === -1 && p.code) {
    var codes = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    for (var i = 0; i < codes.length; i++) {
      if (String(codes[i][0] || '').trim() === String(p.code).trim()) {
        targetRow = i + 2;
        break;
      }
    }
  }

  if (targetRow !== -1) sheet.deleteRow(targetRow);
}

function handleRestoreDefaultDepots_() {
  var sheet = getSpreadsheet_().getSheetByName(SHEET_NAMES.DEPOTS);
  var existingChecks = {};

  if (sheet.getLastRow() > 1) {
    var vals = sheet.getRange(2, 1, sheet.getLastRow() - 1, 6).getValues();
    for (var i = 0; i < vals.length; i++) {
      var c = String(vals[i][0] || '').trim();
      if (c) {
        existingChecks[c] = [
          parseBool_(vals[i][3]) ? 'Yes' : 'No',
          parseBool_(vals[i][4]) ? 'Yes' : 'No',
          parseBool_(vals[i][5]) ? 'Yes' : 'No'
        ];
      }
    }
    sheet.deleteRows(2, sheet.getLastRow() - 1);
  }

  var rows = DEFAULT_DEPOTS.map(function (d) {
    var chk = existingChecks[d.code] || ['No', 'No', 'No'];
    return [d.code, d.name, d.assignTo, chk[0], chk[1], chk[2]];
  });

  sheet.getRange(2, 1, rows.length, 6).setValues(rows);
  sheet.getRange(2, 1, rows.length, 1).setNumberFormat('@');
}

function handleSetAdminPin_(p) {
  var hash = String(p.hash || '').trim();
  if (!hash) return;
  setSettingValue_('adminPinHash', hash);
}

function handleSetUserPin_(p) {
  var safeKey = String(p.safeKey || '').trim();
  var assignTo = String(p.assignTo || '').trim();
  var hash = String(p.hash || '').trim();
  if (!safeKey || !hash) return;

  var sheet = getSpreadsheet_().getSheetByName(SHEET_NAMES.USER_PINS);
  var lastRow = sheet.getLastRow();
  if (lastRow > 1) {
    var keys = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    for (var i = 0; i < keys.length; i++) {
      if (String(keys[i][0] || '').trim() === safeKey) {
        sheet.getRange(i + 2, 1, 1, 3).setNumberFormat('@').setValues([[safeKey, assignTo, hash]]);
        return;
      }
    }
  }
  sheet.appendRow([safeKey, assignTo, hash]);
  sheet.getRange(sheet.getLastRow(), 1, 1, 3).setNumberFormat('@');
}

function toSafeKey_(str) {
  return String(str || 'Unassigned')
    .trim()
    .replace(/[.#$\[\]\/]/g, '_')
    .replace(/\s+/g, '_');
}

function handleRevokeUserPin_(p) {
  var safeKey = String(p.safeKey || '').trim();
  if (!safeKey) return;

  var sheet = getSpreadsheet_().getSheetByName(SHEET_NAMES.USER_PINS);
  var lastRow = sheet.getLastRow();
  if (lastRow > 1) {
    var keys = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    for (var i = 0; i < keys.length; i++) {
      if (String(keys[i][0] || '').trim() === safeKey) {
        // Clear PIN Hash only so employee remains registered in directory
        sheet.getRange(i + 2, 3).setNumberFormat('@').setValue('');
        return;
      }
    }
  }
}

function handleAddEmployee_(p) {
  var name = String(p.name || '').trim();
  if (!name || name.toLowerCase() === 'unassigned') return;
  var safeKey = String(p.safeKey || toSafeKey_(name)).trim();
  var pinHash = String(p.pinHash || '').trim();

  var sheet = getSpreadsheet_().getSheetByName(SHEET_NAMES.USER_PINS);
  var lastRow = sheet.getLastRow();
  if (lastRow > 1) {
    var vals = sheet.getRange(2, 1, lastRow - 1, 3).getValues();
    for (var i = 0; i < vals.length; i++) {
      var k = String(vals[i][0] || '').trim();
      var n = String(vals[i][1] || '').trim();
      if (k === safeKey || n.toLowerCase() === name.toLowerCase()) {
        sheet.getRange(i + 2, 1, 1, 3).setNumberFormat('@').setValues([[
          safeKey,
          name,
          pinHash || String(vals[i][2] || '').trim()
        ]]);
        return;
      }
    }
  }
  sheet.appendRow([safeKey, name, pinHash]);
  sheet.getRange(sheet.getLastRow(), 1, 1, 3).setNumberFormat('@');
}

function handleRenameEmployee_(p) {
  var oldName = String(p.oldName || '').trim();
  var newName = String(p.newName || '').trim();
  if (!oldName || !newName || oldName === newName) return;

  var oldSafeKey = String(p.oldSafeKey || toSafeKey_(oldName)).trim();
  var newSafeKey = String(p.newSafeKey || toSafeKey_(newName)).trim();
  var ss = getSpreadsheet_();

  // 1. Update Assign To across all matching Depots
  var depotsSheet = ss.getSheetByName(SHEET_NAMES.DEPOTS);
  if (depotsSheet && depotsSheet.getLastRow() > 1) {
    var dRange = depotsSheet.getRange(2, 3, depotsSheet.getLastRow() - 1, 1);
    var dVals = dRange.getValues();
    var changed = false;
    for (var i = 0; i < dVals.length; i++) {
      if (String(dVals[i][0] || '').trim() === oldName) {
        dVals[i][0] = newName;
        changed = true;
      }
    }
    if (changed) dRange.setValues(dVals);
  }

  // 2. Update Signatures tab key & assignee name
  var sigSheet = ss.getSheetByName(SHEET_NAMES.SIGNATURES);
  if (sigSheet && sigSheet.getLastRow() > 1) {
    var sVals = sigSheet.getRange(2, 1, sigSheet.getLastRow() - 1, 4).getValues();
    for (var s = 0; s < sVals.length; s++) {
      var sKey = String(sVals[s][0] || '').trim();
      if (sKey === oldSafeKey) {
        var curSigner = String(sVals[s][2] || '').trim();
        var updatedSigner = (curSigner === oldName) ? newName : curSigner;
        sigSheet.getRange(s + 2, 1, 1, 4).setNumberFormat('@').setValues([[
          newSafeKey,
          newName,
          updatedSigner,
          String(sVals[s][3] || '').trim()
        ]]);
        break;
      }
    }
  }

  // 3. Update UserPins tab (preserve existing PIN hash)
  var pinsSheet = ss.getSheetByName(SHEET_NAMES.USER_PINS);
  if (pinsSheet) {
    var foundRow = -1;
    var existingHash = '';
    if (pinsSheet.getLastRow() > 1) {
      var pVals = pinsSheet.getRange(2, 1, pinsSheet.getLastRow() - 1, 3).getValues();
      for (var u = 0; u < pVals.length; u++) {
        var uKey = String(pVals[u][0] || '').trim();
        var uName = String(pVals[u][1] || '').trim();
        if (uKey === oldSafeKey || uName === oldName) {
          foundRow = u + 2;
          existingHash = String(pVals[u][2] || '').trim();
          break;
        }
      }
    }
    if (foundRow !== -1) {
      pinsSheet.getRange(foundRow, 1, 1, 3).setNumberFormat('@').setValues([[newSafeKey, newName, existingHash]]);
    } else {
      pinsSheet.appendRow([newSafeKey, newName, '']);
      pinsSheet.getRange(pinsSheet.getLastRow(), 1, 1, 3).setNumberFormat('@');
    }
  }
}

function handleDeleteEmployee_(p) {
  var name = String(p.name || '').trim();
  if (!name) return;
  var safeKey = String(p.safeKey || toSafeKey_(name)).trim();
  var newRepName = String(p.newReplacementName || '').trim();
  var reassignTo = String(p.reassignTo || '').trim();
  var targetAssignee = newRepName || reassignTo || 'Unassigned';

  var ss = getSpreadsheet_();

  // 1. Register new replacement employee if provided
  if (newRepName && newRepName.toLowerCase() !== 'unassigned') {
    handleAddEmployee_({
      name: newRepName,
      safeKey: String(p.newReplacementSafeKey || toSafeKey_(newRepName)).trim(),
      pinHash: String(p.newReplacementPinHash || '').trim()
    });
  }

  // 2. Reassign or unassign all depots belonging to the removed employee
  var depotsSheet = ss.getSheetByName(SHEET_NAMES.DEPOTS);
  if (depotsSheet && depotsSheet.getLastRow() > 1) {
    var dRange = depotsSheet.getRange(2, 3, depotsSheet.getLastRow() - 1, 1);
    var dVals = dRange.getValues();
    var changed = false;
    for (var i = 0; i < dVals.length; i++) {
      if (String(dVals[i][0] || '').trim() === name) {
        dVals[i][0] = targetAssignee;
        changed = true;
      }
    }
    if (changed) dRange.setValues(dVals);
  }

  // 3. Remove departing employee's signature
  var sigSheet = ss.getSheetByName(SHEET_NAMES.SIGNATURES);
  if (sigSheet && sigSheet.getLastRow() > 1) {
    var sVals = sigSheet.getRange(2, 1, sigSheet.getLastRow() - 1, 1).getValues();
    for (var s = sVals.length - 1; s >= 0; s--) {
      if (String(sVals[s][0] || '').trim() === safeKey) {
        sigSheet.deleteRow(s + 2);
      }
    }
  }

  // 4. Remove departing employee from UserPins (immediately revokes login access)
  var pinsSheet = ss.getSheetByName(SHEET_NAMES.USER_PINS);
  if (pinsSheet && pinsSheet.getLastRow() > 1) {
    var pVals = pinsSheet.getRange(2, 1, pinsSheet.getLastRow() - 1, 2).getValues();
    for (var u = pVals.length - 1; u >= 0; u--) {
      var uKey = String(pVals[u][0] || '').trim();
      var uName = String(pVals[u][1] || '').trim();
      if (uKey === safeKey || uName === name) {
        pinsSheet.deleteRow(u + 2);
      }
    }
  }
}

// ============================================================================
// UTILITY
// ============================================================================

function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
