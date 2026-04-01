/**
 * MOP Generator — bound to a Google Spreadsheet.
 * Deploy: Deploy > New deployment > Web app. Execute as: Me / User accessing per your needs.
 * First-time: open the Spreadsheet, Extensions > Apps Script, paste these files, deploy.
 */
var LOGS_SHEET_NAME = 'Logs';
var LOG_HEADERS = ['Timestamp', 'UserEmail', 'Action', 'LoopType', 'Configuration', 'Mode', 'Details'];
var RESERVED_SHEETS = ['Logs', 'Settings', 'Users', 'Templates'];

var TEMPLATE_CONTROLLER_HEADER = 'ControllerTemplate';
var TEMPLATE_ETHERNET_HEADER = 'EthernetTemplate';

/**
 Example for default text
 */
var DEFAULT_CONTROLLER_MOP_TEMPLATE =
  '====================\n' +
  'SECTION: TRAIL / STATIONS\n' +
  '====================\n' +
  'description TO: _cpos-/({{input-trail-name}} - )\n' +
  'Trail Name     : {{input-trail-name}}\n' +
  'FIO Number     : {{input-fio-number}}\n' +
  'Station A (AN) : {{input-station-a}}\n' +
  'Station B (BN) : {{input-station-b}}\n' +
  '\n' +
  '====================\n' +
  'SECTION: PSEUDOWIRE IDs\n' +
  '====================\n' +
  'Main PW ID1        : {{input-main-pw-id1}}\n' +
  'Main PW ID2        : {{input-main-pw-id2}}\n' +
  'Protection PW ID1  : {{input-prot-pw-id1}}\n' +
  'Protection PW ID2  : {{input-prot-pw-id2}}\n' +
  '\n' +
  '====================\n' +
  'SECTION: VERIFICATION (DUAL HOMING)\n' +
  '====================\n' +
  '! Follow main and protection paths per dual-homing design.\n' +
  '! Verify endpoints {{input-station-a}} <-> {{input-station-b}} before change window.\n' +
  '\n' +
  '====================\n' +
  'END OF MOP (controller template — extend as needed)\n' +
  '====================\n';

var DEFAULT_ETHERNET_MOP_TEMPLATE =
  '====================\n' +
  'SECTION: TRAIL / STATIONS\n' +
  '====================\n' +
  'Trail Name     : {{input-trail-name}}\n' +
  'FIO Number     : {{input-fio-number}}\n' +
  'Station A (AN) : {{input-station-a}}\n' +
  'Station B (BN) : {{input-station-b}}\n' +
  '\n' +
  '====================\n' +
  'SECTION: PSEUDOWIRE IDs\n' +
  '====================\n' +
  'Main PW ID1        : {{input-main-pw-id1}}\n' +
  'Main PW ID2        : {{input-main-pw-id2}}\n' +
  'Protection PW ID1  : {{input-prot-pw-id1}}\n' +
  'Protection PW ID2  : {{input-prot-pw-id2}}\n' +
  '\n' +
  '====================\n' +
  'SECTION: ETHERNET-SPEC VERIFICATION (DUAL HOMING)\n' +
  '====================\n' +
  '! Confirm dual-homing behavior and traffic impact window.\n' +
  '! Verify endpoints {{input-station-a}} <-> {{input-station-b}} before cutover.\n' +
  '! Monitor service continuity during and after switchover.\n' +
  '\n' +
  '====================\n' +
  'END OF MOP (ethernet template — extend as needed)\n' +
  '====================\n'; 
/**
 Example for default text
 */

/**
 * Serves the web app UI.
 */
function doGet() {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('MOP Generator')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * Includes HTML partials (Styles, JavaScript).
 */
function include(name) {
  return HtmlService.createHtmlOutputFromFile(name).getContent();
}

/**
 * Returns the default MOP template (placeholders {{input-id}}).
 */
function getMopTemplate(loopType, configuration) {
  loopType = loopType || '';
  configuration = configuration || 'controller';

  // Prefer templates stored in the selected loop-type tab.
  if (loopType && sheetExists_(loopType)) {
    var tpl = getTemplatesFromLoopTab_(loopType);
    if (configuration === 'ethernet' && tpl.ethernet) return tpl.ethernet;
    if (configuration === 'controller' && tpl.controller) return tpl.controller;
  }

  // Fallback to built-in defaults (until you import/enter templates).
  if (configuration === 'ethernet') return DEFAULT_ETHERNET_MOP_TEMPLATE;
  return DEFAULT_CONTROLLER_MOP_TEMPLATE;
}

/**
 * Returns available loop-type sheet tab names for the dropdown.
 * Loop type = spreadsheet tab name (excluding reserved tabs).
 */
function getLoopTypes() {
  var ss = getSpreadsheet_();
  var sheets = ss.getSheets();
  var out = [];
  for (var i = 0; i < sheets.length; i++) {
    var name = sheets[i].getName();
    if (RESERVED_SHEETS.indexOf(name) !== -1) continue;
    out.push(name);
  }
  out.sort();
  return out;
}

/**
 * Builds the final MOP from form values. Keys must match input element ids.
 */
function generateMop(formValues) {
  var template = getMopTemplate(formValues._loopType, formValues._configuration);
  var result = template;
  var keys = Object.keys(formValues || {});
  for (var i = 0; i < keys.length; i++) {
    var key = keys[i];
    if (key.indexOf('_') === 0) {
      continue;
    }
    var val = formValues[key] == null ? '' : String(formValues[key]);
    result = result.split('{{' + key + '}}').join(val);
  }
  return result;
}

/**
 * Persists an activity row to the Logs sheet.
 */
function logActivity(action, meta) {
  meta = meta || {};
  var ss = getSpreadsheet_();
  var sheet = ensureLogsSheet_(ss);
  var tz = Session.getScriptTimeZone() || 'UTC';
  var ts = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss z');
  var email = '';
  try {
    email = Session.getActiveUser().getEmail() || '';
  } catch (e) {
    email = '';
  }
  var details = '';
  try {
    details = typeof meta.details === 'string' ? meta.details : JSON.stringify(meta.details || {});
  } catch (e2) {
    details = String(meta.details || '');
  }
  sheet.appendRow([
    ts,
    email,
    action,
    meta.loopType || '',
    meta.configuration || '',
    meta.mode || '',
    details
  ]);
  return { ok: true };
}

/**
 * Save + generate: logs SAVE, returns filled MOP text.
 */
function saveAndGenerateMop(formValues) {
  var mop = generateMop(formValues);
  logActivity('SAVE_GENERATE', {
    loopType: formValues._loopType,
    configuration: formValues._configuration,
    mode: formValues._mode,
    details: { trail: formValues['input-trail-name'] || '' }
  });
  return { mop: mop };
}

/**
 * Optional: log when user copies MOP from UI.
 */
function logCopy(formValues) {
  logActivity('COPY', {
    loopType: formValues._loopType,
    configuration: formValues._configuration,
    mode: formValues._mode,
    details: { trail: formValues['input-trail-name'] || '' }
  });
  return { ok: true };
}

/**
 * Returns recent log rows for the Logs modal (newest first).
 */
function getRecentLogs(limit) {
  limit = limit || 50;
  if (limit > 100) {
    limit = 100;
  }
  var ss = getSpreadsheet_();
  var sheet = ss.getSheetByName(LOGS_SHEET_NAME);
  if (!sheet) {
    return { headers: LOG_HEADERS, rows: [] };
  }
  var last = sheet.getLastRow();
  if (last < 2) {
    return { headers: LOG_HEADERS, rows: [] };
  }
  var start = Math.max(2, last - limit + 1);
  var numRows = last - start + 1;
  var range = sheet.getRange(start, 1, last, LOG_HEADERS.length);
  var values = range.getValues();
  return { headers: LOG_HEADERS, rows: values.reverse() };
}

function getSpreadsheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) {
    throw new Error('No active spreadsheet. Open this script from: Extensions > Apps Script on your MOP database Sheet.');
  }
  return ss;
}

function ensureLogsSheet_(ss) {
  var sheet = ss.getSheetByName(LOGS_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(LOGS_SHEET_NAME);
  }
  if (sheet.getLastRow() < 1) {
    sheet.appendRow(LOG_HEADERS);
  } else {
    var first = sheet.getRange(1, 1, 1, LOG_HEADERS.length).getValues()[0];
    var needsHeader = false;
    for (var c = 0; c < LOG_HEADERS.length; c++) {
      if (String(first[c] || '').trim() !== LOG_HEADERS[c]) {
        needsHeader = true;
        break;
      }
    }
    if (needsHeader) {
      sheet.insertRowBefore(1);
      sheet.getRange(1, 1, 1, LOG_HEADERS.length).setValues([LOG_HEADERS]);
    }
  }
  return sheet;
}

/**
 * Reads controller/ethernet template texts from a loop-type tab (bound spreadsheet).
 */
function getTemplatesFromLoopTab_(loopTypeName) {
  var ss = getSpreadsheet_();
  var sheet = ss.getSheetByName(loopTypeName);
  if (!sheet) return { controller: '', ethernet: '' };
  return getTemplatesFromLoopTabBySheet_(sheet);
}

function getTemplatesFromLoopTabBySheet_(sheet) {
  // Read a reasonable portion (template strings should be near the top).
  var values = sheet.getRange(1, 1, 50, 10).getValues();

  var headerRowIndex = -1;
  var controllerCol = -1;
  var ethernetCol = -1;

  for (var r = 0; r < values.length; r++) {
    controllerCol = -1;
    ethernetCol = -1;
    for (var c = 0; c < values[r].length; c++) {
      var cell = String(values[r][c] || '').trim();
      if (cell === TEMPLATE_CONTROLLER_HEADER) controllerCol = c;
      if (cell === TEMPLATE_ETHERNET_HEADER) ethernetCol = c;
    }
    if (controllerCol !== -1 && ethernetCol !== -1) {
      headerRowIndex = r;
      break;
    }
  }

  if (headerRowIndex === -1 || controllerCol === -1 || ethernetCol === -1) {
    return { controller: '', ethernet: '' };
  }

  // Take first non-empty row after header.
  for (var rr = headerRowIndex + 1; rr < values.length; rr++) {
    var controllerText = values[rr][controllerCol];
    var ethernetText = values[rr][ethernetCol];
    var hasAny =
      (controllerText != null && String(controllerText).trim() !== '') ||
      (ethernetText != null && String(ethernetText).trim() !== '');

    if (hasAny) {
      return {
        controller: controllerText == null ? '' : String(controllerText),
        ethernet: ethernetText == null ? '' : String(ethernetText)
      };
    }
  }

  return { controller: '', ethernet: '' };
}

function sheetExists_(sheetName) {
  var ss = getSpreadsheet_();
  return !!ss.getSheetByName(sheetName);
}

/**
 * Imports loop-type templates from an uploaded XLSX.
 *
 * Expected format inside each loop-type tab of the uploaded spreadsheet:
 * - A header row contains `ControllerTemplate` and `EthernetTemplate`
 * - The next row contains the default text for each
 *
 * After import, this app writes a normalized structure into the bound spreadsheet:
 * Row 1: ControllerTemplate (col A), EthernetTemplate (col B)
 * Row 2: controller text (col A), ethernet text (col B)
 */
function importLoopTemplatesFromUpload(base64Xlsx, fileName, mimeType) {
  if (!base64Xlsx) {
    throw new Error('No file data received.');
  }

  var boundSs = getSpreadsheet_();

  // Decode uploaded XLSX.
  var bin = Utilities.base64Decode(base64Xlsx);
  var actualMime =
    mimeType || 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
  var blob = Utilities.newBlob(bin, actualMime, fileName || 'loop-templates.xlsx');

  // Convert to Google Sheets via Drive advanced service.
  if (typeof Drive === 'undefined' || !Drive.Files || !Drive.Files.create) {
    throw new Error(
      'Drive advanced service is not enabled. In Apps Script, enable Advanced Google Services > Drive API, then re-deploy.'
    );
  }

  var baseName = fileName ? String(fileName).replace(/\.xlsx$/i, '') : 'ImportedLoopTemplates';
  var resource = {
    name: baseName + '_converted',
    mimeType: MimeType.GOOGLE_SHEETS
  };

  var converted = Drive.Files.create(resource, blob);
  var importedSsId = converted && (converted.id || (converted.getId && converted.getId()));
  if (!importedSsId) {
    throw new Error('Failed to import and convert the uploaded spreadsheet.');
  }

  var importedSs = SpreadsheetApp.openById(importedSsId);
  var importedSheets = importedSs.getSheets();

  var updated = 0;
  for (var i = 0; i < importedSheets.length; i++) {
    var loopTypeName = importedSheets[i].getName();
    if (!loopTypeName) continue;
    if (RESERVED_SHEETS.indexOf(loopTypeName) !== -1) continue;

    var tpl = getTemplatesFromLoopTabBySheet_(importedSheets[i]);
    if (!tpl.controller && !tpl.ethernet) continue;

    // Normalize into bound spreadsheet tab.
    var targetSheet = sheetExists_(loopTypeName)
      ? boundSs.getSheetByName(loopTypeName)
      : boundSs.insertSheet(loopTypeName);

    targetSheet.clearContents();
    targetSheet.getRange(1, 1, 1, 2).setValues([[TEMPLATE_CONTROLLER_HEADER, TEMPLATE_ETHERNET_HEADER]]);
    targetSheet.getRange(2, 1, 1, 2).setValues([[tpl.controller || '', tpl.ethernet || '']]);
    updated++;
  }

  logActivity('IMPORT_TEMPLATES', {
    loopType: '',
    configuration: '',
    mode: 'upload',
    details: { updatedSheets: updated }
  });

  return { ok: true, updatedSheets: updated };
}
