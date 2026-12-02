/**
 * Reads the control workbook, validates owner-reviewed expectations, and writes
 * aggregate review/status tables. Source workbooks are never modified here.
 */
var DIMSControl = (function () {
  'use strict';
  var MARKER = 'DATA INTEGRITY MONITORING SYSTEM CONTROL v3', HEADER_ROW = 4, DATA_ROW = 5;
  var MARKERS = [MARKER];
  var CONTROL_KEY = 'dims.v4.control', MAX_CONTROL_ROWS = 10000, HISTORY_LIMIT = 1000;
  var HEADERS = {
    'DIMS Settings': ['Setting', 'Value', 'Guidance'],
    'DIMS Assets': ['Enabled', 'Asset ID', 'Spreadsheet ID', 'Data tab', 'Header row', 'First data row', 'Owner email', 'Alert recipients', 'Max rows', 'Max columns', 'Max cells', 'Successful refresh cell', 'Max refresh age hours', 'Refresh timestamp format'],
    'DIMS Review': ['Asset ID', 'Revision', 'Column', 'Header', 'Observed types', 'Blank %', 'Error count', 'Formula %', 'Confidence', 'Suggested type', 'Approved types', 'Allow blank', 'Unique', 'Permitted markers', 'Approve'],
    'DIMS Status': ['Asset ID', 'Checked at', 'Status', 'Complete', 'Rows', 'Columns', 'Issue codes', 'Last success', 'Message'],
    'DIMS History': ['Time', 'Asset ID', 'Status', 'Issue codes', 'Rows', 'Columns', 'Revision'],
    'DIMS Store': ['Key', 'Revision', 'Part', 'Parts', 'Payload']
  };
  var TYPES = ['any', 'text', 'email', 'url', 'dateText', 'numericText', 'integer', 'number', 'boolean', 'date'];
  var SETTINGS = ['emailEnabled', 'defaultRecipients', 'pollMinutes', 'remindHours', 'confirmScans', 'editTriggersEnabled'];

  function fail(code, hint) {
    code = /^DIMS_/.test(code) ? code : 'DIMS_' + code;
    var e = new Error('Data Integrity Monitoring System setup: ' + code + (hint ? '. ' + hint : ''));
    e.dimsCode = code; throw e;
  }
  function empty(value) { return value === '' || value === null || value === undefined || (typeof value === 'string' && value.trim() === ''); }
  function str(value) { return empty(value) ? '' : String(value).trim(); }
  function safe(value) {
    if (value === undefined || value === null) return '';
    return typeof value === 'string' && /^[=+@-]/.test(value) ? "'" + value : value;
  }
  function sameText(value, expected) { return value === expected || (/^[=+@-]/.test(expected) && value === "'" + expected); }
  function bool(value, fallback) {
    if (empty(value) && fallback !== undefined) return fallback;
    if (value === true || value === 'TRUE') return true;
    if (value === false || value === 'FALSE') return false;
    fail('BOOLEAN_REQUIRED');
  }
  function num(value, fallback, min, max, whole) {
    if (empty(value)) value = fallback;
    if (typeof value !== 'number' && (typeof value !== 'string' || !/^\d+(?:\.\d+)?$/.test(value.trim()))) fail('NUMBER_REQUIRED');
    var n = Number(value);
    if (!Number.isFinite(n) || n < min || n > max || (whole && !Number.isInteger(n))) fail('NUMBER_OUT_OF_RANGE');
    return n;
  }
  function address(value) {
    var s = str(value);
    if (s.length > 254 || !/^[A-Za-z0-9.!#$%&'*+\/=?^_`{|}~-]+@[A-Za-z0-9](?:[A-Za-z0-9.-]*[A-Za-z0-9])?\.[A-Za-z]{2,}$/.test(s) || /\s/.test(s)) fail('EMAIL_REQUIRED');
    return s;
  }
  function addresses(value) {
    if (empty(value)) return [];
    var result = str(value).split(/[,;\n]/).map(address);
    if (result.length > 25) fail('TOO_MANY_RECIPIENTS');
    return result.filter(function (s, i) { return result.indexOf(s) === i; });
  }
  function spreadsheetId(value) {
    var s = str(value), match = s.match(/^https:\/\/docs\.google\.com\/spreadsheets\/d\/([A-Za-z0-9_-]+)(?:\/|$)/);
    if (match) s = match[1];
    if (!/^[A-Za-z0-9_-]{20,200}$/.test(s) || /CHANGE_ME|REPLACE|EXAMPLE_ID/.test(s)) fail('SPREADSHEET_ID_REQUIRED');
    return s;
  }
  /** Resolve the initialized control workbook and reject accidental redirection to another asset. */
  function controlId() {
    var properties = PropertiesService.getScriptProperties();
    var stored = properties.getProperty(CONTROL_KEY);
    function checkedTarget(value) {
      var resolved = spreadsheetId(value);
      if (stored && spreadsheetId(stored) !== resolved) fail('DIMS_CONTROL_WORKBOOK_CHANGE_REQUIRES_NEW_PROJECT', 'Reuse the initialized control workbook or create a new monitoring project; changing an ID does not migrate approved baselines.');
      return resolved;
    }
    var explicit = properties.getProperty('DIMS_CONTROL_SPREADSHEET_ID');
    if (explicit !== null && explicit !== undefined) {
      var validated;
      try { validated = spreadsheetId(explicit); }
      catch (e) { fail('DIMS_CONTROL_ID_INVALID', 'In Project Settings > Script Properties, enter a native control spreadsheet ID or URL for DIMS_CONTROL_SPREADSHEET_ID.'); }
      return checkedTarget(validated);
    }
    var configured = typeof DIMS_BOOTSTRAP !== 'undefined' && DIMS_BOOTSTRAP && DIMS_BOOTSTRAP.controlSpreadsheetId;
    if (!empty(configured) && configured !== 'CHANGE_ME') return checkedTarget(configured);
    if (stored) return spreadsheetId(stored);
    var active = SpreadsheetApp.getActiveSpreadsheet();
    if (active) return spreadsheetId(active.getId());
    fail('DIMS_CONTROL_ID_REQUIRED', 'This project has no active spreadsheet. Set DIMS_CONTROL_SPREADSHEET_ID in Project Settings > Script Properties to the CONTROL spreadsheet ID or URL, then run DIMSSetup.');
  }
  function book() {
    try { return SpreadsheetApp.openById(controlId()); }
    catch (e) { fail(e.dimsCode || 'CONTROL_WORKBOOK_UNAVAILABLE'); }
  }
  function extend(sheet, rows, cols) {
    if (rows > MAX_CONTROL_ROWS + DATA_ROW) fail('CONTROL_ROW_LIMIT');
    if (sheet.getMaxRows() < rows) sheet.insertRowsAfter(sheet.getMaxRows(), rows - sheet.getMaxRows());
    if (sheet.getMaxColumns() < cols) sheet.insertColumnsAfter(sheet.getMaxColumns(), cols - sheet.getMaxColumns());
  }
  function owned(name, workbook, allowMissing) {
    var logical = String(name).replace(/^DIMS[ _]/, '');
    var canonical = 'DIMS ' + logical, headings = HEADERS[canonical];
    if (!headings) fail('INVALID_CONTROL_TABLE', 'Use Settings, Assets, Review, Status, History or Store.');
    var names = ['DIMS ' + logical, 'DIMS_' + logical];
    var source = workbook || book();
    var found = names.map(function (tab) { return { name: tab, sheet: source.getSheetByName(tab) }; }).filter(function (entry) { return entry.sheet; });
    if (found.length > 1) fail('CONTROL_TAB_AMBIGUOUS', 'Multiple ' + logical + ' tabs: ' + found.map(function (entry) { return entry.name; }).join(', ') + '. Keep one intended control table; no tables were selected automatically.');
    if (!found.length) {
      if (allowMissing) return null;
      fail('CONTROL_TAB_MISSING', 'Missing ' + logical + ' control tab. Accepted names: ' + names.join(', ') + '. Check the configured CONTROL workbook.');
    }
    var sheet = found[0].sheet;
    if (sheet.getRange('A1').getValue() !== MARKER) fail('CONTROL_MARKER_MISMATCH', found[0].name + ' cell A1 must contain exactly ' + MARKER + '. Run setup to migrate a recognized earlier control workbook.');
    var actual = sheet.getRange(HEADER_ROW, 1, 1, headings.length).getValues()[0];
    if (actual.some(function (v, i) { return v !== headings[i]; })) fail('CONTROL_HEADINGS_CHANGED', found[0].name + ' headings on row ' + HEADER_ROW + ' do not match the control layout.');
    return sheet;
  }
  function rows(sheet, width, rejectFormulas) {
    var count = Math.max(0, sheet.getLastRow() - DATA_ROW + 1);
    if (count > MAX_CONTROL_ROWS) fail('CONTROL_ROW_LIMIT');
    if (!count) return [];
    var range = sheet.getRange(DATA_ROW, 1, count, width);
    if (rejectFormulas && range.getFormulas().some(function (row) { return row.some(Boolean); })) fail('CONTROL_FORMULA_NOT_ALLOWED');
    return range.getValues().filter(function (row) { return row.some(function (v) { return !empty(v); }); });
  }
  function writeRows(sheet, values, width) {
    extend(sheet, DATA_ROW + Math.max(1, values.length), width);
    var previous = Math.max(0, sheet.getLastRow() - DATA_ROW + 1);
    if (previous) sheet.getRange(DATA_ROW, 1, previous, width).clearContent();
    if (!values.length) return;
    var range = sheet.getRange(DATA_ROW, 1, values.length, width);
    range.setNumberFormat('@');
    range.setValues(values.map(function (row) { return row.map(safe); }));
  }
  function format(sheet, name) {
    var headings = HEADERS[name];
    extend(sheet, 100, headings.length);
    sheet.getRange('A1').setValue(MARKER);
    sheet.getRange('A2').setValue({
      'DIMS Settings': 'Start with email disabled. Discover columns, review intended types, approve baselines, then enable the schedule.',
      'DIMS Assets': 'Add each dataset on a new disabled row. Select its row, then use DIMS to discover, review, approve and activate it. Existing enabled assets keep running.',
      'DIMS Review': 'Owner review: edit Approved types, Allow blank, Unique and Permitted markers; check Approve for every column. Use | between entries. Email suffix policy example: emailSuffix:[Inactive]. Discovery replaces this asset\'s draft review.',
      'DIMS Status': 'Latest recorded scan per asset. A timestamped result is not proof the schedule is currently running. Show status also checks schedule health.',
      'DIMS History': 'Most recent 1,000 aggregate monitoring events. No source row samples are stored.',
      'DIMS Store': 'Internal versioned aggregate profiles and approved contracts. Do not edit these rows.'
    }[name]);
    sheet.getRange(HEADER_ROW, 1, 1, headings.length).setValues([headings]).setBackground('#173b35').setFontColor('#ffffff').setFontWeight('bold');
    sheet.getRange(DATA_ROW, 1, sheet.getMaxRows() - DATA_ROW + 1, headings.length).setNumberFormat('@');
    sheet.setFrozenRows(HEADER_ROW);
    sheet.setColumnWidths(1, headings.length, 145);
    sheet.setColumnWidth(1, 180);
    if (name === 'DIMS Review') {
      sheet.setColumnWidth(4, 230); sheet.setColumnWidth(5, 300); sheet.setColumnWidth(14, 220);
    }
  }
  /** Create missing control tables after validating every existing reserved table. */
  function create(id) {
    var resolved = id ? spreadsheetId(id) : controlId(), workbook;
    var existingId = PropertiesService.getScriptProperties().getProperty(CONTROL_KEY);
    if (existingId && spreadsheetId(existingId) !== resolved) fail('DIMS_CONTROL_WORKBOOK_CHANGE_REQUIRES_NEW_PROJECT', 'This project is already initialized for another control workbook. Reuse that workbook or create a new monitoring project. Changing an ID does not migrate approved baselines.');
    try { workbook = SpreadsheetApp.openById(resolved); } catch (e) { fail('CONTROL_WORKBOOK_UNAVAILABLE'); }
    var existing = Object.create(null);
    // Validate every existing alias before creating anything. Reuse owner data.
    Object.keys(HEADERS).forEach(function (name) { existing[name] = owned(name, workbook, true); });
    if (!existing['DIMS Store'] && Object.keys(PropertiesService.getScriptProperties().getProperties()).some(function (key) {
      return key.indexOf('dims.v4.pointer.') === 0;
    })) fail('CONTROL_STORE_MISSING', 'Restore the existing DIMS Store containing the approved snapshots before running setup.');
    var created = [];
    Object.keys(HEADERS).forEach(function (name) {
      if (existing[name]) return;
      var sheet = workbook.insertSheet(name); format(sheet, name); created.push(name);
      if (name === 'DIMS Settings') {
        writeRows(sheet, [
          ['emailEnabled', false, 'Set TRUE after discovery and baseline approval. Setup and discovery never send mail.'],
          ['defaultRecipients', '', 'Comma-separated developer addresses; an asset can override these.'],
          ['pollMinutes', 60, 'Full scans run even without edits. Minimum 5; benchmark before tightening.'],
          ['remindHours', 24, 'Hours before another reminder for the same unresolved incident.'],
          ['confirmScans', 2, 'Consecutive scans requiring attention before an alert. A healthy scan resets confirmation.'],
          ['editTriggersEnabled', true, 'TRUE adds one edit trigger per source spreadsheet; requires editor access. FALSE keeps scheduled polling only.']
        ], HEADERS[name].length);
        sheet.getRange(DATA_ROW, 2, 1, 1).insertCheckboxes().setValue(false);
        sheet.getRange(DATA_ROW + 5, 2, 1, 1).insertCheckboxes().setValue(true);
        sheet.setColumnWidth(3, 650);
      }
      if (name === 'DIMS Assets') {
        writeRows(sheet, [[false, 'contracts', '', 'CHANGE_ME', 1, 2, '', '', 100000, 300, 1500000, '', '', '']], HEADERS[name].length);
        sheet.getRange(DATA_ROW, 1, 96, 1).insertCheckboxes();
        sheet.setColumnWidth(3, 300); sheet.setColumnWidth(4, 250);
      }
    });
    PropertiesService.getScriptProperties().setProperty(CONTROL_KEY, resolved);
    return { createdTabs: created, controlSpreadsheetId: resolved };
  }
  /** Strictly parse operational settings; misspelled keys must not silently fall back to defaults. */
  function settings() {
    var source = rows(owned('DIMS Settings'), HEADERS['DIMS Settings'].length, true), values = Object.create(null);
    source.forEach(function (row) {
      var key = str(row[0]);
      if (SETTINGS.indexOf(key) < 0 || Object.prototype.hasOwnProperty.call(values, key)) fail('SETTINGS_KEYS_CHANGED');
      values[key] = row[1];
    });
    if (SETTINGS.some(function (key) { return !Object.prototype.hasOwnProperty.call(values, key); })) fail('SETTINGS_KEYS_CHANGED');
    return {
      emailEnabled: bool(values.emailEnabled), defaultRecipients: addresses(values.defaultRecipients),
      pollMinutes: num(values.pollMinutes, 60, 5, 1440, true),
      remindHours: num(values.remindHours, 24, 1, 720, false),
      confirmScans: num(values.confirmScans, 2, 1, 5, true), editTriggersEnabled: bool(values.editTriggersEnabled)
    };
  }
  /** Keep physical row numbers so onboarding changes only the selected checkbox. */
  function assetRows(workbook) {
    var sheet = owned('DIMS Assets', workbook), count = Math.max(0, sheet.getLastRow() - DATA_ROW + 1);
    if (count > MAX_CONTROL_ROWS) fail('CONTROL_ROW_LIMIT');
    if (!count) return [];
    var range = sheet.getRange(DATA_ROW, 1, count, HEADERS['DIMS Assets'].length);
    var values = range.getValues(), formulas = range.getFormulas();
    return values.map(function (value, i) { return { value: value, formulas: formulas[i], row: DATA_ROW + i }; });
  }

  /** Validate one complete registration, including disabled rows explicitly selected for review. */
  function parseAsset(record, workbook, config) {
    var r = record.value, enabled = bool(r[0], false), id = str(r[1]);
    if (record.formulas.some(Boolean)) fail('CONTROL_FORMULA_NOT_ALLOWED');
    if (!/^[A-Za-z0-9_.-]{1,60}$/.test(id) || id === '__monitor__') fail('ASSET_ID_INVALID_OR_DUPLICATE');
    var sourceId = spreadsheetId(r[2]), name = str(r[3]);
    if (sourceId === workbook.getId()) fail('CONTROL_CANNOT_BE_SOURCE');
    if (!name || name === 'CHANGE_ME' || name.length > 100) fail('DATA_TAB_REQUIRED');
    var header = num(r[4], 1, 1, 1000000, true), first = num(r[5], header + 1, header + 1, 1000001, true);
    var a = {
      id: id, enabled: enabled, row: record.row, spreadsheetId: sourceId, sheet: name, headerRow: header, dataRow: first,
      ownerEmail: address(r[6]), recipients: empty(r[7]) ? config.defaultRecipients.slice() : addresses(r[7]),
      maxRows: num(r[8], 100000, 1, 1000000, true), maxColumns: num(r[9], 300, 1, 18278, true),
      maxCells: num(r[10], 1500000, 1, 10000000, true)
    };
    if (!empty(r[11]) || !empty(r[12]) || !empty(r[13])) {
      a.refreshCell = str(r[11]).toUpperCase();
      if (!/^[A-Z]{1,3}[1-9][0-9]*$/.test(a.refreshCell)) fail('REFRESH_CELL_REQUIRED');
      a.refreshMaxHours = num(r[12], undefined, 0.01, 8760, false);
      a.refreshFormat = str(r[13]);
      if (['date', 'iso', 'epochMs'].indexOf(a.refreshFormat) < 0) fail('REFRESH_FORMAT_REQUIRED');
    }
    return a;
  }

  /**
   * Background checks read only enabled registrations. Incomplete disabled drafts
   * are isolated from those checks; discovery may also enumerate complete drafts.
   */
  function assets(includeDisabled) {
    var config = settings(), workbook = book(), seen = Object.create(null), result = [];
    assetRows(workbook).forEach(function (record) {
      var enabled = bool(record.value[0], false);
      if (!enabled && !includeDisabled) return;
      var a;
      try { a = parseAsset(record, workbook, config); }
      catch (e) { if (!enabled) return; throw e; }
      if (seen[a.id]) fail('ASSET_ID_INVALID_OR_DUPLICATE');
      seen[a.id] = true; result.push(a);
    });
    return result;
  }

  /** Explicit selection reports a draft's configuration errors rather than silently skipping it. */
  function asset(id, options) {
    var wanted = str(id), workbook = book(), config = settings();
    var matches = assetRows(workbook).filter(function (record) { return str(record.value[1]) === wanted; });
    if (!/^[A-Za-z0-9_.-]{1,60}$/.test(wanted) || wanted === '__monitor__') fail('ASSET_ID_INVALID_OR_DUPLICATE');
    if (!matches.length) fail('ASSET_NOT_FOUND');
    if (matches.length !== 1) fail('ASSET_ID_INVALID_OR_DUPLICATE');
    var selected = parseAsset(matches[0], workbook, config);
    if (!selected.enabled && !(options && options.includeDisabled)) fail('ASSET_DISABLED');
    return selected;
  }

  /**
   * Sheet menu actions accept one data row in the registered control workbook.
   * Selecting a source workbook or several rows can never choose an asset implicitly.
   */
  function selectedAssetId() {
    if (PropertiesService.getScriptProperties().getProperty('dims.v4.migrationComplete') !== '1') {
      fail('SETUP_REQUIRED', 'Run DIMSSetup before using selected-dataset actions so the initialized control workbook is verified.');
    }
    var active = SpreadsheetApp.getActiveSpreadsheet();
    if (!active || active.getId() !== controlId()) fail('SELECT_CONTROL_ASSET_ROW', 'Select one dataset row in DIMS Assets or DIMS Review in the control workbook.');
    var selection = active.getActiveRangeList();
    if (!selection || selection.getRanges().length !== 1) fail('SELECT_CONTROL_ASSET_ROW', 'Select exactly one continuous dataset row.');
    var range = active.getActiveRange(), sheet = range && range.getSheet();
    if (!range || range.getNumRows() !== 1 || range.getRow() < DATA_ROW) fail('SELECT_CONTROL_ASSET_ROW', 'Select one dataset row below the headers.');
    var name = sheet.getName(), column;
    if (name === 'DIMS Assets' || name === 'DIMS_Assets') { owned('Assets', active); column = 2; }
    else if (name === 'DIMS Review' || name === 'DIMS_Review') { owned('Review', active); column = 1; }
    else fail('SELECT_CONTROL_ASSET_ROW', 'Select a row in DIMS Assets or DIMS Review. Run setup first when upgrading an older workbook.');
    var idCell = sheet.getRange(range.getRow(), column), id = str(idCell.getValue());
    if (idCell.getFormulas()[0][0] || !/^[A-Za-z0-9_.-]{1,60}$/.test(id) || id === '__monitor__') fail('SELECT_CONTROL_ASSET_ROW', 'The selected row needs a valid Asset ID.');
    return id;
  }

  /**
   * Write and verify one checkbox, restoring its prior state after an ambiguous
   * write failure. If restoration cannot be verified, callers must retain staged
   * trigger coverage because the dataset might already be enabled.
   */
  function setAssetEnabled(id, enabled) {
    if (typeof enabled !== 'boolean') fail('BOOLEAN_REQUIRED');
    var selected = asset(id, { includeDisabled: true }), cell = owned('Assets').getRange(selected.row, 1);
    try {
      cell.setValue(enabled);
      if (cell.getValue() !== enabled) fail('ASSET_ACTIVATION_WRITE_FAILED');
    } catch (error) {
      try {
        cell.setValue(selected.enabled);
        if (cell.getValue() !== selected.enabled) fail('ASSET_ACTIVATION_ROLLBACK_FAILED');
      } catch (rollbackError) {
        fail('ASSET_ACTIVATION_ROLLBACK_FAILED', 'The prior Enabled state could not be verified. Retain trigger coverage and inspect this dataset before retrying.');
      }
      fail('ASSET_ACTIVATION_WRITE_FAILED', 'The prior Enabled state was restored.');
    }
    return enabled;
  }
  function checkProfile(profile) {
    if (!profile || !Array.isArray(profile.headers) || !Array.isArray(profile.columns) || profile.headers.length !== profile.columns.length ||
        profile.columnCount !== profile.headers.length || !Number.isInteger(profile.rowCount) || profile.rowCount < 0) fail('INVALID_REVIEW_PROFILE');
    profile.columns.forEach(function (c, i) {
      if (!c || c.index !== i + 1 || c.header !== profile.headers[i] || !c.counts || typeof c.header !== 'string') fail('INVALID_REVIEW_PROFILE');
    });
  }
  /** Replace only this dataset's draft while preserving every other dataset's reviewed decisions. */
  function writeReview(asset, profile, revision) {
    checkProfile(profile);
    if (!asset || !/^[A-Za-z0-9_.-]{1,60}$/.test(asset.id) || !str(revision)) fail('INVALID_REVIEW_REVISION');
    var sheet = owned('DIMS Review'), keep = rows(sheet, HEADERS['DIMS Review'].length, true).filter(function (r) { return r[0] !== asset.id; });
    var next = profile.columns.map(function (c) {
      var observed = Object.keys(c.counts).filter(function (type) { return c.counts[type] > 0; }).map(function (type) { return type + ': ' + c.counts[type]; }).join('; ');
      var proposed = TYPES.indexOf(c.suggestedType) >= 0 ? c.suggestedType : '';
      return [asset.id, String(revision), c.index, c.header, observed, profile.rowCount ? c.counts.blank / profile.rowCount : 0,
        c.counts.error || 0, profile.rowCount ? c.formulaCount / profile.rowCount : 0, c.confidence, c.suggestedType,
        proposed, c.counts.blank > 0, false, '', false];
    });
    writeRows(sheet, keep.concat(next), HEADERS['DIMS Review'].length);
    var count = keep.length + next.length;
    if (count) {
      [12, 13, 15].forEach(function (col) { sheet.getRange(DATA_ROW, col, count, 1).insertCheckboxes(); });
      // insertCheckboxes can reset pre-existing values, so restore the exact saved drafts.
      var values = keep.concat(next);
      [12, 13, 15].forEach(function (col) { sheet.getRange(DATA_ROW, col, count, 1).setValues(values.map(function (r) { return [r[col - 1]]; })); });
      sheet.getRange(DATA_ROW, 6, count, 1).setNumberFormat('0.0%');
      sheet.getRange(DATA_ROW, 8, count, 1).setNumberFormat('0.0%');
    }
    return { assetId: asset.id, revision: String(revision), columns: next.length };
  }
  /** Compile explicit owner decisions only when every column matches the current discovery revision. */
  function readApproval(assetId, revision, profile) {
    checkProfile(profile);
    var review = rows(owned('DIMS Review'), HEADERS['DIMS Review'].length, true).filter(function (r) { return r[0] === assetId; });
    if (review.length !== profile.columns.length) fail('REVIEW_COLUMNS_INCOMPLETE');
    var byIndex = Object.create(null);
    review.forEach(function (r) {
      var index = num(r[2], undefined, 1, profile.columnCount, true);
      if (byIndex[index] || r[1] !== String(revision) || !sameText(r[3], profile.headers[index - 1])) fail('REVIEW_REVISION_OR_SCHEMA_CHANGED');
      if (bool(r[14]) !== true) fail('REVIEW_NOT_APPROVED');
      var types = str(r[10]).split('|').map(function (s) { return s.trim(); });
      if (!types.length || types.some(function (type) { return TYPES.indexOf(type) < 0; }) || new Set(types).size !== types.length || (types.indexOf('any') >= 0 && types.length > 1)) fail('INTENDED_TYPE_REQUIRED');
      var markerText = empty(r[13]) ? '' : String(r[13]);
      var entries = markerText ? markerText.split('|').map(function (s) { return s.trim(); }) : [];
      if (entries.length > 50 || entries.some(function (m) { return !m || m.length > 254; })) fail('INVALID_PERMITTED_MARKERS');
      var markers = [], suffixes = [];
      entries.forEach(function (entry) {
        if (/^emailSuffix:/i.test(entry)) {
          var suffix = entry.slice(12).trim();
          if (!suffix || suffix.length > 64 || suffixes.indexOf(suffix) >= 0 || suffixes.length >= 10) fail('INVALID_EMAIL_SUFFIX');
          suffixes.push(suffix);
        } else {
          if (markers.indexOf(entry) >= 0) fail('INVALID_PERMITTED_MARKERS');
          markers.push(entry);
        }
      });
      if (suffixes.length && types.indexOf('email') < 0) fail('EMAIL_SUFFIX_REQUIRES_EMAIL_TYPE');
      var rule = { index: index, header: profile.headers[index - 1], types: types, allowBlank: bool(r[11]), unique: bool(r[12]), markers: markers };
      if (suffixes.length) rule.emailAnnotations = suffixes;
      byIndex[index] = rule;
    });
    return profile.columns.map(function (c) { if (!byIndex[c.index]) fail('REVIEW_COLUMNS_INCOMPLETE'); return byIndex[c.index]; });
  }
  function time(value) {
    if (empty(value)) return '';
    if (value instanceof Date && Number.isFinite(value.getTime())) return value.toISOString();
    if (typeof value === 'number' && Number.isFinite(value)) return new Date(value).toISOString();
    return /^\d{4}-\d{2}-\d{2}T/.test(str(value)) ? str(value).slice(0, 40) : '';
  }
  function codes(record) {
    var entries = record.issueCodes || record.issues || [];
    if (typeof entries === 'string') entries = entries.split(/[|, ]+/);
    return entries.map(function (v) { return typeof v === 'string' ? v : v && v.code; }).filter(function (v) { return /^[A-Z][A-Z0-9_]{0,80}$/.test(v || ''); }).filter(function (v, i, all) { return all.indexOf(v) === i; }).slice(0, 100).join(' | ');
  }
  function statusValue(record) { return ['HEALTHY', 'WARNING', 'CRITICAL', 'UNKNOWN', 'PENDING', 'DISABLED'].indexOf(record.status) >= 0 ? record.status : 'UNKNOWN'; }
  function count(value) { return Number.isInteger(value) && value >= 0 ? value : ''; }
  function writeStatus(assetId, record) {
    if (!/^[A-Za-z0-9_.-]{1,60}$/.test(assetId) || !record) fail('INVALID_STATUS_RECORD');
    var sheet = owned('DIMS Status'), entries = rows(sheet, HEADERS['DIMS Status'].length, false), matched = false;
    var note = str(record.message || record.code || '');
    if (!/^[A-Z0-9_ :.-]{0,160}$/.test(note)) note = '';
    var value = [assetId, time(record.checkedAt || record.at), statusValue(record), record.complete === true,
      count(record.rows === undefined ? record.rowCount : record.rows), count(record.columns === undefined ? record.columnCount : record.columns),
      codes(record), time(record.lastSuccess), note];
    entries = entries.map(function (r) { if (r[0] !== assetId) return r; matched = true; return value; });
    if (!matched) entries.push(value);
    writeRows(sheet, entries, HEADERS['DIMS Status'].length);
  }
  function appendHistory(record) {
    if (!record) fail('INVALID_HISTORY_RECORD');
    var id = str(record.assetId || record.asset || record.id);
    if (!/^[A-Za-z0-9_.-]{1,60}$/.test(id)) fail('INVALID_HISTORY_RECORD');
    var sheet = owned('DIMS History'), entries = rows(sheet, HEADERS['DIMS History'].length, false);
    var revision = str(record.revision);
    if (!/^[A-Za-z0-9_.:-]{0,120}$/.test(revision)) revision = '';
    entries.push([time(record.checkedAt || record.at || record.time || Date.now()), id, statusValue(record), codes(record),
      count(record.rows === undefined ? record.rowCount : record.rows), count(record.columns === undefined ? record.columnCount : record.columns), revision]);
    writeRows(sheet, entries.slice(-HISTORY_LIMIT), HEADERS['DIMS History'].length);
  }
  return {
    create: create, book: book, table: function (name) { return owned(name); }, settings: settings, assets: assets,
    asset: asset, selectedAssetId: selectedAssetId, setAssetEnabled: setAssetEnabled, writeReview: writeReview, readApproval: readApproval,
    writeStatus: writeStatus, appendHistory: appendHistory,
    constants: { marker: MARKER, markers: MARKERS, headerRow: HEADER_ROW, dataRow: DATA_ROW, headers: HEADERS, types: TYPES, historyLimit: HISTORY_LIMIT }
  };
}());
