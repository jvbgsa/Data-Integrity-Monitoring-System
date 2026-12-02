/**
 * Moves an existing installation into the Data Integrity Monitoring System
 * namespace without rediscovering tables or replacing approved baselines.
 * Historical product names appear only in compatibility modules because Google
 * projects may still hold their properties, control tabs, and trigger handlers.
 */
var DIMSMigration = (function () {
  'use strict';
  var PREFIX = 'dims.v4.', COMPLETE = PREFIX + 'migrationComplete';
  var PREVIOUS = ['monitorScan.v4.', 'monitorLizard.v3.', 'monitorScan.v3.'];
  var EXPLICIT = 'DIMS_CONTROL_SPREADSHEET_ID', OLD_EXPLICIT = 'MONITORSCAN_CONTROL_SPREADSHEET_ID';
  var MARKER = 'DATA INTEGRITY MONITORING SYSTEM CONTROL v3';
  var MARKERS = [MARKER, 'MONITOR SCAN CONTROL v3', 'MONITOR LIZARD CONTROL v3'];
  var HANDLERS = ['MonitorScanTick', 'MonitorScanEdited', 'monitorLizardTick', 'monitorLizardEdited'];
  var TIMER_HANDLERS = ['MonitorScanTick', 'monitorLizardTick'];

  function fail(code, hint) {
    var error = new Error('Data Integrity Monitoring System migration: ' + code + (hint ? '. ' + hint : ''));
    error.dimsCode = code; throw error;
  }

  /** Translate diagnostic identifiers only; business headers and reviewed values remain literal. */
  function normalizeCode(error) {
    var code = typeof error === 'string' ? error : error && (error.dimsCode || error.msCode || error.mlCode || error.message);
    if (typeof code !== 'string') return 'DIMS_OPERATION_FAILED';
    var old = code.match(/^(?:ML|MS)_([A-Z0-9_]{1,90})$/);
    if (old) return 'DIMS_' + old[1];
    return /^DIMS_[A-Z0-9_]{1,90}$/.test(code) ? code : 'DIMS_OPERATION_FAILED';
  }

  function spreadsheetId(value) {
    var text = String(value || '').trim();
    var match = text.match(/^https:\/\/docs\.google\.com\/spreadsheets\/d\/([A-Za-z0-9_-]+)(?:\/|$)/);
    if (match) text = match[1];
    if (!/^[A-Za-z0-9_-]{20,200}$/.test(text) || /CHANGE_ME|REPLACE|EXAMPLE_ID/.test(text)) fail('DIMS_CONTROL_ID_INVALID');
    return text;
  }

  function metadata(suffix) { return suffix === 'migrationComplete' || suffix === 'migrationSource'; }
  function hasNamespace(properties, prefix) {
    return Object.keys(properties).some(function (key) { return key.indexOf(prefix) === 0 && !metadata(key.slice(prefix.length)); });
  }

  /**
   * Resume the already chosen namespace after partial cleanup. On a first run,
   * prioritize the latest supported runtime and reject competing approved state.
   * A candidate-only experimental namespace cannot override a live installation.
   */
  function sourcePrefix(properties) {
    var frozen = properties[PREFIX + 'migrationSource'];
    if (frozen !== undefined) {
      if (PREVIOUS.indexOf(frozen) < 0) fail('DIMS_MIGRATION_STATE_INVALID');
      return frozen;
    }
    var available = PREVIOUS.filter(function (prefix) { return hasNamespace(properties, prefix); });
    if (!available.length) return null;
    var chosen = available[0];
    available.slice(1).forEach(function (other) {
      var important = Object.keys(properties).filter(function (key) {
        if (key.indexOf(other) !== 0) return false;
        var suffix = key.slice(other.length);
        return /^pointer\.baseline\./.test(suffix) || suffix === 'triggers';
      });
      important.forEach(function (key) {
        var suffix = key.slice(other.length);
        if (properties[chosen + suffix] !== properties[key]) fail('DIMS_MIGRATION_CONFLICT', 'Previous namespaces contain different approved monitoring state. Preserve both and resolve the active installation before retrying.');
      });
      if (important.length && properties[chosen + 'control'] && properties[other + 'control'] &&
          spreadsheetId(properties[chosen + 'control']) !== spreadsheetId(properties[other + 'control'])) {
        fail('DIMS_MIGRATION_CONFLICT', 'Previous namespaces identify different initialized control workbooks.');
      }
    });
    return chosen;
  }

  function resolveControl(properties, previous) {
    var stored = properties[PREFIX + 'control'], old = previous && properties[previous + 'control'];
    var explicit = properties[EXPLICIT], oldExplicit = properties[OLD_EXPLICIT];
    if (explicit !== undefined && oldExplicit !== undefined && spreadsheetId(explicit) !== spreadsheetId(oldExplicit)) {
      fail('DIMS_MIGRATION_CONFLICT', 'The current and previous explicit control properties identify different workbooks.');
    }
    var configured = typeof DIMS_BOOTSTRAP !== 'undefined' && DIMS_BOOTSTRAP && DIMS_BOOTSTRAP.controlSpreadsheetId;
    var selected;
    if (explicit !== undefined && explicit !== null) selected = spreadsheetId(explicit);
    else if (oldExplicit !== undefined && oldExplicit !== null) selected = spreadsheetId(oldExplicit);
    else if (configured && configured !== 'CHANGE_ME') selected = spreadsheetId(configured);
    else if (stored) selected = spreadsheetId(stored);
    else if (old) selected = spreadsheetId(old);
    else {
      var active = SpreadsheetApp.getActiveSpreadsheet();
      if (active) selected = spreadsheetId(active.getId());
    }
    if (!selected) {
      if (previous) fail('DIMS_MIGRATION_CONTROL_REQUIRED', 'Restore the existing control workbook reference before migrating stored monitoring state.');
      return null;
    }
    [stored, old].filter(Boolean).forEach(function (value) {
      if (spreadsheetId(value) !== selected) fail('DIMS_CONTROL_WORKBOOK_CHANGE_REQUIRES_NEW_PROJECT', 'The configured workbook differs from the initialized control workbook.');
    });
    return selected;
  }

  /** Snapshot pointers stay byte-for-byte identical; live diagnostic fields receive the new prefix. */
  function propertyValue(suffix, value) {
    if (!/^state\./.test(suffix) && suffix !== 'runner') return value;
    var state;
    try { state = JSON.parse(value); } catch (e) { fail('DIMS_MIGRATION_STATE_INVALID'); }
    if (!state || typeof state !== 'object' || Array.isArray(state)) fail('DIMS_MIGRATION_STATE_INVALID');
    if (typeof state.code === 'string' && /^(?:ML|MS)_/.test(state.code)) state.code = normalizeCode(state.code);
    if (Array.isArray(state.issueCodes)) state.issueCodes = state.issueCodes.map(function (code) {
      return typeof code === 'string' && /^(?:ML|MS)_/.test(code) ? normalizeCode(code) : code;
    });
    return JSON.stringify(state);
  }

  /** Validate every reserved table before changing any tab, property or diagnostic cell. */
  function tablePlan(workbook) {
    var headings = DIMSControl.constants.headers, plan = [];
    Object.keys(headings).forEach(function (canonical) {
      var logical = canonical.slice('DIMS '.length);
      var aliases = [canonical, 'DIMS_' + logical, 'MS ' + logical, 'MS_' + logical, 'ML ' + logical, 'ML_' + logical];
      var matches = aliases.map(function (name) { return workbook.getSheetByName(name); }).filter(Boolean);
      if (matches.length > 1) fail('DIMS_CONTROL_TAB_AMBIGUOUS', 'Keep one control table for ' + logical + '; no migration changes were made.');
      if (!matches.length) return;
      var sheet = matches[0], marker = sheet.getRange('A1').getValue();
      if (MARKERS.indexOf(marker) < 0) fail('DIMS_CONTROL_MARKER_MISMATCH', 'Check ' + sheet.getName() + ' cell A1.');
      var actual = sheet.getRange(4, 1, 1, headings[canonical].length).getValues()[0];
      if (actual.some(function (value, i) { return value !== headings[canonical][i]; })) fail('DIMS_CONTROL_HEADINGS_CHANGED', 'Check row 4 of ' + sheet.getName() + '.');
      var updates = [], count = Math.max(0, sheet.getLastRow() - 4);
      if (count > 10000) fail('DIMS_CONTROL_ROW_LIMIT');
      var codeColumns = logical === 'Status' ? [7, 9] : logical === 'History' ? [4] : [];
      codeColumns.forEach(function (column) {
        if (!count) return;
        sheet.getRange(5, column, count, 1).getValues().forEach(function (row, i) {
          if (typeof row[0] !== 'string') return;
          var changed = row[0].replace(/\b(?:ML|MS)_([A-Z0-9_]+)/g, 'DIMS_$1');
          if (changed !== row[0]) updates.push({ row: 5 + i, column: column, value: changed });
        });
      });
      plan.push({ sheet: sheet, name: canonical, marker: marker, updates: updates });
    });
    return plan;
  }

  /**
   * Run under the engine's existing ScriptLock. Copy and verify new properties,
   * then rename control metadata and remove only the chosen historical keys.
   * Completion is published last; interrupted runs resume from the frozen source.
   */
  function run() {
    var service = PropertiesService.getScriptProperties();
    if (service.getProperty(COMPLETE) === '1') return { migrated: false };
    var properties = service.getProperties(), previous = sourcePrefix(properties);
    var controlId = resolveControl(properties, previous);
    if (!controlId) return { migrated: false };
    var workbook;
    try { workbook = SpreadsheetApp.openById(controlId); }
    catch (e) { fail('DIMS_CONTROL_WORKBOOK_UNAVAILABLE'); }
    var tables = tablePlan(workbook), copies = [], cleanup = [];
    if (previous) Object.keys(properties).filter(function (key) { return key.indexOf(previous) === 0; }).forEach(function (key) {
      var suffix = key.slice(previous.length); cleanup.push(key);
      if (metadata(suffix)) return;
      var target = PREFIX + suffix, value = propertyValue(suffix, properties[key]);
      if (properties[target] !== undefined && properties[target] !== value) fail('DIMS_MIGRATION_CONFLICT', 'Existing current state differs; review the installation before retrying.');
      copies.push({ to: target, value: value });
    });
    if (properties[OLD_EXPLICIT] !== undefined) {
      copies.push({ to: EXPLICIT, value: properties[EXPLICIT] === undefined ? properties[OLD_EXPLICIT] : properties[EXPLICIT] });
      cleanup.push(OLD_EXPLICIT);
    }
    var hasSnapshots = Object.keys(properties).some(function (key) {
      return key.indexOf(PREFIX + 'pointer.') === 0 || (previous && key.indexOf(previous + 'pointer.') === 0);
    });
    if (hasSnapshots && !tables.some(function (item) { return item.name === 'DIMS Store'; })) {
      fail('DIMS_MIGRATION_STORE_REQUIRED', 'Restore the existing snapshot store before upgrading; an empty store cannot replace approved state.');
    }
    if (previous) service.setProperty(PREFIX + 'migrationSource', previous);
    copies.forEach(function (copy) {
      service.setProperty(copy.to, copy.value);
      if (service.getProperty(copy.to) !== copy.value) fail('DIMS_MIGRATION_WRITE_FAILED');
    });
    tables.forEach(function (item) {
      if (item.sheet.getName() !== item.name) item.sheet.setName(item.name);
      if (item.marker !== MARKER) item.sheet.getRange('A1').setValue(MARKER);
      item.updates.forEach(function (update) { item.sheet.getRange(update.row, update.column).setValue(update.value); });
      if (item.sheet.getName() !== item.name || item.sheet.getRange('A1').getValue() !== MARKER) fail('DIMS_MIGRATION_WRITE_FAILED');
      item.updates.forEach(function (update) {
        if (item.sheet.getRange(update.row, update.column).getValue() !== update.value) fail('DIMS_MIGRATION_WRITE_FAILED');
      });
    });
    cleanup.forEach(function (key) {
      service.deleteProperty(key);
      if (service.getProperty(key) !== null) fail('DIMS_MIGRATION_WRITE_FAILED');
    });
    service.setProperty(COMPLETE, '1');
    if (service.getProperty(COMPLETE) !== '1') fail('DIMS_MIGRATION_WRITE_FAILED');
    return { migrated: !!copies.length || tables.some(function (item) { return item.marker !== MARKER; }), properties: copies.length };
  }

  return { run: run, normalizeCode: normalizeCode,
    legacyHandlers: function () { return HANDLERS.slice(); },
    legacyTimerHandlers: function () { return TIMER_HANDLERS.slice(); },
    isLegacyTimer: function (handler) { return TIMER_HANDLERS.indexOf(handler) >= 0; } };
}());
