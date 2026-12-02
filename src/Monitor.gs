/**
 * MonitorScan 0.3.3 -- standalone, read-only source monitoring.
 * Native Google services only. Source values/formulas never enter persisted state.
 * MS Store contains immutable aggregate snapshots; pointers publish last.
 */
var MonitorScanEngine = (function () {
  'use strict';
  var PREFIX = 'monitorLizard.v3.';
  var VERSION = '0.3.3';
  var STORE_HEADERS = ['Key', 'Revision', 'Part', 'Parts', 'Payload'];
  var TICK = 'MonitorScanTick', EDIT = 'MonitorScanEdited';
  // Saved legacy trigger IDs can be safely disabled after an in-place upgrade.
  var LEGACY_HANDLERS = ['monitorLizardTick', 'monitorLizardEdited'];
  var PART_SIZE = 35000, MAX_PARTS = 100, BUDGET_MS = 240000;

  function fail(code, hint) { var e = new Error('MonitorScan: ' + code + (hint ? '. ' + hint : '')); e.mlCode = code; throw e; }
  function safeCode(e) {
    var c = e && (e.mlCode || e.message);
    return typeof c === 'string' && /^ML_[A-Z0-9_]{1,90}$/.test(c) ? c : 'ML_OPERATION_FAILED';
  }
  function props() { return PropertiesService.getScriptProperties(); }
  function readJson(key, fallback) {
    var value = props().getProperty(PREFIX + key);
    if (!value) return fallback;
    try { return JSON.parse(value); } catch (e) { fail('ML_STATE_CORRUPT'); }
  }
  function writeJson(key, value) {
    var text = JSON.stringify(value);
    if (text.length > 7000) fail('ML_STATE_LIMIT');
    props().setProperty(PREFIX + key, text);
  }
  function hash(text) {
    return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, text, Utilities.Charset.UTF_8)
      .map(function (b) { return ('0' + ((b + 256) % 256).toString(16)).slice(-2); }).join('');
  }
  function locked(fn) {
    var lock = LockService.getScriptLock();
    if (!lock.tryLock(1000)) fail('ML_MONITOR_BUSY');
    try { return fn(); } finally { lock.releaseLock(); }
  }
  function blank(v) { return v === null || v === undefined || (typeof v === 'string' && !v.trim()); }
  function binding(a) {
    return hash(JSON.stringify([a.spreadsheetId, a.sheet, a.headerRow, a.dataRow]));
  }
  function selectAssets(assetId) {
    var all = MonitorScanControl.assets();
    if (!all.length) fail('ML_NO_ENABLED_ASSETS');
    var selected = assetId ? all.filter(function (a) { return a.id === assetId; }) : all;
    if (!selected.length) fail('ML_ASSET_NOT_FOUND');
    return selected;
  }

  function storeSheet() {
    var s = MonitorScanControl.table('Store');
    if (!s || JSON.stringify(s.getRange(4, 1, 1, 5).getValues()[0]) !== JSON.stringify(STORE_HEADERS)) fail('ML_STORE_UNAVAILABLE');
    return s;
  }
  function storeRows(s) {
    return s.getLastRow() < 5 ? [] : s.getRange(5, 1, s.getLastRow() - 4, 5).getValues();
  }
  function decodeRows(rows, key, pointer) {
    if (!pointer || !Number.isInteger(pointer.parts) || pointer.parts < 1 || pointer.parts > MAX_PARTS ||
        typeof pointer.revision !== 'string' || !/^[a-f0-9]{64}$/.test(pointer.sha || '')) fail('ML_STORE_CORRUPT');
    var parts = new Array(pointer.parts);
    rows.forEach(function (r) {
      if (r[0] !== key || r[1] !== pointer.revision) return;
      var n = Number(r[2]);
      if (!Number.isInteger(n) || n < 1 || n > pointer.parts || Number(r[3]) !== pointer.parts ||
          typeof r[4] !== 'string' || parts[n - 1] !== undefined) fail('ML_STORE_CORRUPT');
      parts[n - 1] = r[4];
    });
    for (var i = 0; i < parts.length; i++) if (parts[i] === undefined) fail('ML_STORE_INCOMPLETE');
    var encoded = parts.join('');
    if (hash(encoded) !== pointer.sha) fail('ML_STORE_CORRUPT');
    try {
      return JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(encoded)).getDataAsString('UTF-8'));
    } catch (e) { fail('ML_STORE_CORRUPT'); }
  }
  function load(key) {
    var pointer = readJson('pointer.' + key, null);
    return pointer ? decodeRows(storeRows(storeSheet()), key, pointer) : null;
  }
  function ensureRows(sheet, last) {
    if (sheet.getMaxRows() < last) sheet.insertRowsAfter(sheet.getMaxRows(), last - sheet.getMaxRows());
  }
  /** Call under the ScriptLock. Keep the immediate previous revision for recovery. */
  function save(key, value) {
    var s = storeSheet(), old = readJson('pointer.' + key, null);
    var encoded = Utilities.base64EncodeWebSafe(JSON.stringify(value), Utilities.Charset.UTF_8);
    var parts = Math.ceil(encoded.length / PART_SIZE);
    if (!parts || parts > MAX_PARTS) fail('ML_SNAPSHOT_LIMIT');
    var revision = Utilities.getUuid();
    var rows = Array.from({ length: parts }, function (_, i) {
      return [key, revision, i + 1, parts, encoded.slice(i * PART_SIZE, (i + 1) * PART_SIZE)];
    });
    var start = Math.max(5, s.getLastRow() + 1);
    ensureRows(s, start + rows.length - 1);
    s.getRange(start, 1, rows.length, 5).setNumberFormat('@').setValues(rows);
    var pointer = { revision: revision, parts: parts, sha: hash(encoded) };
    decodeRows(s.getRange(start, 1, parts, 5).getValues(), key, pointer);
    writeJson('pointer.' + key, pointer); // Commit only after complete staged readback.
    // Garbage collection failure must not invalidate a committed snapshot.
    try {
      var existing = storeRows(s);
      for (var n = existing.length - 1; n >= 0; n--) {
        if (existing[n][0] === key && existing[n][1] !== revision && (!old || existing[n][1] !== old.revision)) s.deleteRows(n + 5, 1);
      }
    } catch (e) {}
    return revision;
  }

  function parseRefresh(value, format) {
    if (format === 'epochMs') return typeof value === 'number' && Number.isFinite(value) ? value : NaN;
    if (format === 'date') return Object.prototype.toString.call(value) === '[object Date]' ? value.getTime() : NaN;
    if (format === 'iso' && typeof value === 'string') {
      var m = value.match(/^(\d{4})-(\d{2})-(\d{2})T(\d{2}):(\d{2}):(\d{2})(?:\.\d{1,3})?(Z|[+-]\d{2}:\d{2})$/);
      if (!m) return NaN;
      var y = Number(m[1]), month = Number(m[2]), day = Number(m[3]);
      var days = [31, y % 4 === 0 && (y % 100 !== 0 || y % 400 === 0) ? 29 : 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31];
      if (month < 1 || month > 12 || day < 1 || day > days[month - 1] || Number(m[4]) > 23 || Number(m[5]) > 59 || Number(m[6]) > 59) return NaN;
      return Date.parse(value);
    }
    return NaN;
  }
  function capture(a, rules) {
    var book = SpreadsheetApp.openById(a.spreadsheetId);
    if (book.getId() === MonitorScanControl.book().getId()) fail('ML_CONTROL_CANNOT_BE_SOURCE');
    var sheet = book.getSheetByName(a.sheet);
    if (!sheet) fail('ML_SOURCE_TAB_MISSING');
    var width = sheet.getLastColumn(), last = sheet.getLastRow();
    var height = Math.max(0, last - a.dataRow + 1);
    if (width < 1 || last < a.headerRow) fail('ML_SOURCE_HEADER_MISSING');
    if (width > a.maxColumns || height > a.maxRows || width * (height + a.dataRow - 1) > a.maxCells) fail('ML_SCAN_LIMIT_EXCEEDED');
    var headers = sheet.getRange(a.headerRow, 1, 1, width).getValues()[0].map(function (v) { return String(v === null ? '' : v).trim(); });
    var range = height ? sheet.getRange(a.dataRow, 1, height, width) : null;
    var values = range ? range.getValues() : [];
    // Google's R1C1 API uses null for cells without a formula (A1 uses '').
    var formulas = range ? range.getFormulasR1C1().map(function (row) { return row.map(function (f) { return f === null ? '' : f; }); }) : [];
    var leading = a.dataRow > 1 ? sheet.getRange(1, 1, a.dataRow - 1, width).getFormulasR1C1() : [];
    // Dimension/header changes during separate service reads are incomplete coverage.
    if (sheet.getLastRow() !== last || sheet.getLastColumn() !== width ||
        JSON.stringify(sheet.getRange(a.headerRow, 1, 1, width).getValues()[0].map(function (v) { return String(v === null ? '' : v).trim(); })) !== JSON.stringify(headers)) fail('ML_SOURCE_CHANGED_DURING_SCAN');
    var p = MonitorScanProfile.profile({ headers: headers, rows: values, formulas: formulas, complete: true }, rules);
    var anchors = [], overflow = false;
    leading.forEach(function (row, r) { row.forEach(function (f, c) {
      if (!f) return;
      if (anchors.length < 50) anchors.push(hash((r + 1) + ':' + (c + 1) + ':' + f)); else overflow = true;
    }); });
    p.leadingFormulaPatterns = anchors.sort(); p.leadingFormulaOverflow = overflow;
    p.checkedAt = Date.now();
    if (a.refreshCell) p.refreshSuccessAt = parseRefresh(sheet.getRange(a.refreshCell).getValue(), a.refreshFormat);
    // JSON cannot represent NaN. Keep an explicit missing marker.
    if (a.refreshCell && !Number.isFinite(p.refreshSuccessAt)) p.refreshSuccessAt = null;
    return p;
  }
  function unavailable(code) { return { status: 'UNKNOWN', complete: false, issues: [{ code: code, severity: 'UNKNOWN' }] }; }
  function combine(a, b) {
    var ranks = { HEALTHY: 0, WARNING: 1, CRITICAL: 2, UNKNOWN: 3 };
    var issues = [], seen = Object.create(null);
    a.issues.concat(b.issues).forEach(function (v) {
      var key = JSON.stringify([v.code, v.column || '', v.severity]);
      if (!seen[key]) { seen[key] = true; issues.push(v); }
    });
    return { status: ranks[a.status] >= ranks[b.status] ? a.status : b.status, complete: a.complete && b.complete, issues: issues };
  }
  function inspect(a) {
    var baseline = load('baseline.' + a.id);
    if (!baseline) return { result: unavailable('ML_BASELINE_REQUIRED'), profile: null };
    if (baseline.binding !== binding(a)) return { result: unavailable('ML_ASSET_CONFIG_CHANGED'), profile: null };
    var p = capture(a, baseline.rules);
    var r = MonitorScanProfile.compare(baseline, p);
    var recent = load('healthy.' + a.id);
    if (recent && recent.binding === baseline.binding && recent.baselineRevision === baseline.revision) r = combine(r, MonitorScanProfile.compare({ profile: recent.profile, rules: baseline.rules, approvedAt: baseline.approvedAt, revision: baseline.revision }, p));
    if (a.refreshCell) {
      var now = Date.now(), stamp = p.refreshSuccessAt;
      if (!Number.isFinite(stamp) || stamp > now + 300000) r = combine(r, unavailable('ML_REFRESH_TIMESTAMP_INVALID'));
      else if (now - stamp > a.refreshMaxHours * 3600000) r = combine(r, { status: 'CRITICAL', complete: true, issues: [{ code: 'ML_REFRESH_OVERDUE', severity: 'CRITICAL' }] });
    }
    return { result: r, profile: p, baseline: baseline };
  }
  function signature(result) {
    return hash(JSON.stringify([result.status, result.issues.map(function (i) { return [i.code, i.column || '', i.severity]; }).sort()]));
  }
  function recipients(a, settings) {
    // MonitorScanControl resolves default recipients when the asset override is blank.
    return Array.from(new Set([a.ownerEmail].concat(a.recipients || []).filter(Boolean)));
  }
  function send(a, settings, result, recovery, observation) {
    var to = recipients(a, settings);
    if (!to.length || MailApp.getRemainingDailyQuota() < to.length) fail('ML_EMAIL_QUOTA_OR_RECIPIENTS');
    var lines = ['MonitorScan ' + VERSION, 'Asset: ' + a.id, 'Status: ' + result.status,
      'Checked: ' + new Date().toISOString(), 'Data tab: ' + a.sheet,
      'Source: https://docs.google.com/spreadsheets/d/' + a.spreadsheetId + '/edit', ''];
    if (recovery) lines.push('The current scan passed the approved checks. The previously reported incident has recovered.');
    else {
      lines.push('Developer action: inspect the affected columns, recent source/layout changes, and formulas. Correct the source or mapping. Approve a new baseline only if the change is intended.');
      result.issues.slice(0, 30).forEach(function (i) {
        lines.push([i.severity, i.code, i.column ? 'column ' + i.column : '', i.count === undefined ? '' : 'count ' + i.count,
          typeof i.expected === 'number' ? 'expected ' + i.expected : '', typeof i.actual === 'number' ? 'observed ' + i.actual : ''].filter(Boolean).join(' | '));
        if (i.column && observation && observation.profile) {
          var col = observation.profile.columns[i.column - 1];
          var rule = observation.baseline && observation.baseline.rules[i.column - 1];
          if (col) lines.push('  Header: ' + col.header.slice(0, 100) + '; observed counts: ' + Object.keys(col.counts).filter(function (k) { return col.counts[k] > 0; }).map(function (k) { return k + '=' + col.counts[k]; }).join(', '));
          if (rule && col && rule.header === col.header) lines.push('  Approved types: ' + rule.types.join(' | ') + '; blanks ' + (rule.allowBlank ? 'allowed' : 'forbidden') + (rule.unique ? '; unique values required' : ''));
        }
      });
      if (result.issues.length > 30) lines.push('Additional findings: ' + (result.issues.length - 30));
    }
    lines.push('', 'No source rows or cell values are included in this email.', 'Review: ' + MonitorScanControl.book().getUrl());
    MailApp.sendEmail({ to: to.join(','), subject: '[MonitorScan] ' + a.id + ' ' + (recovery ? 'RECOVERED' : result.status), body: lines.join('\n') });
  }
  function process(a, settings) {
    var started = Date.now(), pendingKey = PREFIX + 'dirty.' + a.spreadsheetId;
    var dirtyBefore = props().getProperty(pendingKey), old = readJson('state.' + a.id, {});
    var item;
    try { item = inspect(a); } catch (e) { item = { result: unavailable(safeCode(e)), profile: null }; }
    var r = item.result, p = item.profile, sig = signature(r), now = Date.now();
    var state = { lastAttemptAt: started, checkedAt: now, status: r.status, complete: r.complete,
      rows: p ? p.rowCount : 0, columns: p ? p.columnCount : 0,
      // Confirm consecutive scans requiring attention. An unrelated finding must
      // not reset confirmation of a persistent problem elsewhere in the table.
      signature: sig, consecutive: r.status === 'HEALTHY' ? 0 : old.status && old.status !== 'HEALTHY' ? Math.min(100, (old.consecutive || 0) + 1) : 1,
      open: old.open === true, notifiedSignature: old.notifiedSignature || '', lastSentAt: old.lastSentAt || 0,
      lastSuccess: r.status === 'HEALTHY' ? now : old.lastSuccess || 0,
      baselineRevision: item.baseline ? item.baseline.revision : '',
      issueCodes: Array.from(new Set(r.issues.map(function (i) { return i.code; }))).slice(0, 30),
      mailFailed: false };
    if (r.status === 'HEALTHY' && p) save('healthy.' + a.id, { binding: item.baseline.binding, baselineRevision: item.baseline.revision, profile: p });
    writeJson('state.' + a.id, state); // Pending delivery persists before email.
    MonitorScanControl.writeStatus(a.id, state);
    if (old.signature !== sig) MonitorScanControl.appendHistory(Object.assign({ assetId: a.id }, state));
    // A spreadsheet can contain several registered tables. A dirty token is only
    // cleared by run() once every table in that spreadsheet has been scanned.
    state.dirtyObserved = dirtyBefore;
    if (settings.emailEnabled) {
      var recovery = r.status === 'HEALTHY' && state.open;
      var due = r.status !== 'HEALTHY' && state.consecutive >= settings.confirmScans &&
        (!state.open || state.notifiedSignature !== sig || now - state.lastSentAt >= settings.remindHours * 3600000);
      if (recovery || due) {
        try {
          send(a, settings, r, recovery, item);
          state.open = !recovery; state.notifiedSignature = recovery ? '' : sig; state.lastSentAt = now;
        } catch (e) {
          state.mailFailed = true; state.code = 'ML_NOTIFICATION_FAILED';
          delete state.dirtyObserved; writeJson('state.' + a.id, state);
          MonitorScanControl.writeStatus(a.id, Object.assign({}, state, { status: 'UNKNOWN', complete: false }));
          fail('ML_NOTIFICATION_FAILED');
        }
        var dirty = state.dirtyObserved; delete state.dirtyObserved;
        writeJson('state.' + a.id, state); state.dirtyObserved = dirty;
      }
    }
    return state;
  }

  function run(force) {
    return locked(function () {
      var start = Date.now(), settings = MonitorScanControl.settings(), assets = selectAssets();
      writeJson('runner', { startedAt: start, status: 'RUNNING' });
      var outcomes = [], selected = Object.create(null), tokens = Object.create(null);
      assets.forEach(function (a) {
        var state = readJson('state.' + a.id, {});
        var token = props().getProperty(PREFIX + 'dirty.' + a.spreadsheetId);
        var editDue = token && Date.now() - Number(token) >= 60000 && Number(token) > (state.lastAttemptAt || 0);
        var confirmDue = state.status && state.status !== 'HEALTHY' && (state.consecutive || 0) < settings.confirmScans;
        if (force || state.deferred || state.mailFailed || confirmDue || editDue || !state.checkedAt || Date.now() - state.checkedAt >= settings.pollMinutes * 60000) {
          selected[a.id] = true; tokens[a.spreadsheetId] = token;
        }
      });
      var failed = false;
      for (var n = 0; n < assets.length; n++) {
        var a = assets[n]; if (!selected[a.id]) continue;
        if (Date.now() - start >= BUDGET_MS) {
          var overdue = Object.assign({}, readJson('state.' + a.id, {}), { status: 'UNKNOWN', complete: false, deferred: true, lastAttemptAt: Date.now(), code: 'ML_RUN_BUDGET_EXCEEDED', issueCodes: ['ML_RUN_BUDGET_EXCEEDED'] });
          writeJson('state.' + a.id, overdue);
          MonitorScanControl.writeStatus(a.id, overdue); failed = true; continue;
        }
        try {
          var state = process(a, settings); delete state.dirtyObserved;
          outcomes.push({ asset: a.id, status: state.status, rows: state.rows, columns: state.columns });
        } catch (e) {
          failed = true;
          MonitorScanControl.writeStatus(a.id, { status: 'UNKNOWN', complete: false, checkedAt: Date.now(), code: safeCode(e) });
        }
      }
      // Clear only the token this pass observed and only if no table was skipped.
      Object.keys(tokens).forEach(function (sourceId) {
        var allScanned = assets.filter(function (a) { return a.spreadsheetId === sourceId; }).every(function (a) { return outcomes.some(function (o) { return o.asset === a.id; }); });
        if (allScanned && tokens[sourceId] && props().getProperty(PREFIX + 'dirty.' + sourceId) === tokens[sourceId]) props().deleteProperty(PREFIX + 'dirty.' + sourceId);
      });
      writeJson('runner', { startedAt: start, completedAt: Date.now(), status: failed ? 'UNKNOWN' : 'COMPLETE', assetsScanned: outcomes.length });
      var schedule = scheduleState(assets, settings);
      MonitorScanControl.writeStatus('__monitor__', { status: failed || schedule !== 'INSTALLED' || !settings.emailEnabled ? 'UNKNOWN' : 'HEALTHY',
        complete: !failed && schedule === 'INSTALLED' && settings.emailEnabled, checkedAt: Date.now(),
        code: failed ? 'ML_RUN_INCOMPLETE' : schedule !== 'INSTALLED' ? 'ML_SCHEDULE_NOT_VERIFIED' : !settings.emailEnabled ? 'ML_EMAIL_DISABLED' : 'ML_RUN_COMPLETE' });
      if (failed) fail('ML_RUN_INCOMPLETE');
      return outcomes;
    });
  }
  function setup() {
    return locked(function () { return MonitorScanControl.create(); });
  }
  function discover(assetId) {
    return locked(function () {
      return selectAssets(assetId).map(function (a) {
        var p = capture(a), revision = Utilities.getUuid();
        save('candidate.' + a.id, { profile: p, revision: revision, binding: binding(a), discoveredAt: Date.now() });
        MonitorScanControl.writeReview(a, p, revision);
        MonitorScanControl.writeStatus(a.id, { status: 'UNKNOWN', complete: false, checkedAt: Date.now(), rows: p.rowCount, columns: p.columnCount, code: 'ML_REVIEW_REQUIRED' });
        return { asset: a.id, columns: p.columnCount, rows: p.rowCount, status: 'REVIEW_REQUIRED' };
      });
    });
  }
  /** Aggregate diagnostics only; never serialize the frame, formulas or markers. */
  function rejectApproval(a, p, rules, checked) {
    var issues = checked && Array.isArray(checked.issues) ? checked.issues : [];
    var report = { asset: a.id, status: checked && checked.status || 'UNKNOWN', totalIssues: issues.length,
      omittedIssues: Math.max(0, issues.length - 20), issues: [] };
    issues.slice(0, 20).forEach(function (issue) {
      var item = { code: typeof issue.code === 'string' && /^[A-Z][A-Z0-9_]{0,90}$/i.test(issue.code) ? issue.code : 'APPROVAL_CHECK_UNAVAILABLE',
        severity: ['WARNING', 'CRITICAL', 'UNKNOWN'].indexOf(issue.severity) >= 0 ? issue.severity : 'UNKNOWN' };
      if (Number.isInteger(issue.count) && issue.count >= 0) item.count = issue.count;
      if (p && Number.isInteger(issue.column) && issue.column >= 1 && issue.column <= p.columnCount) {
        item.column = issue.column;
        var fullHeader = String(p.headers[issue.column - 1]);
        item.header = fullHeader.replace(/[^\s<>]+@[^\s<>]+/g, '[redacted email]').slice(0, 100);
        var col = p.columns[issue.column - 1], rule = rules[issue.column - 1];
        item.observedTypes = {};
        ['blank', 'error', 'text', 'email', 'url', 'dateText', 'numericText', 'integer', 'number', 'boolean', 'date'].forEach(function (kind) {
          if (col && col.counts && Number.isInteger(col.counts[kind]) && col.counts[kind] > 0) item.observedTypes[kind] = col.counts[kind];
        });
        if (rule && rule.header === fullHeader) {
          item.approvedTypes = rule.types.slice(); item.allowBlank = rule.allowBlank; item.unique = rule.unique;
        }
        if (/FORMULA/.test(item.code) && col) {
          item.formulaCount = col.formulaCount; item.formulaPatternCount = col.formulaPatterns.length;
          item.formulaOverflow = col.formulaOverflow;
        }
      }
      report.issues.push(item);
    });
    var brief = report.issues.slice(0, 5).map(function (i) {
      return (i.column ? 'column ' + i.column + ' (' + i.header + '): ' : '') + i.code + (i.count === undefined ? '' : ' count=' + i.count);
    }).join('; ');
    // Logging is supplementary: a logging failure cannot permit approval.
    try { console.log(JSON.stringify(report)); } catch (ignored) {}
    fail('ML_APPROVAL_REQUIRES_VALID_CURRENT_DATA', report.status + ': ' + (brief || 'APPROVAL_CHECK_UNAVAILABLE') + '. See the execution log for aggregate findings.');
  }
  function approve(assetId) {
    return locked(function () {
      var who = Session.getEffectiveUser().getEmail();
      if (!who) fail('ML_APPROVER_IDENTITY_UNAVAILABLE');
      var owned = selectAssets(assetId).filter(function (a) { return a.ownerEmail.toLowerCase() === who.toLowerCase(); });
      if (!owned.length) fail('ML_ASSET_OWNER_MUST_APPROVE');
      return owned.map(function (a) {
        var candidate = load('candidate.' + a.id);
        if (!candidate || candidate.binding !== binding(a)) fail('ML_DISCOVER_FIRST');
        var rules = MonitorScanControl.readApproval(a.id, candidate.revision, candidate.profile);
        var p = capture(a, rules), checked = MonitorScanProfile.compare({ profile: candidate.profile, rules: rules, approvedAt: candidate.discoveredAt, revision: candidate.revision }, p);
        // A changed candidate or failing rule cannot be blessed by an old review.
        if (checked.status !== 'HEALTHY') rejectApproval(a, p, rules, checked);
        if (!p.rowCount) fail('ML_EMPTY_BASELINE_NOT_ALLOWED');
        var baseline = { profile: p, rules: rules, binding: candidate.binding, approvedAt: Date.now(), approvedBy: who, revision: Utilities.getUuid() };
        // Preserve an already notified incident until a real healthy scan sends recovery.
        var old = readJson('state.' + a.id, {});
        writeJson('state.' + a.id, Object.assign({}, old, { checkedAt: 0, consecutive: 0 }));
        save('baseline.' + a.id, baseline);
        MonitorScanControl.appendHistory({ assetId: a.id, status: 'PENDING', issueCodes: ['ML_BASELINE_APPROVED'], checkedAt: Date.now(), rows: p.rowCount, columns: p.columnCount, revision: baseline.revision });
        MonitorScanControl.writeStatus(a.id, { status: 'UNKNOWN', complete: false, checkedAt: Date.now(), rows: p.rowCount, columns: p.columnCount, code: 'ML_BASELINE_APPROVED_SCAN_REQUIRED' });
        return { asset: a.id, status: 'APPROVED' };
      });
    });
  }
  function edited(e) {
    if (!e || !e.source || typeof e.source.getId !== 'function') return;
    // No source reads, scans, mail, or control-workbook writes in edit handlers.
    props().setProperty(PREFIX + 'dirty.' + e.source.getId(), String(Date.now()));
  }
  function triggerManifest() { return readJson('triggers', null); }
  function scheduleSignature(assets, settings) {
    return hash(JSON.stringify([Array.from(new Set(assets.map(function (a) { return a.spreadsheetId; }))).sort(), settings.editTriggersEnabled]));
  }
  function scheduleState(assets, settings) {
    var manifest = triggerManifest();
    if (!manifest) return 'NOT_INSTALLED';
    var visible;
    try { visible = ownedVisible(manifest, ScriptApp.getProjectTriggers(), true); } catch (e) { return 'UNKNOWN'; }
    if (visible.some(function (t) { return LEGACY_HANDLERS.indexOf(t.getHandlerFunction()) >= 0; })) return 'REINSTALL_REQUIRED';
    return manifest.signature === scheduleSignature(assets, settings) ? 'INSTALLED' : 'REINSTALL_REQUIRED';
  }
  function ownedVisible(manifest, triggers, allowLegacy) {
    if (!manifest || !Array.isArray(manifest.ids) || !manifest.ids.length ||
        manifest.ids.some(function (id) { return typeof id !== 'string' || !id.trim(); }) ||
        new Set(manifest.ids).size !== manifest.ids.length) fail('ML_TRIGGER_STATE_INVALID');
    var owned = triggers.filter(function (t) { return manifest.ids.indexOf(t.getUniqueId()) >= 0; });
    var allowed = allowLegacy ? [TICK, EDIT].concat(LEGACY_HANDLERS) : [TICK, EDIT];
    if (owned.length !== manifest.ids.length || owned.some(function (t) { return allowed.indexOf(t.getHandlerFunction()) < 0; })) fail('ML_TRIGGER_OWNER_OR_STATE_MISMATCH');
    if (owned.filter(function (t) { return t.getHandlerFunction() === TICK || (allowLegacy && t.getHandlerFunction() === LEGACY_HANDLERS[0]); }).length !== 1) fail('ML_TRIGGER_STATE_INVALID');
    return owned;
  }
  function install() {
    return locked(function () {
      var settings = MonitorScanControl.settings(), assets = selectAssets();
      if (!settings.emailEnabled) fail('ML_ENABLE_EMAIL_FIRST');
      assets.forEach(function (a) {
        var b = load('baseline.' + a.id);
        if (!b || b.binding !== binding(a)) fail('ML_APPROVE_ALL_ASSETS_FIRST');
        if (!recipients(a, settings).length) fail('ML_RECIPIENT_REQUIRED');
      });
      var sourceIds = Array.from(new Set(assets.map(function (a) { return a.spreadsheetId; }))).sort();
      var sig = scheduleSignature(assets, settings);
      var visible = ScriptApp.getProjectTriggers(), old = triggerManifest();
      if (old) {
        var oldTriggers = ownedVisible(old, visible, true);
        if (oldTriggers.some(function (t) { return LEGACY_HANDLERS.indexOf(t.getHandlerFunction()) >= 0; })) fail('ML_DISABLE_LEGACY_SCHEDULE_FIRST');
        if (old.signature !== sig) fail('ML_DISABLE_BEFORE_REINSTALL');
        return { status: 'ALREADY_INSTALLED', triggerCount: old.ids.length };
      }
      if (visible.some(function (t) { return [TICK, EDIT].concat(LEGACY_HANDLERS).indexOf(t.getHandlerFunction()) >= 0; })) fail('ML_UNREGISTERED_MONITOR_TRIGGER');
      var created = [];
      try {
        created.push(ScriptApp.newTrigger(TICK).timeBased().everyMinutes(5).create());
        if (settings.editTriggersEnabled) sourceIds.forEach(function (id) { created.push(ScriptApp.newTrigger(EDIT).forSpreadsheet(id).onEdit().create()); });
        writeJson('triggers', { ids: created.map(function (t) { return t.getUniqueId(); }), signature: sig,
          installedAt: Date.now(), owner: Session.getEffectiveUser().getEmail(), sourceIds: sourceIds });
      } catch (e) {
        created.forEach(function (t) { try { ScriptApp.deleteTrigger(t); } catch (ignored) {} });
        fail('ML_TRIGGER_INSTALL_FAILED');
      }
      MonitorScanControl.writeStatus('__monitor__', { status: 'PENDING', complete: false, checkedAt: Date.now(), code: 'ML_SCHEDULE_INSTALLED_SCAN_REQUIRED' });
      return { status: 'INSTALLED', triggerCount: created.length };
    });
  }
  function disable() {
    return locked(function () {
      var manifest = triggerManifest();
      if (!manifest) return { status: 'NOT_INSTALLED' };
      ownedVisible(manifest, ScriptApp.getProjectTriggers(), true).forEach(function (t) { ScriptApp.deleteTrigger(t); });
      props().deleteProperty(PREFIX + 'triggers');
      MonitorScanControl.writeStatus('__monitor__', { status: 'DISABLED', complete: false, checkedAt: Date.now(), code: 'ML_SCHEDULE_DISABLED' });
      return { status: 'DISABLED' };
    });
  }
  function showStatus() {
    return locked(function () {
      var now = Date.now(), settings = MonitorScanControl.settings(), assets = selectAssets();
      var schedule = scheduleState(assets, settings);
      var runner = readJson('runner', null);
      var runnerCurrent = runner && runner.completedAt && now - runner.completedAt <= 15 * 60000 && runner.status === 'COMPLETE';
      MonitorScanControl.writeStatus('__monitor__', { checkedAt: now,
        status: schedule === 'INSTALLED' && settings.emailEnabled && runnerCurrent ? 'HEALTHY' : 'UNKNOWN',
        complete: schedule === 'INSTALLED' && settings.emailEnabled && runnerCurrent,
        code: schedule !== 'INSTALLED' ? 'ML_SCHEDULE_NOT_VERIFIED' : !settings.emailEnabled ? 'ML_EMAIL_DISABLED' : !runnerCurrent ? 'ML_TIMER_OVERDUE_OR_FAILED' : 'ML_TIMER_VERIFIED' });
      var records = assets.map(function (a) {
        var state = readJson('state.' + a.id, {}), record = Object.assign({}, state);
        if (!state.checkedAt || now - state.checkedAt > Math.max(15, settings.pollMinutes * 2) * 60000 || state.mailFailed) {
          record.status = 'UNKNOWN'; record.complete = false;
          record.code = state.mailFailed ? 'ML_NOTIFICATION_FAILED' : 'ML_SCAN_OVERDUE';
        }
        var baseline = load('baseline.' + a.id);
        if (!baseline || baseline.binding !== binding(a)) { record.status = 'UNKNOWN'; record.complete = false; record.code = 'ML_BASELINE_REQUIRED'; }
        else if (state.baselineRevision !== baseline.revision) { record.status = 'UNKNOWN'; record.complete = false; record.code = 'ML_BASELINE_APPROVED_SCAN_REQUIRED'; }
        MonitorScanControl.writeStatus(a.id, record);
        return { asset: a.id, status: record.status || 'UNKNOWN', checkedAt: state.checkedAt || null };
      });
      return { version: VERSION, schedule: schedule, emailEnabled: settings.emailEnabled, assets: records, runner: runner };
    });
  }
  return { version: VERSION, setup: setup, discover: discover, approve: approve, scanNow: function () { return run(true); },
    tick: function () { return run(false); }, edited: edited, install: install, disable: disable, showStatus: showStatus };
})();
