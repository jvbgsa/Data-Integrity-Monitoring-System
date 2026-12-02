/** Coordinates read-only table scans, approved profiles, scheduling and developer alerts. */
var DIMSEngine = (function () {
  'use strict';
  var PREFIX = 'dims.v4.';
  var VERSION = '0.4.1';
  var STORE_HEADERS = ['Key', 'Revision', 'Part', 'Parts', 'Payload'];
  var TICK = 'DIMSTick', EDIT = 'DIMSEdited';
  var PART_SIZE = 35000, MAX_PARTS = 100, BUDGET_MS = 240000;

  function fail(code, hint) { var e = new Error('Data Integrity Monitoring System: ' + code + (hint ? '. ' + hint : '')); e.dimsCode = code; throw e; }
  function safeCode(e) {
    return DIMSMigration.normalizeCode(e);
  }
  function props() { return PropertiesService.getScriptProperties(); }
  function readJson(key, fallback) {
    var value = props().getProperty(PREFIX + key);
    if (!value) return fallback;
    try { return JSON.parse(value); } catch (e) { fail('DIMS_STATE_CORRUPT'); }
  }
  function writeJson(key, value) {
    var text = JSON.stringify(value);
    if (text.length > 7000) fail('DIMS_STATE_LIMIT');
    props().setProperty(PREFIX + key, text);
    if (props().getProperty(PREFIX + key) !== text) fail('DIMS_STATE_WRITE_UNVERIFIED');
  }
  function hash(text) {
    return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, text, Utilities.Charset.UTF_8)
      .map(function (b) { return ('0' + ((b + 256) % 256).toString(16)).slice(-2); }).join('');
  }
  function locked(fn) {
    var lock = LockService.getScriptLock();
    if (!lock.tryLock(1000)) fail('DIMS_MONITOR_BUSY');
    try {
      DIMSMigration.run();
      return fn();
    } catch (e) {
      if (e && e.dimsCode && safeCode(e) === e.dimsCode) throw e;
      fail(safeCode(e));
    } finally { lock.releaseLock(); }
  }
  function blank(v) { return v === null || v === undefined || (typeof v === 'string' && !v.trim()); }
  function binding(a) {
    return hash(JSON.stringify([a.spreadsheetId, a.sheet, a.headerRow, a.dataRow]));
  }
  function selectAssets(assetId, includeDisabled) {
    if (assetId) return [DIMSControl.asset(assetId, { includeDisabled: includeDisabled === true })];
    return DIMSControl.assets(includeDisabled === true);
  }
  /** Drafts do not generate incidents. Previously approved but redirected assets still do. */
  function activeAssets() {
    var scan = [], coverage = [], pending = [];
    selectAssets().forEach(function (a) {
      var baseline;
      try { baseline = load('baseline.' + a.id); }
      catch (e) { scan.push(a); coverage.push(a); return; }
      if (!baseline) { pending.push(a); return; }
      scan.push(a);
      if (baseline.binding === binding(a)) coverage.push(a);
    });
    return { scan: scan, coverage: coverage, pending: pending };
  }

  function storeSheet() {
    var s = DIMSControl.table('Store');
    if (!s || JSON.stringify(s.getRange(4, 1, 1, 5).getValues()[0]) !== JSON.stringify(STORE_HEADERS)) fail('DIMS_STORE_UNAVAILABLE');
    return s;
  }
  function storeRows(s) {
    return s.getLastRow() < 5 ? [] : s.getRange(5, 1, s.getLastRow() - 4, 5).getValues();
  }
  function decodeRows(rows, key, pointer) {
    if (!pointer || !Number.isInteger(pointer.parts) || pointer.parts < 1 || pointer.parts > MAX_PARTS ||
        typeof pointer.revision !== 'string' || !/^[a-f0-9]{64}$/.test(pointer.sha || '')) fail('DIMS_STORE_CORRUPT');
    var parts = new Array(pointer.parts);
    rows.forEach(function (r) {
      if (r[0] !== key || r[1] !== pointer.revision) return;
      var n = Number(r[2]);
      if (!Number.isInteger(n) || n < 1 || n > pointer.parts || Number(r[3]) !== pointer.parts ||
          typeof r[4] !== 'string' || parts[n - 1] !== undefined) fail('DIMS_STORE_CORRUPT');
      parts[n - 1] = r[4];
    });
    for (var i = 0; i < parts.length; i++) if (parts[i] === undefined) fail('DIMS_STORE_INCOMPLETE');
    var encoded = parts.join('');
    if (hash(encoded) !== pointer.sha) fail('DIMS_STORE_CORRUPT');
    try {
      return JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(encoded)).getDataAsString('UTF-8'));
    } catch (e) { fail('DIMS_STORE_CORRUPT'); }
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
    if (!parts || parts > MAX_PARTS) fail('DIMS_SNAPSHOT_LIMIT');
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
    if (book.getId() === DIMSControl.book().getId()) fail('DIMS_CONTROL_CANNOT_BE_SOURCE');
    var sheet = book.getSheetByName(a.sheet);
    if (!sheet) fail('DIMS_SOURCE_TAB_MISSING');
    var width = sheet.getLastColumn(), last = sheet.getLastRow();
    var height = Math.max(0, last - a.dataRow + 1);
    if (width < 1 || last < a.headerRow) fail('DIMS_SOURCE_HEADER_MISSING');
    if (width > a.maxColumns || height > a.maxRows || width * (height + a.dataRow - 1) > a.maxCells) fail('DIMS_SCAN_LIMIT_EXCEEDED');
    var headers = sheet.getRange(a.headerRow, 1, 1, width).getValues()[0].map(function (v) { return String(v === null ? '' : v).trim(); });
    var range = height ? sheet.getRange(a.dataRow, 1, height, width) : null;
    var values = range ? range.getValues() : [];
    // Google's R1C1 API uses null for cells without a formula (A1 uses '').
    var formulas = range ? range.getFormulasR1C1().map(function (row) { return row.map(function (f) { return f === null ? '' : f; }); }) : [];
    var leading = a.dataRow > 1 ? sheet.getRange(1, 1, a.dataRow - 1, width).getFormulasR1C1() : [];
    // Dimension/header changes during separate service reads are incomplete coverage.
    if (sheet.getLastRow() !== last || sheet.getLastColumn() !== width ||
        JSON.stringify(sheet.getRange(a.headerRow, 1, 1, width).getValues()[0].map(function (v) { return String(v === null ? '' : v).trim(); })) !== JSON.stringify(headers)) fail('DIMS_SOURCE_CHANGED_DURING_SCAN');
    var p = DIMSProfile.profile({ headers: headers, rows: values, formulas: formulas, complete: true }, rules);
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
    if (!baseline) return { result: unavailable('DIMS_BASELINE_REQUIRED'), profile: null };
    if (baseline.binding !== binding(a)) return { result: unavailable('DIMS_ASSET_CONFIG_CHANGED'), profile: null };
    var p = capture(a, baseline.rules);
    var r = DIMSProfile.compare(baseline, p);
    var recent = load('healthy.' + a.id);
    if (recent && recent.binding === baseline.binding && recent.baselineRevision === baseline.revision) r = combine(r, DIMSProfile.compare({ profile: recent.profile, rules: baseline.rules, approvedAt: baseline.approvedAt, revision: baseline.revision }, p));
    if (a.refreshCell) {
      var now = Date.now(), stamp = p.refreshSuccessAt;
      if (!Number.isFinite(stamp) || stamp > now + 300000) r = combine(r, unavailable('DIMS_REFRESH_TIMESTAMP_INVALID'));
      else if (now - stamp > a.refreshMaxHours * 3600000) r = combine(r, { status: 'CRITICAL', complete: true, issues: [{ code: 'DIMS_REFRESH_OVERDUE', severity: 'CRITICAL' }] });
    }
    return { result: r, profile: p, baseline: baseline };
  }
  function signature(result) {
    return hash(JSON.stringify([result.status, result.issues.map(function (i) { return [i.code, i.column || '', i.severity]; }).sort()]));
  }
  function recipients(a, settings) {
    // DIMSControl resolves default recipients when the asset override is blank.
    return Array.from(new Set([a.ownerEmail].concat(a.recipients || []).filter(Boolean)));
  }
  function send(a, settings, result, recovery, observation) {
    var to = recipients(a, settings);
    if (!to.length || MailApp.getRemainingDailyQuota() < to.length) fail('DIMS_EMAIL_QUOTA_OR_RECIPIENTS');
    var lines = ['Data Integrity Monitoring System ' + VERSION, 'Asset: ' + a.id, 'Status: ' + result.status,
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
    lines.push('', 'No source rows or cell values are included in this email.', 'Review: ' + DIMSControl.book().getUrl());
    MailApp.sendEmail({ to: to.join(','), subject: '[DIMS] ' + a.id + ' ' + (recovery ? 'RECOVERED' : result.status), body: lines.join('\n') });
  }
  /** Confirm consecutive nonhealthy scans, deduplicate findings, and send one healthy recovery. */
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
    DIMSControl.writeStatus(a.id, state);
    if (old.signature !== sig) DIMSControl.appendHistory(Object.assign({ assetId: a.id }, state));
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
          state.mailFailed = true; state.code = 'DIMS_NOTIFICATION_FAILED';
          delete state.dirtyObserved; writeJson('state.' + a.id, state);
          DIMSControl.writeStatus(a.id, Object.assign({}, state, { status: 'UNKNOWN', complete: false }));
          fail('DIMS_NOTIFICATION_FAILED');
        }
        var dirty = state.dirtyObserved; delete state.dirtyObserved;
        writeJson('state.' + a.id, state); state.dirtyObserved = dirty;
      }
    }
    return state;
  }

  /** The five-minute worker selects edits, confirmations and due full scans; it does not rescan every table each tick. */
  function run(force) {
    return locked(function () {
      var start = Date.now(), settings = DIMSControl.settings(), groups = activeAssets(), assets = groups.scan;
      writeJson('runner', { startedAt: start, status: 'RUNNING' });
      groups.pending.forEach(function (a) {
        DIMSControl.writeStatus(a.id, { status: 'PENDING', complete: false, checkedAt: Date.now(), code: 'DIMS_APPROVAL_REQUIRED' });
      });
      var coverageFailed = false;
      if (triggerManifest() && scheduleState(groups.coverage, settings) !== 'UPGRADE_REQUIRED') {
        try { reconcile(groups.coverage, settings, false, false); } catch (e) { coverageFailed = true; }
      }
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
      var failed = coverageFailed;
      for (var n = 0; n < assets.length; n++) {
        var a = assets[n]; if (!selected[a.id]) continue;
        if (Date.now() - start >= BUDGET_MS) {
          var overdue = Object.assign({}, readJson('state.' + a.id, {}), { status: 'UNKNOWN', complete: false, deferred: true, lastAttemptAt: Date.now(), code: 'DIMS_RUN_BUDGET_EXCEEDED', issueCodes: ['DIMS_RUN_BUDGET_EXCEEDED'] });
          writeJson('state.' + a.id, overdue);
          DIMSControl.writeStatus(a.id, overdue); failed = true; continue;
        }
        try {
          var state = process(a, settings); delete state.dirtyObserved;
          outcomes.push({ asset: a.id, status: state.status, rows: state.rows, columns: state.columns });
        } catch (e) {
          failed = true;
          DIMSControl.writeStatus(a.id, { status: 'UNKNOWN', complete: false, checkedAt: Date.now(), code: safeCode(e) });
        }
      }
      // Clear only the token this pass observed and only if no table was skipped.
      Object.keys(tokens).forEach(function (sourceId) {
        var allScanned = assets.filter(function (a) { return a.spreadsheetId === sourceId; }).every(function (a) { return outcomes.some(function (o) { return o.asset === a.id; }); });
        if (allScanned && tokens[sourceId] && props().getProperty(PREFIX + 'dirty.' + sourceId) === tokens[sourceId]) props().deleteProperty(PREFIX + 'dirty.' + sourceId);
      });
      writeJson('runner', { startedAt: start, completedAt: Date.now(), status: failed ? 'UNKNOWN' : 'COMPLETE', assetsScanned: outcomes.length });
      var schedule = scheduleState(groups.coverage, settings);
      DIMSControl.writeStatus('__monitor__', { status: failed || schedule !== 'INSTALLED' || !settings.emailEnabled ? 'UNKNOWN' : 'HEALTHY',
        complete: !failed && schedule === 'INSTALLED' && settings.emailEnabled, checkedAt: Date.now(),
        code: failed ? 'DIMS_RUN_INCOMPLETE' : schedule !== 'INSTALLED' ? 'DIMS_SCHEDULE_NOT_VERIFIED' : !settings.emailEnabled ? 'DIMS_EMAIL_DISABLED' : 'DIMS_RUN_COMPLETE' });
      if (failed) fail('DIMS_RUN_INCOMPLETE');
      return outcomes;
    });
  }
  function setup() {
    return locked(function () {
      var result = DIMSControl.create(), manifest = triggerManifest();
      if (manifest) {
        var currentUser = '';
        try { currentUser = Session.getEffectiveUser().getEmail(); } catch (ignored) {}
        if (!currentUser || manifest.owner && manifest.owner.toLowerCase() !== currentUser.toLowerCase()) {
          result.schedule = 'OPERATIONAL_OWNER_UPGRADE_REQUIRED';
        } else {
          try {
            ownedVisible(manifest, ScriptApp.getProjectTriggers());
            var reconciled = reconcile(activeAssets().coverage, DIMSControl.settings(), false, false);
            result.schedule = reconciled.status;
          } catch (e) {
            if (safeCode(e) === 'DIMS_TRIGGER_OWNER_OR_STATE_MISMATCH') result.schedule = 'OPERATIONAL_OWNER_UPGRADE_REQUIRED';
            else throw e;
          }
        }
      }
      return result;
    });
  }
  /** No argument discovers only unapproved assets. An explicit selection may refresh a disabled or existing asset's draft. */
  function discover(assetId) {
    return locked(function () {
      var assets = selectAssets(assetId, true).filter(function (a) { return assetId || !load('baseline.' + a.id); });
      return assets.map(function (a) {
        var p = capture(a), revision = Utilities.getUuid();
        save('candidate.' + a.id, { profile: p, revision: revision, binding: binding(a), discoveredAt: Date.now() });
        DIMSControl.writeReview(a, p, revision);
        DIMSControl.writeStatus(a.id, { status: 'UNKNOWN', complete: false, checkedAt: Date.now(), rows: p.rowCount, columns: p.columnCount, code: 'DIMS_REVIEW_REQUIRED' });
        return { asset: a.id, columns: p.columnCount, rows: p.rowCount, status: 'REVIEW_REQUIRED' };
      });
    });
  }
  /** Aggregate diagnostics only; never serialize the frame, formulas or markers. */
  function rejectApproval(a, p, rules, checked, reasonCode) {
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
    fail(reasonCode || 'DIMS_APPROVAL_REQUIRES_VALID_CURRENT_DATA', report.status + ': ' + (brief || 'APPROVAL_CHECK_UNAVAILABLE') + '. See the execution log for aggregate findings.');
  }
  /** Approve reviewed new assets owned by this user; explicit selection permits intentional baseline replacement. */
  function approve(assetId) {
    return locked(function () {
      var who = Session.getEffectiveUser().getEmail();
      if (!who) fail('DIMS_APPROVER_IDENTITY_UNAVAILABLE');
      var owned = selectAssets(assetId, true).filter(function (a) {
        return a.ownerEmail.toLowerCase() === who.toLowerCase() && (assetId || !load('baseline.' + a.id));
      });
      if (assetId && !owned.length) fail('DIMS_ASSET_OWNER_MUST_APPROVE');
      if (!assetId) owned = owned.filter(function (a) {
        var candidate = load('candidate.' + a.id);
        if (!candidate) return false;
        try { DIMSControl.readApproval(a.id, candidate.revision, candidate.profile); return true; }
        catch (e) { if (safeCode(e) === 'DIMS_REVIEW_NOT_APPROVED') return false; throw e; }
      });
      return owned.map(function (a) {
        var candidate = load('candidate.' + a.id);
        if (!candidate || candidate.binding !== binding(a)) fail('DIMS_DISCOVER_FIRST');
        var rules = DIMSControl.readApproval(a.id, candidate.revision, candidate.profile);
        var p = capture(a, rules), checked = DIMSProfile.compare({ profile: candidate.profile, rules: rules, approvedAt: candidate.discoveredAt, revision: candidate.revision }, p);
        // A changed candidate or failing rule cannot be blessed by an old review.
        if (checked.status !== 'HEALTHY') rejectApproval(a, p, rules, checked);
        if (!p.rowCount) fail('DIMS_EMPTY_BASELINE_NOT_ALLOWED');
        var baseline = { profile: p, rules: rules, binding: candidate.binding, approvedAt: Date.now(), approvedBy: who, revision: Utilities.getUuid() };
        // Preserve an already notified incident until a real healthy scan sends recovery.
        var old = readJson('state.' + a.id, {});
        writeJson('state.' + a.id, Object.assign({}, old, { checkedAt: 0, consecutive: 0 }));
        save('baseline.' + a.id, baseline);
        DIMSControl.appendHistory({ assetId: a.id, status: 'PENDING', issueCodes: ['DIMS_BASELINE_APPROVED'], checkedAt: Date.now(), rows: p.rowCount, columns: p.columnCount, revision: baseline.revision });
        DIMSControl.writeStatus(a.id, { status: 'UNKNOWN', complete: false, checkedAt: Date.now(), rows: p.rowCount, columns: p.columnCount, code: 'DIMS_BASELINE_APPROVED_SCAN_REQUIRED' });
        return { asset: a.id, status: 'APPROVED' };
      });
    });
  }
  function edited(e) {
    if (!e || !e.source || typeof e.source.getId !== 'function') return;
    /** Complete the one-time upgrade before writing a new-namespace dirty token. */
    if (!readJson('migrationComplete', false)) locked(function () {});
    /** No source reads, table scans or mail in edit handlers. */
    props().setProperty(PREFIX + 'dirty.' + e.source.getId(), String(Date.now()));
  }
  function triggerManifest() { return readJson('triggers', null); }
  function scheduleSignature(assets, settings) {
    return hash(JSON.stringify([Array.from(new Set(assets.map(function (a) { return a.spreadsheetId; }))).sort(), settings.editTriggersEnabled]));
  }
  function legacyHandlers() { return DIMSMigration.legacyHandlers(); }
  function handlers() { return [TICK, EDIT].concat(legacyHandlers()); }
  function operator() {
    var user = Session.getEffectiveUser().getEmail();
    if (!user) fail('DIMS_OPERATIONAL_OWNER_IDENTITY_REQUIRED');
    return user;
  }
  function checkOperator(manifest) {
    var user = operator();
    if (manifest && manifest.owner && manifest.owner.toLowerCase() !== user.toLowerCase()) fail('DIMS_OPERATIONAL_OWNER_REQUIRED');
    return user;
  }
  /** Active IDs must be visible to this owner. Retired IDs are cleanup receipts only. */
  function ownedVisible(manifest, triggers) {
    if (!manifest || !Array.isArray(manifest.ids) || !manifest.ids.length ||
        manifest.ids.some(function (id) { return typeof id !== 'string' || !id.trim(); }) ||
        new Set(manifest.ids).size !== manifest.ids.length ||
        (manifest.retiredIds !== undefined && (!Array.isArray(manifest.retiredIds) ||
          manifest.retiredIds.some(function (id) { return typeof id !== 'string' || !id; }) ||
          new Set(manifest.retiredIds).size !== manifest.retiredIds.length ||
          manifest.retiredIds.some(function (id) { return manifest.ids.indexOf(id) >= 0; })))) fail('DIMS_TRIGGER_STATE_INVALID');
    checkOperator(manifest);
    var owned = triggers.filter(function (t) { return manifest.ids.indexOf(t.getUniqueId()) >= 0; });
    if (owned.length !== manifest.ids.length || owned.some(function (t) { return handlers().indexOf(t.getHandlerFunction()) < 0; })) fail('DIMS_TRIGGER_OWNER_OR_STATE_MISMATCH');
    if (owned.filter(function (t) { return t.getHandlerFunction() === TICK || DIMSMigration.isLegacyTimer(t.getHandlerFunction()); }).length !== 1) fail('DIMS_TRIGGER_STATE_INVALID');
    return owned;
  }
  function sourceOf(trigger) {
    var source = trigger.getTriggerSourceId();
    if (typeof source !== 'string' || !source) fail('DIMS_TRIGGER_SOURCE_UNAVAILABLE');
    return source;
  }
  function scheduleState(assets, settings) {
    var manifest = triggerManifest();
    if (!manifest) return 'NOT_INSTALLED';
    try {
      var visible = ownedVisible(manifest, ScriptApp.getProjectTriggers());
      if (visible.some(function (t) { return legacyHandlers().indexOf(t.getHandlerFunction()) >= 0; })) return 'UPGRADE_REQUIRED';
      if (settings.editTriggersEnabled && assets.some(function (a) {
        return !visible.some(function (t) { return t.getHandlerFunction() === EDIT && sourceOf(t) === a.spreadsheetId; });
      })) return 'COVERAGE_PENDING';
      return 'INSTALLED';
    } catch (e) { return 'UNKNOWN'; }
  }
  /** Delete only saved cleanup IDs; never infer ownership from a handler name. */
  function cleanupRetired(manifest) {
    if (!manifest || !(manifest.retiredIds || []).length) return manifest;
    checkOperator(manifest);
    var visible = ScriptApp.getProjectTriggers(), keep = [];
    manifest.retiredIds.forEach(function (id) {
      var trigger = visible.filter(function (t) { return t.getUniqueId() === id; })[0];
      if (!trigger) return;
      if (handlers().indexOf(trigger.getHandlerFunction()) < 0) { keep.push(id); return; }
      try { ScriptApp.deleteTrigger(trigger); } catch (e) { keep.push(id); }
    });
    var cleaned = Object.assign({}, manifest, { retiredIds: keep });
    writeJson('triggers', cleaned);
    return cleaned;
  }
  /** Keep the timer and existing source IDs; stage new coverage before retiring old IDs. */
  function reconcile(assets, settings, start, deferCleanup) {
    var old = triggerManifest(), visible = ScriptApp.getProjectTriggers(), user = checkOperator(old);
    var owned = old ? ownedVisible(old, visible) : [];
    var recorded = old ? old.ids.concat(old.retiredIds || []) : [];
    if (visible.some(function (t) { return handlers().indexOf(t.getHandlerFunction()) >= 0 && recorded.indexOf(t.getUniqueId()) < 0; })) fail('DIMS_UNREGISTERED_MONITOR_TRIGGER');
    if (!old && !start) return { status: 'NOT_INSTALLED', manifest: null, previous: null, created: [] };
    var created = [], active = [], needed = settings.editTriggersEnabled ? Array.from(new Set(assets.map(function (a) { return a.spreadsheetId; }))).sort() : [];
    try {
      var timer = owned.filter(function (t) { return t.getHandlerFunction() === TICK; })[0];
      if (!timer) { timer = ScriptApp.newTrigger(TICK).timeBased().everyMinutes(5).create(); created.push(timer); }
      active.push(timer);
      needed.forEach(function (id) {
        var trigger = owned.filter(function (t) { return t.getHandlerFunction() === EDIT && sourceOf(t) === id; })[0];
        if (!trigger) { trigger = ScriptApp.newTrigger(EDIT).forSpreadsheet(id).onEdit().create(); created.push(trigger); }
        active.push(trigger);
      });
      var ids = active.map(function (t) { return t.getUniqueId(); });
      var retired = recorded.filter(function (id) { return ids.indexOf(id) < 0; });
      var manifest = { ids: ids, retiredIds: Array.from(new Set(retired)), signature: scheduleSignature(assets, settings),
        installedAt: old && old.installedAt || Date.now(), owner: user, sourceIds: needed };
      writeJson('triggers', manifest);
      if (!deferCleanup) { try { manifest = cleanupRetired(manifest); } catch (ignored) {} }
      return { status: old ? (created.length ? 'UPDATED' : 'ALREADY_INSTALLED') : 'INSTALLED', manifest: manifest, previous: old, created: created };
    } catch (e) {
      if (old) {
        try { rollbackCoverage({ previous: old, manifest: manifest || {}, created: created }); }
        catch (ignored) {
          if (props().getProperty(PREFIX + 'triggers') === JSON.stringify(old)) created.forEach(function (t) { try { ScriptApp.deleteTrigger(t); } catch (ignoreDelete) {} });
        }
      } else {
        created.forEach(function (t) { try { ScriptApp.deleteTrigger(t); } catch (ignored) {} });
        try { props().deleteProperty(PREFIX + 'triggers'); } catch (ignored) {}
      }
      fail('DIMS_TRIGGER_INSTALL_FAILED');
    }
  }
  /** Save a cleanup receipt before rolling back newly staged coverage. */
  function rollbackCoverage(receipt) {
    if (!receipt || !receipt.manifest || !receipt.previous) return;
    var restored = Object.assign({}, receipt.previous, { retiredIds: Array.from(new Set((receipt.previous.retiredIds || []).concat(receipt.created.map(function (t) { return t.getUniqueId(); })))) });
    writeJson('triggers', restored);
    cleanupRetired(restored);
  }
  function install() {
    return locked(function () {
      var settings = DIMSControl.settings(), assets = activeAssets();
      if (!settings.emailEnabled) fail('DIMS_ENABLE_EMAIL_FIRST');
      if (!assets.coverage.length) fail('DIMS_NO_ACTIVE_APPROVED_ASSETS');
      assets.coverage.forEach(function (a) { if (!recipients(a, settings).length) fail('DIMS_RECIPIENT_REQUIRED'); });
      var result = reconcile(assets.coverage, settings, true, false);
      DIMSControl.writeStatus('__monitor__', { status: 'PENDING', complete: false, checkedAt: Date.now(), code: 'DIMS_SCHEDULE_INSTALLED_SCAN_REQUIRED' });
      return { status: result.status, triggerCount: result.manifest.ids.length };
    });
  }
  /** Add coverage before enabling a reviewed table; this operation never starts a new timer. */
  function activate(assetId) {
    return locked(function () {
      if (!assetId) fail('DIMS_SELECT_ASSET_FIRST');
      var manifest = triggerManifest(); checkOperator(manifest);
      if (manifest) ownedVisible(manifest, ScriptApp.getProjectTriggers());
      var a = DIMSControl.asset(assetId, { includeDisabled: true }), baseline = load('baseline.' + a.id);
      if (!baseline || baseline.binding !== binding(a)) fail('DIMS_APPROVE_ASSET_FIRST');
      var item = inspect(a);
      if (item.result.status !== 'HEALTHY') rejectApproval(a, item.profile, baseline.rules, item.result, 'DIMS_ACTIVATION_REQUIRES_HEALTHY_CURRENT_DATA');
      var settings = DIMSControl.settings(), assets = activeAssets().coverage.filter(function (v) { return v.id !== a.id; }).concat([a]);
      var receipt = reconcile(assets, settings, false, true);
      try { DIMSControl.setAssetEnabled(a.id, true); }
      catch (e) {
        if (safeCode(e) === 'DIMS_ASSET_ACTIVATION_ROLLBACK_FAILED') fail('DIMS_ASSET_ENABLE_STATE_UNKNOWN');
        try { DIMSControl.setAssetEnabled(a.id, a.enabled === true); }
        catch (restoreError) { fail('DIMS_ASSET_ENABLE_STATE_UNKNOWN'); }
        try { rollbackCoverage(receipt); } catch (ignored) {}
        fail('DIMS_ASSET_ENABLE_FAILED');
      }
      if (receipt.manifest) { try { cleanupRetired(receipt.manifest); } catch (ignored) {} }
      DIMSControl.writeStatus(a.id, { status: 'PENDING', complete: false, checkedAt: Date.now(), code: 'DIMS_ACTIVATED_SCAN_REQUIRED' });
      return { asset: a.id, status: 'ENABLED', schedule: receipt.manifest ? 'INSTALLED' : 'NOT_INSTALLED' };
    });
  }
  /** One asset can be disabled without stopping the shared timer. */
  function deactivate(assetId) {
    return locked(function () {
      if (!assetId) fail('DIMS_SELECT_ASSET_FIRST');
      var manifest = triggerManifest(); checkOperator(manifest);
      if (manifest) ownedVisible(manifest, ScriptApp.getProjectTriggers());
      var a = DIMSControl.asset(assetId, { includeDisabled: true });
      DIMSControl.setAssetEnabled(a.id, false);
      var cleanup = 'COMPLETE';
      try { reconcile(activeAssets().coverage, DIMSControl.settings(), false, false); } catch (e) { cleanup = 'PENDING'; }
      DIMSControl.writeStatus(a.id, { status: 'DISABLED', complete: false, checkedAt: Date.now(), code: cleanup === 'COMPLETE' ? 'DIMS_ASSET_DISABLED' : 'DIMS_DISABLED_TRIGGER_CLEANUP_PENDING' });
      return { asset: a.id, status: 'DISABLED', cleanup: cleanup };
    });
  }
  function disable() {
    return locked(function () {
      var manifest = triggerManifest();
      if (!manifest) return { status: 'NOT_INSTALLED' };
      var all = ScriptApp.getProjectTriggers();
      ownedVisible(manifest, all).forEach(function (t) { ScriptApp.deleteTrigger(t); });
      (manifest.retiredIds || []).forEach(function (id) {
        var trigger = all.filter(function (t) { return t.getUniqueId() === id && handlers().indexOf(t.getHandlerFunction()) >= 0; })[0];
        if (trigger) ScriptApp.deleteTrigger(trigger);
      });
      props().deleteProperty(PREFIX + 'triggers');
      DIMSControl.writeStatus('__monitor__', { status: 'DISABLED', complete: false, checkedAt: Date.now(), code: 'DIMS_SCHEDULE_DISABLED' });
      return { status: 'DISABLED' };
    });
  }
  function showStatus() {
    return locked(function () {
      var now = Date.now(), settings = DIMSControl.settings(), groups = activeAssets(), assets = groups.scan;
      groups.pending.forEach(function (a) { DIMSControl.writeStatus(a.id, { status: 'PENDING', complete: false, checkedAt: now, code: 'DIMS_APPROVAL_REQUIRED' }); });
      var schedule = scheduleState(groups.coverage, settings);
      var runner = readJson('runner', null);
      var runnerCurrent = runner && runner.completedAt && now - runner.completedAt <= 15 * 60000 && runner.status === 'COMPLETE';
      DIMSControl.writeStatus('__monitor__', { checkedAt: now,
        status: schedule === 'INSTALLED' && settings.emailEnabled && runnerCurrent ? 'HEALTHY' : 'UNKNOWN',
        complete: schedule === 'INSTALLED' && settings.emailEnabled && runnerCurrent,
        code: schedule !== 'INSTALLED' ? 'DIMS_SCHEDULE_NOT_VERIFIED' : !settings.emailEnabled ? 'DIMS_EMAIL_DISABLED' : !runnerCurrent ? 'DIMS_TIMER_OVERDUE_OR_FAILED' : 'DIMS_TIMER_VERIFIED' });
      var records = assets.map(function (a) {
        var state = {}, record;
        try {
          state = readJson('state.' + a.id, {}); record = Object.assign({}, state);
          if (!state.checkedAt || now - state.checkedAt > Math.max(15, settings.pollMinutes * 2) * 60000 || state.mailFailed) {
            record.status = 'UNKNOWN'; record.complete = false;
            record.code = state.mailFailed ? 'DIMS_NOTIFICATION_FAILED' : 'DIMS_SCAN_OVERDUE';
          }
          var baseline = load('baseline.' + a.id);
          if (!baseline || baseline.binding !== binding(a)) { record.status = 'UNKNOWN'; record.complete = false; record.code = 'DIMS_BASELINE_REQUIRED'; }
          else if (state.baselineRevision !== baseline.revision) { record.status = 'UNKNOWN'; record.complete = false; record.code = 'DIMS_BASELINE_APPROVED_SCAN_REQUIRED'; }
        } catch (e) {
          record = { status: 'UNKNOWN', complete: false, code: safeCode(e) };
        }
        DIMSControl.writeStatus(a.id, record);
        return { asset: a.id, status: record.status || 'UNKNOWN', checkedAt: state.checkedAt || null };
      });
      groups.pending.forEach(function (a) { records.push({ asset: a.id, status: 'PENDING', checkedAt: null }); });
      return { version: VERSION, schedule: schedule, emailEnabled: settings.emailEnabled, assets: records, runner: runner };
    });
  }
  return { version: VERSION, setup: setup, discover: discover, approve: approve, activate: activate, deactivate: deactivate,
    scanNow: function () { return run(true); }, tick: function () { return run(false); }, edited: edited, install: install, disable: disable, showStatus: showStatus };
})();
