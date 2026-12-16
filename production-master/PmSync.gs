/**
 * Production Master sync — fills COMPLETE, WRITTEN, APPROVED and TALENT on the
 * VIDEO and AUDIO tabs of the 2026 and 2027 MPG Production Masters from Asana.
 *
 *   COMPLETE  TV: date the spot's 'Edit - <ISCI>' subtask was checked off.
 *             Radio: date 'Upload to FTP' or 'Upload to Amplifi' was checked off.
 *   WRITTEN   ● once the request's 'Copywriting' subtask is checked off.
 *   APPROVED  ● once the request's 'Script Approval' subtask is checked off.
 *   TALENT    read from the spot's script (Google Doc attached to the request),
 *             'TALENT:' on TV scripts, 'ANNCR:' on radio scripts.
 *
 * Only blank cells are filled. Anything already typed in (na, N/A, a name, a date)
 * is left alone. Columns A–B come from IMPORTRANGE and are never touched.
 */

var PM = {
  SHEETS: [
    { name: '2026 MPG Production Master', id: '1XthFUs59IjxZknrfXaPnVfrrjMaXrqkplKRV0XhJ4_M' },
    { name: '2027 MPG Production Master', id: '12AsrHdX2_EYWwOH2KlgcuQT7NnSk7Xwe6C2woVmx7XY' }
  ],
  TABS: { VIDEO: 'TV', AUDIO: 'RADIO' },
  // Asana project gids by kind and year ('2026 - TV Projects', '2027 - Radio Projects', …).
  PROJECTS: {
    TV: { 2026: '1212388803064081', 2027: '1221239014838417' },
    RADIO: { 2026: '1212388803064087', 2027: '1221239014838420' }
  },
  RECENT_DAYS: 30,        // normal runs look at open requests and ones finished in the last 30 days
  TALENT_AFTER_APPROVAL: true, // read talent only once Script Approval is checked off
  TIME_BUDGET_MS: 4.5 * 60 * 1000,
  ASANA_BASE: 'https://app.asana.com/api/1.0'
};

/* ------------------------------ Menu & triggers ------------------------------ */

function onOpen() { pmAddMenu(); }

/** If this sheet's script already has an onOpen, call pmAddMenu() from it and delete the onOpen above. */
function pmAddMenu() {
  SpreadsheetApp.getUi().createMenu('Production Sync')
    .addItem('Sync from Asana now', 'pmMenuSync')
    .addItem('Full resync (all requests, incl. old)', 'pmMenuFullSync')
    .addSeparator()
    .addItem('Turn on auto-sync (every 30 min)', 'pmMenuTriggerOn')
    .addItem('Turn off auto-sync', 'pmMenuTriggerOff')
    .addItem('Set Asana token…', 'pmMenuSetToken')
    .addToUi();
}

function pmMenuSync() { pmToast_(pmSummary_(pmSync({ full: false }))); }

function pmMenuFullSync() {
  var r = pmSync({ full: true });
  pmToast_(pmSummary_(r) + (r.unfinished ? ' Not finished in one go: run Full resync again to continue.' : ''));
}

function pmMenuSetToken() {
  var ui = SpreadsheetApp.getUi();
  var r = ui.prompt('Asana personal access token', 'Asana → My Settings → Apps → Developer apps → Create token. Stored with the script, not in the sheet.', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  PropertiesService.getScriptProperties().setProperty('ASANA_TOKEN', r.getResponseText().trim());
  ui.alert('Saved.');
}

function pmMenuTriggerOn() {
  pmMenuTriggerOff(true);
  ScriptApp.newTrigger('pmScheduledSync').timeBased().everyMinutes(30).create();
  SpreadsheetApp.getUi().alert('Auto-sync is on. Both Production Masters update from Asana every 30 minutes.');
}

function pmMenuTriggerOff(silent) {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'pmScheduledSync') ScriptApp.deleteTrigger(t);
  });
  if (silent !== true) SpreadsheetApp.getUi().alert('Auto-sync is off.');
}

/** Runs from the time trigger. A full resync that didn't finish continues here. */
function pmScheduledSync() {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(1000)) return;
  try {
    var full = !!PropertiesService.getScriptProperties().getProperty('PM_FULL_CURSOR');
    var r = pmSync({ full: full });
    if (r.errors.length) console.warn(r.errors.join('\n'));
    console.log(pmSummary_(r));
  } finally { lock.releaseLock(); }
}

function pmToast_(msg) {
  try { SpreadsheetApp.getActive().toast(msg, 'Production Sync', 15); } catch (e) { console.log(msg); }
}

function pmSummary_(r) {
  var s = 'Updated ' + r.cells + ' cell(s) on ' + r.rows + ' row(s) from ' + r.tasks + ' Asana request(s).';
  if (r.unmatched) s += ' ' + r.unmatched + ' unfinished row(s) had no matching request.';
  if (r.errors.length) s += ' ' + r.errors.length + ' problem(s); see Executions log. First: ' + r.errors[0];
  return s;
}

/* ------------------------------------ Sync ----------------------------------- */

/**
 * opts.full: look at every request (not only open / recently finished ones).
 * Returns {cells, rows, tasks, unmatched, errors, unfinished}.
 */
function pmSync(opts) {
  opts = opts || {};
  var started = Date.now();
  var props = PropertiesService.getScriptProperties();
  var res = { cells: 0, rows: 0, tasks: 0, unmatched: 0, errors: [], unfinished: false };

  var index = pmBuildIndex_(opts.full);

  // 1. Every unfinished row on both sheets, grouped by the Asana request it belongs to.
  var work = {}, order = [];
  PM.SHEETS.forEach(function (book) {
    var ss;
    try { ss = SpreadsheetApp.openById(book.id); } catch (e) { res.errors.push('Could not open ' + book.name + ': ' + e.message); return; }
    var tz = ss.getSpreadsheetTimeZone();
    Object.keys(PM.TABS).forEach(function (tabName) {
      var kind = PM.TABS[tabName], sh = ss.getSheetByName(tabName);
      if (!sh || sh.getLastRow() < 2) return;
      var values = sh.getRange(1, 1, sh.getLastRow(), Math.min(sh.getLastColumn(), 26)).getValues();
      var cols = pmFindColumns(values);
      if (!cols || cols.isci < 0) { res.errors.push(book.name + ' / ' + tabName + ': could not find the ISCI or COMPLETE column.'); return; }
      for (var r = cols.headerRow + 1; r < values.length; r++) {
        var isci = pmParseIsci(values[r][cols.isci]);
        if (!isci) continue;
        var need = pmNeeds_(values[r], cols);
        if (!need.any) continue;
        var task = pmPickTask(index[kind][pmKey(isci.prefix, isci.job)], isci);
        if (!task) { res.unmatched++; continue; }
        if (!work[task.gid]) { work[task.gid] = { task: task, kind: kind, rows: [] }; order.push(task.gid); }
        work[task.gid].rows.push({ sheet: sh, tz: tz, row: r + 1, isci: isci, cols: cols, need: need });
      }
    });
  });

  // 2. A full resync picks up where the last run stopped.
  // The cursor is the gid of the first request not yet done; rows filled since then drop out of the list.
  var cursorKey = 'PM_FULL_CURSOR', start = 0;
  if (opts.full) start = Math.max(0, order.indexOf(String(props.getProperty(cursorKey) || '')));

  for (var i = start; i < order.length; i++) {
    if (Date.now() - started > PM.TIME_BUDGET_MS) {
      res.unfinished = true;
      if (opts.full) props.setProperty(cursorKey, order[i]);
      break;
    }
    var w = work[order[i]];
    try {
      var changed = pmFillFromTask_(w);
      res.tasks++;
      res.cells += changed.cells; res.rows += changed.rows;
    } catch (e) {
      res.errors.push(w.task.name + ': ' + e.message);
    }
  }
  if (opts.full && !res.unfinished) props.deleteProperty(cursorKey);
  return res;
}

/** Which of the four cells on this row are still blank. */
function pmNeeds_(row, cols) {
  function blank(c) { return c >= 0 && String(row[c] == null ? '' : row[c]).trim() === ''; }
  var n = { complete: blank(cols.complete), written: blank(cols.written), approved: blank(cols.approved), talent: blank(cols.talent) };
  n.any = n.complete || n.written || n.approved || n.talent;
  return n;
}

/** Reads one Asana request and fills the blank cells on its rows. */
function pmFillFromTask_(w) {
  var subs = pmAsanaGet_('/tasks/' + w.task.gid + '/subtasks', { opt_fields: 'name,completed,completed_at', limit: 100 }).data || [];
  var written = pmIsDone(pmFindSubtask(subs, /^copywriting\b/i));
  var approved = pmIsDone(pmFindSubtask(subs, /^script\s*approval\b/i));
  var docs = null, docLines = {}, out = { cells: 0, rows: 0 };

  w.rows.forEach(function (x) {
    var n = 0;
    if (x.need.written && written) { pmSet_(x, x.cols.written, PM_DOT); n++; }
    if (x.need.approved && approved) { pmSet_(x, x.cols.approved, PM_DOT); n++; }
    if (x.need.complete) {
      var at = pmCompletedAt(w.kind, subs, x.isci);
      if (at) { pmSetDate_(x, x.cols.complete, at); n++; }
    }
    if (x.need.talent && (approved || !PM.TALENT_AFTER_APPROVAL)) {
      if (docs === null) docs = pmScriptDocs_(w.task.gid);
      var talent = '';
      var ranked = pmRankScriptDocs(docs, x.isci);
      for (var d = 0; d < ranked.length && d < 4 && !talent; d++) {
        if (!(ranked[d].id in docLines)) docLines[ranked[d].id] = pmDocLines_(ranked[d].id);
        talent = pmTalentFromLines(docLines[ranked[d].id]);
      }
      if (talent) { pmSet_(x, x.cols.talent, talent); n++; }
    }
    if (n) { out.cells += n; out.rows++; }
  });
  return out;
}

// One cell at a time, so edits people make while the sync runs are never overwritten.
// Re-checks the cell is still blank just before writing.
function pmSet_(x, col, value) {
  var cell = x.sheet.getRange(x.row, col + 1);
  if (String(cell.getDisplayValue()).trim() !== '') return;
  cell.setValue(value);
}

function pmSetDate_(x, col, iso) {
  var cell = x.sheet.getRange(x.row, col + 1);
  if (String(cell.getDisplayValue()).trim() !== '') return;
  var ymd = Utilities.formatDate(new Date(iso), x.tz, 'yyyy-MM-dd').split('-');
  cell.setValue(new Date(Number(ymd[0]), Number(ymd[1]) - 1, Number(ymd[2]))).setNumberFormat('M/d/yyyy');
}

/* ----------------------------------- Asana ----------------------------------- */

function pmToken_() {
  var t = PropertiesService.getScriptProperties().getProperty('ASANA_TOKEN');
  if (!t) throw new Error('No Asana token. Use Production Sync > Set Asana token… first.');
  return String(t).trim();
}

function pmAsanaGet_(path, params) {
  var qs = params ? '?' + Object.keys(params).filter(function (k) { return params[k] != null; })
    .map(function (k) { return encodeURIComponent(k) + '=' + encodeURIComponent(params[k]); }).join('&') : '';
  for (var attempt = 0; attempt < 5; attempt++) {
    var res = UrlFetchApp.fetch(PM.ASANA_BASE + path + qs, {
      headers: { Authorization: 'Bearer ' + pmToken_() }, muteHttpExceptions: true
    });
    var code = res.getResponseCode();
    if (code === 429 || code >= 500) { Utilities.sleep(3000 * (attempt + 1)); continue; }
    if (code >= 300) throw new Error('Asana ' + code + ' on ' + path + ': ' + res.getContentText().slice(0, 200));
    return JSON.parse(res.getContentText());
  }
  throw new Error('Asana kept refusing ' + path + ' (rate limit). Try again in a few minutes.');
}

/**
 * Index of requests by job number: index.TV['COUN 1012'] = [{gid, name, created_at, yy, projectYear}].
 * Normal runs list only open requests and ones finished in the last RECENT_DAYS days.
 */
function pmBuildIndex_(full) {
  var index = { TV: {}, RADIO: {} };
  var since = full ? null : new Date(Date.now() - PM.RECENT_DAYS * 864e5).toISOString();
  Object.keys(PM.PROJECTS).forEach(function (kind) {
    Object.keys(PM.PROJECTS[kind]).forEach(function (year) {
      var offset = null;
      for (var page = 0; page < 60; page++) {
        var params = { opt_fields: 'name,created_at,completed', limit: 100, offset: offset };
        if (since) params.completed_since = since;
        var r = pmAsanaGet_('/projects/' + PM.PROJECTS[kind][year] + '/tasks', params);
        (r.data || []).forEach(function (t) {
          pmJobsInTaskName(t.name).forEach(function (j) {
            var k = pmKey(j.prefix, j.job);
            (index[kind][k] = index[kind][k] || []).push({ gid: t.gid, name: t.name, created_at: t.created_at, yy: j.yy, projectYear: Number(year) });
          });
        });
        offset = r.next_page && r.next_page.offset;
        if (!offset) break;
      }
    });
  });
  return index;
}

/** Google Docs attached to a request: [{id, name}]. */
function pmScriptDocs_(taskGid) {
  var att = pmAsanaGet_('/tasks/' + taskGid + '/attachments', { opt_fields: 'name,view_url' }).data || [];
  var out = [];
  att.forEach(function (a) {
    var m = /\/document\/d\/([\w-]{20,})/.exec(String(a.view_url || ''));
    if (m) out.push({ id: m[1], name: a.name });
  });
  return out;
}

/* ------------------------------------ Docs ----------------------------------- */

/** Every paragraph and table cell in the doc as separate lines ([] if it can't be opened). */
function pmDocLines_(docId) {
  var lines = [];
  try { pmCollect_(DocumentApp.openById(docId).getBody(), lines); } catch (e) { return []; }
  return lines;
}

function pmCollect_(el, lines) {
  var T = DocumentApp.ElementType, type = el.getType();
  if (type === T.PARAGRAPH || type === T.LIST_ITEM) {
    String(el.asText().getText()).split(/[\r\n\u000b]+/).forEach(function (s) { if (s.trim()) lines.push(s); });
    return;
  }
  if (type === T.TABLE_CELL) {
    // A cell can hold several labels on separate lines ('TALENT: …' then 'MUSIC: …').
    String(el.getText()).split(/[\r\n\u000b]+/).forEach(function (s) { if (s.trim()) lines.push(s); });
    return;
  }
  if (typeof el.getNumChildren === 'function') {
    for (var i = 0; i < el.getNumChildren(); i++) pmCollect_(el.getChild(i), lines);
  }
}
