/**
 * Production Master sync — fills COMPLETE, WRITTEN, APPROVED and TALENT on the
 * VIDEO and AUDIO tabs of the 2026 and 2027 MPG Production Masters from Asana.
 *
 *   COMPLETE  TV: date the spot's 'Edit - <ISCI>' subtask was checked off.
 *             Radio: date 'Upload to FTP', 'Upload to Amplifi' or 'Upload to Dropbox' was checked off.
 *   WRITTEN   ● once the request's 'Copywriting' subtask is checked off.
 *   APPROVED  ● once the request's 'Script Approval' subtask is checked off.
 *   TALENT    read from the spot's script (Google Doc attached to the request),
 *             'TALENT:' on TV scripts, 'ANNCR:' on radio scripts.
 *
 * Blank cells are filled; text already typed in (na, N/A, a name) is left alone.
 * COMPLETE is the exception for dates: a planned date typed in ahead of time is
 * replaced with the real date once the Edit / Upload subtask is checked off.
 * Columns A–B come from IMPORTRANGE and are never touched.
 *
 * Every run rewrites the 'Sync Report' tab on the newest Production Master: each
 * row still missing something, and why (e.g. 'Edit not checked off in Asana yet').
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
  REPORT_TAB: 'Sync Report',
  RECENT_DAYS: 30,        // normal runs look at open requests and ones finished in the last 30 days
  TALENT_AFTER_APPROVAL: false, // true = read talent only once Script Approval is checked off
  TIME_BUDGET_MS: 4.5 * 60 * 1000,
  DOC_CACHE_MINUTES: 120, // a script is re-read at most this often (talent edits show up within this time)
  FETCH_BATCH: 25,        // Asana requests read in parallel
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
    .addSeparator()
    .addItem('Set up row colors (TV + Radio)', 'pmMenuRowColors')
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
  if (r.asana) s += ' Checked off ' + r.asana + ' subtask(s) in Asana from the sheet.';
  if (r.asanaOff) s += ' Unchecked ' + r.asanaOff + ' subtask(s) in Asana (cleared on the sheet).';
  if (r.unmatched) s += ' ' + r.unmatched + ' unfinished row(s) had no matching request.';
  s += ' See the ' + PM.REPORT_TAB + ' tab for rows still waiting and why.';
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
  var res = { cells: 0, rows: 0, tasks: 0, unmatched: 0, asana: 0, asanaOff: 0, errors: [], unfinished: false };
  var report = []; // [sheet name, tab, row, ISCI, request, what's missing and why]

  var index = pmBuildIndex_(opts.full);
  try { pmMemLoad_(); } catch (e) { pmMem_ = null; res.errors.push('Could not open the ' + PM_MEM_TAB + ' tab (unchecking is paused): ' + e.message); }

  // 1. Every unfinished row on both sheets, grouped by the Asana request it belongs to.
  var work = {}, order = [], stamps = []; // stamps: tabs that get a 'Last sync' line
  PM.SHEETS.forEach(function (book, bookIdx) {
    var newest = bookIdx === PM.SHEETS.length - 1;
    var ss;
    try { ss = SpreadsheetApp.openById(book.id); } catch (e) { res.errors.push('Could not open ' + book.name + ': ' + e.message); return; }
    var tz = ss.getSpreadsheetTimeZone();
    Object.keys(PM.TABS).forEach(function (tabName) {
      var kind = PM.TABS[tabName], sh = ss.getSheetByName(tabName);
      if (!sh || sh.getLastRow() < 2) return;
      var values = sh.getRange(1, 1, sh.getLastRow(), Math.min(sh.getLastColumn(), 26)).getValues();
      var cols = pmFindColumns(values);
      if (!cols || cols.isci < 0) { res.errors.push(book.name + ' / ' + tabName + ': could not find the ISCI or COMPLETE column.'); return; }
      stamps.push({ sheet: sh, tz: tz, col: pmLastHeaderCol_(values[cols.headerRow]) });
      var talentNotes = cols.talent >= 0 ? sh.getRange(1, cols.talent + 1, values.length, 1).getNotes() : [];
      for (var r = cols.headerRow + 1; r < values.length; r++) {
        var isci = pmParseIsci(values[r][cols.isci]);
        if (!isci) continue;
        var need = pmNeeds_(values[r], cols, talentNotes[r] ? talentNotes[r][0] : '');
        if (!need.any) continue;
        var task = pmPickTask(index[kind][pmKey(isci.prefix, isci.job)], isci);
        if (!task) {
          // A finished row whose only 'need' is the date check isn't missing anything.
          if (!(need.written || need.approved || (need.talent && !need.talentHas) || (need.complete && !need.completeHas))) continue;
          res.unmatched++;
          // Older sheets have many finished rows nobody will fill; only report them on a full resync.
          if (newest || opts.full) report.push([book.name, tabName, r + 1, String(values[r][cols.isci]).slice(0, 80), '',
            'No Asana ' + (kind === 'TV' ? 'TV' : 'Radio') + ' request named with ' + pmKey(isci.prefix, isci.job) +
            (opts.full ? '' : ' (open, or finished in the last ' + PM.RECENT_DAYS + ' days)') +
            '. Check the request name starts with the job number, e.g. "' + pmKey(isci.prefix, isci.job) + ' - …".']);
          continue;
        }
        // A finished request's rows only need a look if something on the sheet is still blank.
        if (task.completed && !(need.complete || need.written || need.approved || need.talent || need.preview || need.shipped || need.sent || need.received ||
            need.previewSet || need.shippedSet || need.sentSet || need.receivedSet)) continue;
        if (!work[task.gid]) { work[task.gid] = { task: task, kind: kind, rows: [] }; order.push(task.gid); }
        work[task.gid].rows.push({ sheet: sh, tz: tz, row: r + 1, isci: isci, cols: cols, need: need,
          book: book.name, tab: tabName, label: String(values[r][cols.isci]).slice(0, 80) });
      }
    });
  });

  var tRows = Date.now();

  // 2. A run that ran out of time picks up where it stopped next time.
  // The cursor is the gid of the first request not yet done.
  var cursorKey = opts.full ? 'PM_FULL_CURSOR' : 'PM_CURSOR', start = 0;
  start = Math.max(0, order.indexOf(String(props.getProperty(cursorKey) || '')));
  if (!opts.full && start > 0) order = order.slice(start).concat(order.slice(0, start)), start = 0;

  // 3. Read every request's subtasks (and, where talent is needed, its attachments) in parallel batches.
  pmPrefetch_(order.slice(start).map(function (g) { return work[g]; }), started);
  var tFetch = Date.now();

  for (var i = start; i < order.length; i++) {
    if (Date.now() - started > PM.TIME_BUDGET_MS) {
      res.unfinished = true;
      props.setProperty(cursorKey, order[i]);
      break;
    }
    var w = work[order[i]];
    try {
      var changed = pmFillFromTask_(w);
      res.tasks++;
      res.cells += changed.cells; res.rows += changed.rows; res.asana += changed.asana; res.asanaOff += changed.asanaOff;
      changed.waiting.forEach(function (x) { report.push(x); });
      changed.errors.forEach(function (e) { res.errors.push(e); });
    } catch (e) {
      res.errors.push(w.task.name + ': ' + e.message);
      w.rows.forEach(function (x) { report.push([x.book, x.tab, x.row, x.label, w.task.name, 'Error reading Asana: ' + e.message]); });
    }
  }
  if (!res.unfinished) props.deleteProperty(cursorKey);
  try { pmMemSave_(); } catch (e) { res.errors.push('Could not save the ' + PM_MEM_TAB + ' tab: ' + e.message); }
  console.log('Timing (s): index+sheets ' + ((tRows - started) / 1000).toFixed(1) + ', Asana reads ' +
    ((tFetch - tRows) / 1000).toFixed(1) + ', filling ' + ((Date.now() - tFetch) / 1000).toFixed(1) + '; ' + order.length + ' request(s)');
  stamps.forEach(function (st) {
    try { pmStampTab_(st, res); } catch (e) { res.errors.push('Could not write the Last sync line on ' + st.sheet.getName() + ': ' + e.message); }
  });
  try { pmWriteReport_(report, res); } catch (e) { res.errors.push('Could not write ' + PM.REPORT_TAB + ': ' + e.message); }
  return res;
}

/** Rewrites the Sync Report tab on the newest Production Master. */
function pmWriteReport_(rows, res) {
  var ss = SpreadsheetApp.openById(PM.SHEETS[PM.SHEETS.length - 1].id);
  var sh = ss.getSheetByName(PM.REPORT_TAB) || ss.insertSheet(PM.REPORT_TAB, ss.getNumSheets());
  sh.clearContents();
  var when = Utilities.formatDate(new Date(), ss.getSpreadsheetTimeZone(), 'M/d/yyyy h:mm a');
  sh.getRange(1, 1, 1, 6).setValues([['Last sync: ' + when + '. ' + pmSummary_(res).replace(/ See the .*$/, ''), '', '', '', '', '']]);
  var head = [['Production Master', 'Tab', 'Row', 'ISCI + Title', 'Asana request', 'Still missing, and why']];
  sh.getRange(2, 1, 1, 6).setValues(head).setFontWeight('bold');
  if (rows.length) sh.getRange(3, 1, rows.length, 6).setValues(rows);
  else sh.getRange(3, 1).setValue('Nothing waiting. Every row with an Asana request is filled in.');
  sh.setFrozenRows(2);
}

/**
 * Which cells on this row the sync should look at: blank ones, plus a date in
 * COMPLETE (often a planned date typed in ahead; replaced by the real one).
 */
// Note left on TALENT cells the sync fills, so it can update them if the script changes before approval.
var PM_TALENT_NOTE = 'Talent from the Asana script: ';

function pmNeeds_(row, cols, talentNote) {
  function blank(c) { return c >= 0 && String(row[c] == null ? '' : row[c]).trim() === ''; }
  // A talent the sync wrote (and nobody changed since) is re-read until Script Approval is checked off.
  var tv = cols.talent >= 0 ? String(row[cols.talent] == null ? '' : row[cols.talent]).trim() : '';
  var ours = !!tv && String(talentNote || '') === PM_TALENT_NOTE + tv && blank(cols.approved);
  var cv = cols.complete >= 0 ? row[cols.complete] : null;
  var isDate = Object.prototype.toString.call(cv) === '[object Date]';
  var n = { complete: blank(cols.complete) || isDate, completeHas: isDate ? cv : null,
    written: blank(cols.written), approved: blank(cols.approved), talent: blank(cols.talent) || ours,
    talentHas: ours ? tv : null, preview: blank(cols.preview), shipped: blank(cols.shipped),
    sent: blank(cols.sent), received: blank(cols.received),
    // Preview Links checked off on the sheet: check off 'Send Links - Preview' in Asana too.
    previewSet: cols.preview >= 0 && String(row[cols.preview] == null ? '' : row[cols.preview]).indexOf(PM_DOT) >= 0,
    // SHIPPED? marked on the sheet: check off Send Links - Broadcast (TV) / the Uploads (radio) in Asana too.
    sentSet: cols.sent >= 0 && String(row[cols.sent] == null ? '' : row[cols.sent]).indexOf(PM_DOT) >= 0,
    receivedSet: cols.received >= 0 && String(row[cols.received] == null ? '' : row[cols.received]).indexOf(PM_DOT) >= 0,
    shippedSet: cols.shipped >= 0 && String(row[cols.shipped] == null ? '' : row[cols.shipped]).indexOf(PM_DOT) >= 0 };
  n.any = n.complete || n.written || n.approved || n.talent || n.preview || n.previewSet || n.shipped || n.shippedSet || n.sent || n.sentSet || n.received || n.receivedSet;
  return n;
}

/** Reads one Asana request and fills the blank cells on its rows. */
var PM_SUBTASK_FIELDS = 'name,completed,completed_at,due_on';

function pmFillFromTask_(w) {
  var subs = w.subs || pmAsanaGet_('/tasks/' + w.task.gid + '/subtasks', { opt_fields: PM_SUBTASK_FIELDS, limit: 100 }).data || [];
  var written = pmIsDone(pmFindSubtask(subs, /^copywriting\b/i));
  var approved = pmIsDone(pmFindSubtask(subs, /^script\s*approval\b/i));
  // 'Send script to talent' (radio) / 'Send script to audio talent' (TV); 'Receive audio (track) from talent'.
  var sentSub = pmFindSubtask(subs, /^send\s+script\s+to\b.*\btalent\b/i), recvSub = pmFindSubtask(subs, /^receive\s+audio\b/i);
  var docs = w.docs || null, docLines = {}, docErr = {}, out = { cells: 0, rows: 0, asana: 0, asanaOff: 0, waiting: [], errors: [] };
  var subNames = subs.map(function (s) { return s.name; });

  // Job numbers repeat each year: make sure this request is for each row's year before writing.
  var rows = w.rows.filter(function (x) {
    x.trusted = pmTaskTrusted(w.task, x.isci); x.yearOk = pmYearMatches(subNames, x.isci, x.trusted);
    if (x.yearOk === false && !x.trusted) {
      if (docs === null) docs = pmScriptDocs_(w.task.gid);
      x.yearOk = pmYearMatches(docs.map(function (d) { return d.name; }), x.isci, false);
    }
    x.n = 0; x.why = [];
    return x.yearOk !== false; // a different year's spot with the same job number
  });
  var sure = function (x) { return x.trusted || x.yearOk === true; };

  // Two-way columns. Per spot (TV): Preview Links -> 'Send Links - Preview', SHIPPED? -> 'Send Links - Broadcast'.
  // Per request: SENT, RECEIVED, and radio SHIPPED? (all the Upload steps).
  if (w.kind === 'TV') {
    pmTwoWaySpot_(w, rows, subs, 'preview', /^send\s+links\s*-\s*preview\b/i, 'PREVIEW LINKS', 'Send Links - Preview', out);
    pmTwoWaySpot_(w, rows, subs, 'shipped', /^send\s+links\s*-\s*broadcast\b/i, 'SHIPPED?', 'Send Links - Broadcast', out);
  } else {
    var ups = subs.filter(function (u) { return PM_UPLOAD_RE.test(String(u.name || '')); });
    if (ups.length) pmTwoWayGroup_(w, rows, 'shipped', ups, pmRadioShipped(subs), 'SHIPPED?', 'Upload subtask(s) not all checked off', out, rows.every(sure));
  }
  if (sentSub) pmTwoWayGroup_(w, rows, 'sent', [sentSub], !!sentSub.completed, 'SENT', '"' + String(sentSub.name).trim() + '" not checked off', out, rows.every(sure));
  if (recvSub) pmTwoWayGroup_(w, rows, 'received', [recvSub], !!recvSub.completed, 'RECEIVED', '"' + String(recvSub.name).trim() + '" not checked off', out, rows.every(sure));

  rows.forEach(function (x) {
    var n = x.n, why = x.why;
    if (x.need.written) {
      if (written) n += pmSet_(x, x.cols.written, PM_DOT); else why.push('WRITTEN: Copywriting not checked off');
    }
    if (x.need.approved) {
      if (approved) n += pmSet_(x, x.cols.approved, PM_DOT); else why.push('APPROVED: Script Approval not checked off');
    }
    if (x.need.complete) {
      var at = pmCompletedAt(w.kind, subs, x.isci);
      var planned = at ? null : pmPlannedOn(w.kind, subs, x.isci);
      if (at) n += pmSetDate_(x, x.cols.complete, at);
      else if (planned) {
        n += pmSetDate_(x, x.cols.complete, planned);
        why.push('COMPLETE shows the due date (' + planned.slice(5).replace('-', '/') + ') until ' + pmCompleteWhy(w.kind, subs, x.isci).replace(/ not checked off yet$/, ' is checked off'));
      } else why.push('COMPLETE' + (x.need.completeHas ? ' (has a planned date)' : '') + ': ' + pmCompleteWhy(w.kind, subs, x.isci));
    }
    if (x.need.talent) {
      if (!approved && PM.TALENT_AFTER_APPROVAL) why.push('TALENT: waiting for Script Approval');
      else {
        if (docs === null) docs = pmScriptDocs_(w.task.gid);
        var talent = '', ranked = pmRankScriptDocs(docs, x.isci), opened = 0;
        for (var d = 0; d < ranked.length && d < 4 && !talent; d++) {
          var id = ranked[d].id;
          if (!(id in docLines)) {
            try { docLines[id] = pmDocLines_(id); }
            catch (e) {
              docLines[id] = []; docErr[id] = e.message;
              out.errors.push(w.task.name + ': could not open script "' + ranked[d].name + '": ' + e.message);
            }
          }
          if (!docErr[id]) opened++;
          talent = pmTalentFromLines(docLines[id]);
        }
        if (talent) n += pmSetTalent_(x, x.cols.talent, talent);
        else if (!ranked.length) why.push('TALENT: no script (Google Doc) attached to the request');
        else if (!opened) why.push('TALENT: could not open the attached script doc(s); check the script owner can open them');
        else why.push('TALENT: script has no "TALENT:" or "ANNCR:" line (or it says TBD)');
      }
    }
    if (n) { out.cells += n; out.rows++; }
    if (why.length) out.waiting.push([x.book, x.tab, x.row, x.label, w.task.name, why.join(' · ')]);
  });
  return out;
}

/* ------------------------------ Two-way columns ------------------------------ */

// Per-spot steps (TV): each spot's own 'Send Links - Preview' / 'Send Links - Broadcast'.
function pmTwoWaySpot_(w, rows, subs, colName, re, label, stepName, out) {
  var groups = {}, order = [];
  rows.forEach(function (x) {
    if (x.cols[colName] < 0 || !(x.need[colName] || x.need[colName + 'Set'])) return;
    var m = pmSpotSubtask(subs, x.isci, re);
    if (!m) { if (colName === 'preview' && x.need.preview) x.why.push(label + ': no "' + stepName + '" subtask under this spot on the request'); return; }
    if (!m.sub.gid) return;
    if (!groups[m.sub.gid]) { groups[m.sub.gid] = { sub: m.sub, rows: [], ok: true }; order.push(m.sub.gid); }
    groups[m.sub.gid].rows.push(x);
    if (!(m.exact || x.trusted)) groups[m.sub.gid].ok = false; // only change Asana when sure it's this spot's step
  });
  order.forEach(function (g) {
    var G = groups[g];
    pmTwoWayGroup_(w, G.rows, colName, [G.sub], !!G.sub.completed, label, '"' + stepName + '" not checked off', out, G.ok);
  });
}

/**
 * One Asana step (or the set of radio Upload steps) and the sheet cells tied to it.
 * Remembers the last value both sides agreed on, so a ● cleared on the sheet unchecks the
 * step in Asana, and a step unchecked in Asana clears the ● on the sheet.
 */
function pmTwoWayGroup_(w, rows, colName, steps, asanaOn, label, waitWhy, out, asanaOk) {
  rows = rows.filter(function (x) { return x.cols[colName] >= 0 && (x.need[colName] || x.need[colName + 'Set']); });
  if (!rows.length) return;
  var col = function (x) { return x.cols[colName]; };
  var state = rows.map(function (x) {
    return { x: x, on: !!x.need[colName + 'Set'], last: pmMemGet_(x, colName) };
  });
  var act = pmTwoWay(state, asanaOn);
  if (act === 'asanaOn' || act === 'asanaOff') {
    var want = act === 'asanaOn';
    // Re-read the cells just before changing Asana, in case someone is editing right now.
    var still = state.every(function (s) {
      var has = pmCellHasDot_(s.x, col(s.x));
      return want ? has : (s.last === true && !s.on ? !has : true);
    });
    if (asanaOk === false || !still) act = 'skip';
    else {
      var okAll = true;
      steps.forEach(function (st) {
        if (!!st.completed === want) return;
        try {
          pmAsanaPut_('/tasks/' + st.gid, { data: { completed: want } });
          st.completed = want;
          if (want) out.asana++; else out.asanaOff++;
        } catch (e) {
          okAll = false;
          out.errors.push(w.task.name + ': could not ' + (want ? 'check off' : 'uncheck') + ' "' + String(st.name).trim() + '": ' + e.message);
        }
      });
      if (!okAll) act = 'skip';
      else asanaOn = want;
    }
  }
  state.forEach(function (s) {
    var x = s.x, on = s.on;
    if (act !== 'skip' && act !== 'wait') {
      if (asanaOn && !on) { var k = pmSet_(x, col(x), PM_DOT); x.n += k; on = !!k; }
      else if (!asanaOn && on) { var c = pmClearDot_(x, col(x)); x.n += c; on = !c; }
    }
    if (on === asanaOn) pmMemSet_(x, colName, on); // remember only what both sides agree on
    if (!on && !asanaOn) x.why.push(label + ': ' + waitWhy);
  });
}

function pmCellHasDot_(x, col) {
  return String(x.sheet.getRange(x.row, col + 1).getDisplayValue()).indexOf(PM_DOT) >= 0;
}

// Clears a cell only if it holds just the ● (anything else typed there is left alone). Returns 1 if cleared.
function pmClearDot_(x, col) {
  var cell = x.sheet.getRange(x.row, col + 1);
  if (String(cell.getDisplayValue()).trim() !== PM_DOT) return 0;
  cell.setValue('');
  return 1;
}

/* Memory of the last agreed value of each two-way cell, on a hidden 'Sync Memory' tab of the newest
   Production Master. Keyed by sheet, tab, ISCI and column, so sorting or inserting rows doesn't matter.
   If the tab is deleted, the next run simply starts over (a check wins; nothing is unchecked). */
var PM_MEM_TAB = 'Sync Memory';
var pmMem_ = null;

function pmMemKey_(x, colName) {
  return [x.book, x.tab, x.isci.prefix + ' ' + x.isci.job + '-' + x.isci.len + '-' + x.isci.yy, colName].join(' | ');
}

function pmMemGet_(x, colName) {
  if (!pmMem_) return null;
  var v = pmMem_.map[pmMemKey_(x, colName)];
  return v === undefined ? null : v;
}

function pmMemSet_(x, colName, on) {
  if (!pmMem_) return;
  var k = pmMemKey_(x, colName);
  if (pmMem_.map[k] !== on) { pmMem_.map[k] = on; pmMem_.dirty = true; }
}

function pmMemLoad_() {
  pmMem_ = { map: {}, dirty: false, sheet: null };
  var ss = SpreadsheetApp.openById(PM.SHEETS[PM.SHEETS.length - 1].id);
  var sh = ss.getSheetByName(PM_MEM_TAB);
  if (!sh) { sh = ss.insertSheet(PM_MEM_TAB, ss.getNumSheets()); sh.hideSheet(); }
  pmMem_.sheet = sh;
  if (sh.getLastRow() >= 2) {
    sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(function (r) {
      if (r[0]) pmMem_.map[String(r[0])] = String(r[1]) === '1' || r[1] === 1 || r[1] === true;
    });
  }
}

function pmMemSave_() {
  if (!pmMem_ || !pmMem_.dirty || !pmMem_.sheet) return;
  var keys = Object.keys(pmMem_.map).sort();
  var sh = pmMem_.sheet;
  sh.clearContents();
  sh.getRange(1, 1, 1, 2).setValues([['Two-way cells: last value the sheet and Asana agreed on (used by the Asana sync; safe to ignore)', '']]);
  if (keys.length) sh.getRange(2, 1, keys.length, 2).setValues(keys.map(function (k) { return [k, pmMem_.map[k] ? 1 : 0]; }));
}

// One cell at a time, so edits people make while the sync runs are never overwritten.
// Re-checks the cell is still blank just before writing. Returns 1 if written, else 0.
function pmSet_(x, col, value) {
  var cell = x.sheet.getRange(x.row, col + 1);
  if (String(cell.getDisplayValue()).trim() !== '') return 0;
  cell.setValue(value);
  return 1;
}

// The rightmost column that has a header (M on VIDEO, L on AUDIO). 1-based.
function pmLastHeaderCol_(header) {
  for (var c = header.length - 1; c >= 0; c--) if (String(header[c] == null ? '' : header[c]).trim() !== '') return c + 1;
  return header.length;
}

var PM_STAMP_PREFIX = 'Last Asana sync: ';

// Writes 'Last Asana sync: 12/16/2026 10:24 AM' in row 1 above the last header column.
// Only into an empty cell or one this sync wrote before, never over anything else.
function pmStampTab_(st, res) {
  var cell = st.sheet.getRange(1, st.col), cur = String(cell.getDisplayValue()).trim();
  if (cur !== '' && cur.indexOf(PM_STAMP_PREFIX) !== 0) return;
  var text = PM_STAMP_PREFIX + Utilities.formatDate(new Date(), st.tz, 'M/d/yyyy h:mm a');
  if (res.unfinished) text += ' (more on the next run)';
  else if (res.errors.length) text += ' (' + res.errors.length + ' problem(s); see Sync Report)';
  cell.setValue(text);
  if (cur === '') {
    cell.setHorizontalAlignment('right').setVerticalAlignment('bottom').setFontSize(9)
      .setFontColor('#6b6b6b').setFontStyle('italic').setWrap(false);
  }
}

// TALENT: fills a blank cell, or updates one the sync filled earlier if the script changed.
function pmSetTalent_(x, col, value) {
  var cell = x.sheet.getRange(x.row, col + 1), cur = String(cell.getDisplayValue()).trim();
  if (cur === value) return 0;
  if (cur !== '' && !(x.need.talentHas && cur === x.need.talentHas && cell.getNote() === PM_TALENT_NOTE + cur)) return 0;
  cell.setValue(value).setNote(PM_TALENT_NOTE + value);
  return 1;
}

// COMPLETE: fills a blank cell, or replaces a date (planned date) with the real one. Text is left alone.
function pmSetDate_(x, col, iso) {
  var want = /^\d{4}-\d{2}-\d{2}$/.test(iso) ? iso : Utilities.formatDate(new Date(iso), x.tz, 'yyyy-MM-dd');
  // Already showing that day when the sheet was read: nothing to do, and no need to touch the sheet.
  if (x.need.completeHas && Utilities.formatDate(x.need.completeHas, x.tz, 'yyyy-MM-dd') === want) return 0;
  var cell = x.sheet.getRange(x.row, col + 1), cur = cell.getValue();
  var curIsDate = Object.prototype.toString.call(cur) === '[object Date]';
  if (!curIsDate && String(cur).trim() !== '') return 0;
  // A due date ('2026-12-18') is already a calendar day; a completed_at time is converted to the sheet's time zone.
  var ymd = /^\d{4}-\d{2}-\d{2}$/.test(iso) ? iso : Utilities.formatDate(new Date(iso), x.tz, 'yyyy-MM-dd');
  if (curIsDate && Utilities.formatDate(cur, x.tz, 'yyyy-MM-dd') === ymd) return 0;
  // Midnight in the sheet's time zone, so the day can't shift if the script's time zone differs.
  cell.setValue(Utilities.parseDate(ymd, x.tz, 'yyyy-MM-dd')).setNumberFormat('M/d/yyyy');
  return 1;
}

/**
 * Reads subtasks (and attachments, for requests with talent to fill) for many requests at once
 * with UrlFetchApp.fetchAll. Anything that fails here is simply read again one at a time later.
 */
function pmPrefetch_(ws, started) {
  var jobs = [];
  ws.forEach(function (w) {
    jobs.push({ w: w, key: 'subs', path: '/tasks/' + w.task.gid + '/subtasks?opt_fields=' + encodeURIComponent(PM_SUBTASK_FIELDS) + '&limit=100' });
    var needsDocs = w.rows.some(function (x) { return x.need.talent; });
    if (needsDocs) jobs.push({ w: w, key: 'att', path: '/tasks/' + w.task.gid + '/attachments?opt_fields=name,view_url' });
  });
  var token = pmToken_();
  for (var i = 0; i < jobs.length; i += PM.FETCH_BATCH) {
    if (Date.now() - started > PM.TIME_BUDGET_MS * 0.6) break; // leave time to write
    var batch = jobs.slice(i, i + PM.FETCH_BATCH), resps;
    try {
      resps = UrlFetchApp.fetchAll(batch.map(function (j) {
        return { url: PM.ASANA_BASE + j.path, headers: { Authorization: 'Bearer ' + token }, muteHttpExceptions: true };
      }));
    } catch (e) { continue; }
    resps.forEach(function (r, k) {
      if (r.getResponseCode() !== 200) return; // read again later, with retries
      var j = batch[k], data = JSON.parse(r.getContentText());
      if (j.key === 'subs') { if (!data.next_page) j.w.subs = data.data || []; }
      else j.w.docs = pmDocsFromAttachments_(data.data || []);
    });
  }
}

/* ----------------------------------- Asana ----------------------------------- */

function pmToken_() {
  var t = PropertiesService.getScriptProperties().getProperty('ASANA_TOKEN');
  if (!t) throw new Error('No Asana token. Use Production Sync > Set Asana token… first.');
  return String(t).trim();
}

function pmAsanaPut_(path, body) {
  for (var attempt = 0; attempt < 5; attempt++) {
    var res = UrlFetchApp.fetch(PM.ASANA_BASE + path, {
      method: 'put', contentType: 'application/json', payload: JSON.stringify(body),
      headers: { Authorization: 'Bearer ' + pmToken_() }, muteHttpExceptions: true
    });
    var code = res.getResponseCode();
    if (code === 429 || code >= 500) { Utilities.sleep(3000 * (attempt + 1)); continue; }
    if (code >= 300) throw new Error('Asana ' + code + ' on ' + path + ': ' + res.getContentText().slice(0, 200));
    return JSON.parse(res.getContentText());
  }
  throw new Error('Asana kept refusing ' + path + ' (rate limit). Try again in a few minutes.');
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
            (index[kind][k] = index[kind][k] || []).push({ gid: t.gid, name: t.name, created_at: t.created_at, yy: j.yy, projectYear: Number(year), completed: !!t.completed });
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
  return pmDocsFromAttachments_(pmAsanaGet_('/tasks/' + taskGid + '/attachments', { opt_fields: 'name,view_url' }).data || []);
}

function pmDocsFromAttachments_(att) {
  var out = [];
  att.forEach(function (a) {
    var m = /\/document\/d\/([\w-]{20,})/.exec(String(a.view_url || ''));
    if (m) out.push({ id: m[1], name: a.name });
  });
  return out;
}

/* ------------------------------------ Docs ----------------------------------- */

/** Every paragraph and table cell in the doc as separate lines. Throws if the doc can't be opened. */
function pmDocLines_(docId) {
  // Opening a doc is slow, so its text is kept for a while (PM.DOC_CACHE_MINUTES).
  var cache = CacheService.getScriptCache(), key = 'pmdoc:' + docId, hit = cache.get(key);
  if (hit) { try { return JSON.parse(hit); } catch (e) {} }
  var lines = [];
  pmCollect_(DocumentApp.openById(docId).getBody(), lines);
  // Only the top of the script matters for talent; keep the cached copy small.
  var keep = lines.slice(0, 200), json = JSON.stringify(keep);
  while (json.length > 90000 && keep.length > 20) { keep = keep.slice(0, Math.floor(keep.length / 2)); json = JSON.stringify(keep); }
  try { cache.put(key, json, PM.DOC_CACHE_MINUTES * 60); } catch (e) {}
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


/* --------------------------------- Row colors -------------------------------- */

/**
 * Row colors on the VIDEO and AUDIO tabs of both sheets:
 *   grey  = SHIPPED? has ●   (wins over the others)
 *   green = VIDEO: Sent For Approval has ●; AUDIO: RECEIVED has ● (audio received)
 *   blue  = COMPLETE is today
 * Replaces the tabs' old whole-row rules for these;
 * every other rule (Canceled, …) is kept. Safe to run again.
 */
function pmMenuRowColors() {
  var done = [];
  PM.SHEETS.forEach(function (book) {
    var ss = SpreadsheetApp.openById(book.id);
    ['VIDEO', 'AUDIO'].forEach(function (tab) {
      var sh = ss.getSheetByName(tab);
      if (!sh) return;
      var values = sh.getRange(1, 1, Math.min(sh.getLastRow(), 8), Math.min(sh.getLastColumn(), 26)).getValues();
      var cols = pmFindColumns(values);
      if (!cols || cols.complete < 0 || cols.received < 0 || cols.shipped < 0) throw new Error(book.name + ' / ' + tab + ': could not find COMPLETE, RECEIVED and SHIPPED? headers.');
      var header = values[cols.headerRow].map(function (v) { return String(v || '').trim().toUpperCase(); });
      var sfa = -1;
      for (var c = 0; c < header.length; c++) if (/^SENT\s+FOR\s+APPROVAL$/.test(header[c])) sfa = c;
      var first = cols.headerRow + 2, lastCol = sh.getLastColumn();
      var range = sh.getRange(first, 1, sh.getMaxRows() - first + 1, lastCol);
      if (tab === 'VIDEO' && sfa < 0) throw new Error(book.name + ' / VIDEO: could not find the Sent For Approval header.');
      var ship = pmColLetter_(cols.shipped), recv = pmColLetter_(cols.received), comp = pmColLetter_(cols.complete);
      var green = tab === 'VIDEO' ? pmColLetter_(sfa) : recv;
      var mine = [
        '=REGEXMATCH($' + ship + first + '&"", "' + PM_DOT + '")',
        '=REGEXMATCH($' + green + first + '&"", "' + PM_DOT + '")',
        '=$' + comp + first + '=TODAY()'];
      var old = pmOldRowRule_(ship + '|' + recv + (sfa >= 0 ? '|' + pmColLetter_(sfa) : ''), comp, first);
      var keep = sh.getConditionalFormatRules().filter(function (r) {
        var cond = r.getBooleanCondition(), vals = cond && cond.getCriteriaValues ? cond.getCriteriaValues() : [];
        var wholeRows = r.getRanges().some(function (g) { return g.getColumn() === 1 && g.getRow() === first; });
        return !(wholeRows && old.test(String(vals[0] || '')));
      });
      var fresh = [['#999999', mine[0]], ['#00ff00', mine[1]], ['#00ffff', mine[2]]].map(function (x) {
        return SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied(x[1]).setBackground(x[0]).setRanges([range]).build();
      });
      sh.setConditionalFormatRules(fresh.concat(keep));
      done.push(book.name.replace(' MPG Production Master', '') + ' ' + tab);
    });
  });
  pmToast_('Row colors set on: ' + done.join(', ') + '. Grey = shipped; green = Sent For Approval (TV) / audio received (radio); blue = COMPLETE is today.');
}
function pmMenuRadioColors() { pmMenuRowColors(); } // old menu name

function pmColLetter_(c) { return String.fromCharCode(65 + c); } // A–Z is enough for these tabs

// Matches the whole-row rules being replaced: '=$C4=today()', '=IF(REGEXMATCH($J4, "●"), 1, 0)', '=REGEXMATCH($I4&"", "●")'.
function pmOldRowRule_(dotCols, comp, first) {
  return new RegExp('^=\\s*(IF\\(\\s*)?(REGEXMATCH\\(\\s*\\$(' + dotCols + ')' + first + '\\b|\\$' + comp + first + '\\s*=\\s*TODAY\\(\\))', 'i');
}
