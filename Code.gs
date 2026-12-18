/**
 * AAG Real Time Billing — builds the monthly billing tab.
 *
 * Menu: AAG Billing
 *   - Build billing month...      new tab at the front of the workbook
 *   - Defer / split selected line  move or spread one line you pick
 *   - Set API tokens...            Asana + Toggl tokens (kept in Script Properties)
 *   - Create / refresh config tabs
 */

var SECTIONS = ['TV', 'Radio', 'Digital/Art', 'Other'];
var YELLOW = '#fff2cc', RED = '#f4cccc', GREEN = '#d9ead3', GREY = '#efefef';

function onOpen() {
  SpreadsheetApp.getUi().createMenu('AAG Billing')
    .addItem('Build billing month…', 'menuBuild')
    .addItem('Defer / split selected line…', 'menuDeferSelected')
    .addSeparator()
    .addItem('Check Toggl time…', 'menuTogglCheck')
    .addItem('Check rates vs last month', 'menuRateCheck')
    .addItem('Set API tokens…', 'menuSetTokens')
    .addItem('Create / refresh config tabs', 'menuSetup')
    .addSeparator()
    .addItem('Hide & lock helper tabs', 'menuHideHelpers')
    .addItem('Show helper tabs', 'menuShowHelpers')
    .addToUi();
}

// Tabs the script uses behind the scenes. Month tabs (e.g. "December 26") are not included.
function helperTabs_() {
  var ss = SpreadsheetApp.getActive();
  return [TAB_CONFIG, TAB_STORES, TAB_GROUPS, TAB_SPLITS, TAB_ADJUST, TAB_BUDGETS, TAB_RECURRING, TAB_QUEUE, 'Toggl Check', TAB_RATE_CHECK, TAB_RATE_HISTORY]
    .map(function (n) { return ss.getSheetByName(n); }).filter(function (sh) { return sh; });
}

/**
 * Hides the helper tabs and protects them so only the person running this (plus the
 * file owner, whom Google always allows) can edit them. Google Sheets cannot hide a tab
 * from some people only: view-only users cannot open hidden tabs; editors could unhide
 * them to look, but cannot change them.
 */
function menuHideHelpers() {
  var ui = SpreadsheetApp.getUi();
  var me = Session.getEffectiveUser();
  var tabs = helperTabs_();
  var visible = SpreadsheetApp.getActive().getSheets().filter(function (sh) { return !sh.isSheetHidden(); });
  tabs.forEach(function (sh) {
    var p = sh.getProtections(SpreadsheetApp.ProtectionType.SHEET)[0] || sh.protect();
    p.setDescription('AAG Billing helper tab — edited by the billing script');
    p.addEditor(me);
    p.removeEditors(p.getEditors().filter(function (u) { return u.getEmail() !== me.getEmail(); }));
    if (p.canDomainEdit()) p.setDomainEdit(false);
    if (visible.length > 1 && !sh.isSheetHidden()) { sh.hideSheet(); visible.splice(visible.indexOf(sh), 1); }
  });
  ui.alert('Done', tabs.length + ' helper tab(s) hidden and locked: ' + tabs.map(function (s) { return s.getName(); }).join(', ') +
    '.\n\nOnly you (and the file owner) can edit them. Use AAG Billing → Show helper tabs to see them again.' +
    '\n\nNote: other people cannot run Build billing month while these are locked to you.', ui.ButtonSet.OK);
}

function menuShowHelpers() {
  helperTabs_().forEach(function (sh) { sh.showSheet(); });
  SpreadsheetApp.getUi().alert('Helper tabs are visible again (still locked to you).');
}

function menuSetup() {
  ensureConfigTabs_();
  SpreadsheetApp.getUi().alert('Config tabs are ready: RTB Config, RTB Stores, RTB Groups, RTB Recurring and Accrual Queue.\n\nCheck budgets on RTB Stores and fill in TOGGL_WORKSPACE_ID on RTB Config.');
}

function menuSetTokens() {
  var ui = SpreadsheetApp.getUi(), props = PropertiesService.getScriptProperties();
  var a = ui.prompt('Asana personal access token', 'Asana > My Settings > Apps > Developer apps > Create new token.\nLeave blank to keep the current one.', ui.ButtonSet.OK_CANCEL);
  if (a.getSelectedButton() !== ui.Button.OK) return;
  if (a.getResponseText().trim()) props.setProperty('ASANA_TOKEN', a.getResponseText().trim());
  var t = ui.prompt('Toggl API token', 'Toggl > Profile settings > API Token.\nLeave blank to keep the current one.', ui.ButtonSet.OK_CANCEL);
  if (t.getSelectedButton() !== ui.Button.OK) return;
  if (t.getResponseText().trim()) props.setProperty('TOGGL_TOKEN', t.getResponseText().trim());
  ui.alert('Saved. Tokens are stored with the script, not in the sheet.');
}

function menuBuild() {
  var ui = SpreadsheetApp.getUi();
  ensureConfigTabs_();
  var now = new Date();
  var def = monthKey(now.getFullYear(), now.getMonth() + 1);
  var r = ui.prompt('Build billing month', 'Which month? (YYYY-MM)', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  var key = r.getResponseText().trim() || def;
  if (!/^\d{4}-\d{2}$/.test(key)) { ui.alert('Please use the form YYYY-MM, e.g. ' + def); return; }

  var name = tabNameFor(key);
  var ss = SpreadsheetApp.getActive();
  if (ss.getSheetByName(name)) {
    var ok = ui.alert('"' + name + '" already exists', 'Replace it? Queue items it billed will be reopened first.', ui.ButtonSet.YES_NO);
    if (ok !== ui.Button.YES) return;
    reopenQueueFor_(name);
    ss.deleteSheet(ss.getSheetByName(name));
  }
  progress_('Starting "' + name + '"… you can keep working; this box updates as it goes.');
  var result;
  try {
    result = buildMonth_(key);
  } catch (e) {
    progress_('Stopped: ' + e.message, 10);
    throw e;
  }
  progress_('Finished "' + name + '".', 5);
  ui.alert('Done: "' + name + '"', result.summary, ui.ButtonSet.OK);
}

/** Small status box in the bottom-right corner of the sheet while a build runs. */
function progress_(msg, seconds) {
  try { SpreadsheetApp.getActive().toast(msg, 'AAG Billing', seconds || -1); } catch (e) {}
}

/* --------------------------------------------------------------------- */

function buildMonth_(targetKey) {
  PROJECT_TASKS_ = {};
  reopenQueueFor_(tabNameFor(targetKey)); // anything marked billed on this tab is billed again by this build
  var tidy = prepareAccrualsTab_(tabNameFor(targetKey));
  var budgetsSet = applyBudgetUpdate_();
  var cfg = loadConfig_();
  var budgetChanged = applyBudgetChanges_(cfg, targetKey);
  CFG_ALL_ = cfg.groups.ALL.map(function (c) { return cfg.aliases[c] || c; });
  var log = [];
  if (budgetChanged.length) log.push('Budget for this month from RTB Budget Changes: ' + budgetChanged.join(', ') + '.');
  if (budgetsSet) log.push('Monthly budgets updated on RTB Stores for ' + budgetsSet + ' stores.');
  var imported = importLegacyInstallments_(cfg);
  var shootsSeeded = seedShoots_();
  if (imported) log.push(imported + ' open installments carried over from the last month tab into Accrual Queue.');

  var lines = [];    // store lines
  var aagLines = []; // AAG block lines

  // 1. Accruals owed to this month or earlier
  progress_('Step 1 of 6: pulling accruals from Accrual Queue and the old Accruals tab…');
  var adjMoved = applyAdjustMoves_(cfg, targetKey);
  if (adjMoved) log.push(adjMoved + ' Accrual Queue line(s) moved to a later month, as set on RTB Adjustments.');
  var queue = readQueue_();
  var billedRows = [];
  queue.forEach(function (q) {
    if (q.status !== 'Open' || !q.month || q.month > targetKey) return;
    var store = cfg.aliases[q.store] || q.store;
    if (!cfg.storeByCode[store]) { log.push('Accrual for unknown store "' + q.store + '" skipped: ' + q.item); return; }
    var l = { store: store, shared: (/^AAG\b/i.test(q.item) || (/^shipping/i.test(q.item) && /^AAG\b/i.test(q.job))) && !isShootLine(q.item), section: isShootLine(q.item) ? 'Other' : queueSection_(q.section, q.item, q.job), unit: 'Q:' + (q.job || q.item), jobRef: q.job, label: q.item,
      amount: q.amount, deferrable: false, source: 'Accrual', note: q.month < targetKey ? 'Accrued from ' + q.month : 'Accrual' };
    if (store === 'AAG') aagLines.push(l); else lines.push(l);
    billedRows.push(q.row);
  });

  // 1b. Old free-form Accruals tab: every row not struck through, unless Asana now bills it later
  var ws = asanaWorkspace_(cfg);
  var projects = resolveProjects_(cfg, ws, targetKey);
  var later = asanaLaterJobs_(cfg, ws, projects, targetKey);
  Object.keys(cfg.adjust).forEach(function (k) { // RTB Adjustments moves win over Asana
    var a = cfg.adjust[k];
    if (a.month && a.month > targetKey) later[k] = { month: a.month, request: k, adjust: true };
  });
  var oldTab = carryOldAccruals_(cfg, targetKey, lines, aagLines, later);

  cfg.recurring.forEach(function (rc) {
    if (rc.first && rc.first > targetKey) return;
    if (rc.last && rc.last < targetKey) return;
    lines.push({ store: cfg.aliases[rc.store] || rc.store, section: normSection_(rc.section), unit: 'R:' + rc.label,
      label: rc.label, amount: rc.amount, deferrable: false, source: 'Recurring', separate: /separate/i.test(rc.section) });
  });

  // 3. TV and Radio from Asana
  progress_('Step 2 of 6: reading TV and Radio projects in Asana…');
  var excluded = String(cfg.settings.EXCLUDE_BILLING_STATUSES || '').split(',').map(function (s) { return s.trim().toLowerCase(); }).filter(String);
  // Jobs moved from the Accruals tab to Accrual Queue are billed from the queue, never priced again.
  var queuedJobs = {};
  queue.forEach(function (q) {
    if (!/^Asana Billing Month is/.test(q.why)) return;
    var qp = parseJobName(q.item);
    if (qp) queuedJobs[qp.prefix + ' ' + qp.job] = 1;
  });
  var skippedQueued = [];
  var keep = function (t) {
    var st = String(customValue_(t, String(cfg.settings.ASANA_BILLING_STATUS_FIELD)) || '').toLowerCase();
    if (excluded.indexOf(st) >= 0) return false;
    var tp = parseJobName(t.name);
    if (tp) for (var n = Number(tp.job); n <= Number(tp.rangeEnd || tp.job); n++) {
      if (queuedJobs[tp.prefix + ' ' + n]) { skippedQueued.push(t.name); return false; }
    }
    return true;
  };

  var distUsed = {}; // request form + TV/Radio -> job already charged its distribution
  ['TV', 'Radio'].forEach(function (kind) {
    var tasks = asanaTasksForMonth_(cfg, ws, projects[kind.toUpperCase()], targetKey).filter(keep);
    tasks.forEach(function (t, ti) {
      progress_('Step 2 of 6: ' + kind + ' ' + (ti + 1) + ' of ' + tasks.length + ' — ' + t.name);
      var p = parseJobName(t.name);
      var first = String(t.name).split(/\s+/)[0].toUpperCase();
      if (!p) {
        if (cfg.storeByCode[first] || cfg.aliases[first]) {
          addJob_(cfg, lines, aagLines, resolvePayer(first, t.name, cfg), kind, 'T:' + t.gid,
            [{ label: t.name, amount: null, flag: 'No job number in Asana name — price manually' }]);
        }
        return;
      }
      var payer = resolvePayer(p.prefix, t.name, cfg);
      if (payer.kind === 'none') return;

      var req = null;
      try { req = readRequestDoc_(t.gid); } catch (e) { req = null; }
      var types = (req && req.types) || {};
      if (p.prefix === 'AAG') payer = resolvePayer(p.prefix, t.name, cfg, req && req.billingNote);

      // Spots: a single-spot name (NAS 2589-30-26), else the request form's JOB NUMBERS
      // within this task's range (TGR 3806-3807), else subtasks ending in ":".
      var spots = [];
      if (p.len) spots.push({ label: t.name, len: p.len });
      else {
        var lo = Number(p.job), hi = Number(p.rangeEnd || p.job);
        ((req && req.spots) || []).forEach(function (sp) {
          var n = Number(sp.job);
          if (n >= lo && n <= hi && !spots.some(function (x) { return x.job === sp.job; })) spots.push({ label: sp.label, len: sp.len, job: sp.job });
        });
        if (!spots.length) {
          var seen = {};
          asanaSubtasks_(t.gid).forEach(function (s) {
            var sp = parseSpotSubtask(s.name);
            if (sp && !seen[sp.job]) { seen[sp.job] = 1; spots.push({ label: sp.label, len: sp.len, job: sp.job }); }
          });
        }
      }
      var items = [];
      if (!spots.length) items.push({ label: t.name, amount: null, flag: 'Spots not found on request form or in subtasks — price manually' });
      spots.forEach(function (sp) {
        var job = (/\b(\d{4})-/.exec(sp.label) || [])[1];
        var formType = types[job];
        var pr = /^xx$/i.test(sp.len) ? { amount: null, flag: 'Length is XX — price manually' }
          : (kind === 'TV' ? priceTvSpot(sp.label, sp.len, cfg.rates, formType) : priceRadioSpot(sp.label, sp.len, cfg.rates));
        var note = pr.kind ? (pr.kind === 'Rev V Only' ? 'Rev V Only' : ':' + Number(sp.len) + ' ' + pr.kind) : '';
        if (formType) note += ' (form: ' + formType + ')';
        items.push({ label: sp.label, amount: pr.amount, flag: pr.flag, note: note });
      });
      // Translation: Hispanic spots are charged per script. Vertical versions share their spot's script.
      var trans = translationScripts(t.name, spots);
      if (trans) items.push({ label: 'Translations x' + trans, amount: trans * cfg.rates.RATE_TRANSLATION,
        note: trans + ' x $' + cfg.rates.RATE_TRANSLATION + ' (Hispanic script translation)' });
      // Shipping: DISTRIBUTION on the request form (TV/AMPLIFI/DROPBOX for TV, RADIO UPLOAD for Radio),
      // else the Asana "Deliveries" field, else highlighted for a manual count.
      var shipRate = kind === 'TV' ? cfg.rates.RATE_TV_SHIP : cfg.rates.RATE_RADIO_SHIP;
      var distName = kind === 'TV' ? 'TV/Amplifi/Dropbox' : 'Radio Upload';
      var formQty = req && !req.error && req.found ? req.dist[kind === 'TV' ? 'tv' : 'radio'] : undefined;
      var deliveries = customValue_(t, new RegExp('^' + String(cfg.settings.DELIVERIES_FIELD_NAME || 'Deliveries'), 'i'));
      var distKey = req && req.docId ? req.docId + ':' + kind : null;
      if (distKey && distUsed[distKey]) {
        // Same request form as an earlier task: its spots are listed with that task, under one shipping line.
      } else if (typeof formQty === 'number') {
        if (distKey) distUsed[distKey] = t.name;
        items.push({ label: 'Shipping', amount: formQty * shipRate, note: formQty + ' x $' + shipRate + ' (' + distName + ' on request form)' });
      } else if (typeof deliveries === 'number') {
        items.push({ label: 'Shipping', amount: deliveries * shipRate, note: deliveries + ' x $' + shipRate });
      } else {
        var why = !req ? 'No request form attached' : req.error ? req.error : distName + ' is blank on the request form';
        items.push({ label: 'Shipping', amount: null, flag: why + ' — enter # of deliveries x $' + shipRate });
      }
      addJob_(cfg, lines, aagLines, payer, kind, distKey ? 'D:' + distKey : 'T:' + t.gid, items, payer.flag);
    });
  });

  // 4. Art from Toggl hours
  progress_('Step 3 of 6: reading Art projects and request forms…');
  var art = buildArt_(cfg, ws, projects, targetKey, keep, log);
  art.forEach(function (j) { addJob_(cfg, lines, aagLines, j.payer, 'Digital/Art', 'A:' + j.key, j.items, j.payer.flag); });

  // 4b. Spots carried in from earlier months: list each request's spots together under one header
  progress_('Step 3 of 6: pairing carried-over spots by request…');
  var paired = groupCarriedByRequest_(lines, projects, cfg);
  if (paired.changed) log.push(paired.changed + ' carried-over TV/Radio line(s) paired with the other spots on their request.');
  if (paired.translations) log.push(paired.translations + ' translation charge(s) added to carried-over Hispanic requests that had none.');

  // 5. Fit each store under budget
  progress_('Step 4 of 6: fitting each store under its budget…');
  var results = {};
  var newQueue = [];
  cfg.stores.forEach(function (s) {
    if (s.code === 'AAG') return;
    var mine = lines.filter(function (l) { return l.store === s.code; });
    // Broken-out charges (e.g. TCC shoot and talent usage) are listed under the COST line and never count toward the budget.
    var sepStores = String(cfg.settings.SEPARATE_SHOOT_STORES == null ? 'TCC' : cfg.settings.SEPARATE_SHOOT_STORES)
      .toUpperCase().split(/[\s,]+/).filter(String);
    var sep = mine.filter(function (l) { return l.separate || (isShootLine(l.label) && sepStores.indexOf(s.code) >= 0); });
    mine = mine.filter(function (l) { return sep.indexOf(l) < 0; });
    mine.forEach(function (l) {
      var p = l.deferrable && parseJobName(/^shipping|^translation/i.test(l.label) ? l.jobRef : l.label);
      var a = p && cfg.adjust[p.prefix + ' ' + p.job];
      if (a && a.parts) l.forceSplit = a.parts;
    });
    var fit = fitBudget(mine, s.budget, 0, Number(cfg.settings.MAX_INSTALLMENTS || 3));
    fit.separate = sep;
    results[s.code] = fit;
    fit.queued.forEach(function (q) {
      newQueue.push([s.code, q.line.label, q.line.amount, addMonths(targetKey, q.monthOffset), q.line.section,
        q.line.unit, q.forced ? 'Installment ' + q.n + ' of ' + q.of + ' (set on RTB Adjustments in ' + targetKey + ')' : q.n ? 'Installment ' + q.n + ' of ' + q.of + ' (over budget in ' + targetKey + ')' : 'Moved — over budget in ' + targetKey, 'Open', '']);
    });
  });

  // 7. Write the tab, then update the queue
  progress_('Step 5 of 6: writing the "' + tabNameFor(targetKey) + '" tab…');
  var tabName = tabNameFor(targetKey);
  var legacy = [];
  writeTab_(cfg, targetKey, tabName, aagLines, results, legacy);
  progress_('Step 6 of 6: updating Accrual Queue and the Accruals tab…');
  markQueueBilled_(billedRows, tabName);
  if (newQueue.length) {
    var q = SpreadsheetApp.getActive().getSheetByName(TAB_QUEUE);
    q.getRange(q.getLastRow() + 1, 1, newQueue.length, 9).setValues(newQueue);
  }
  var blockRows = writeAccrualsBlock_(targetKey, tabName, tidy.prevLabels);

  var flagged = 0;
  Object.keys(results).forEach(function (c) { results[c].lines.forEach(function (l) { if (l.amount == null || l.flag) flagged++; }); });
  var over = Object.keys(results).filter(function (c) { return /OVER/.test(results[c].status); });
  var adjusted = Object.keys(results).filter(function (c) { return !/OVER/.test(results[c].status) && results[c].actions.length; });
  log.push(billedRows.length + ' accrual line(s) pulled into this month.');
  log.push(newQueue.length + ' line(s) moved to future months (see Accrual Queue).');
  if (adjusted.length) log.push('Were over budget, now within it after splitting jobs over later months (TOTAL in yellow) — tell Jess: ' + adjusted.join(', '));
  if (over.length) log.push('STILL over budget (TOTAL in red) — notify Jess: ' + over.join(', '));
  log.push(flagged + ' line(s) highlighted yellow need a price or a delivery count.');
  if (skippedQueued.length) log.push('Not priced from Asana (already on Accrual Queue): ' + skippedQueued.join('; ') + '.');
  if (oldTab.moved) log.push(oldTab.moved + ' old Accruals tab item(s) moved to Accrual Queue for a later month, as set in Asana or on RTB Adjustments: ' + oldTab.movedJobs.join('; ') + '.');
  if (oldTab.carried || oldTab.skipped) log.push(oldTab.carried + ' item(s) from the old Accruals tab (not struck through) carried into this month' +
    (oldTab.skipped ? '; ' + oldTab.skipped + ' already billed on an earlier tab were skipped' : '') + '.');
  if (tidy.deleted) log.push('Accruals tab: ' + tidy.deleted + ' struck-through row(s) from earlier months deleted.');
  if (blockRows) log.push('Accruals tab: ' + blockRows + ' accrual line(s) listed at the top (struck = billed this month).');
  if (shootsSeeded) log.push(shootsSeeded + ' shoot installment(s) added to Accrual Queue.');
  try { log.push(rateCheck_(cfg, targetKey, true).summary); } catch (e) { log.push('Rate check could not run: ' + e.message); }
  return { summary: log.join('\n\n') };
}

/**
 * Carried-over TV/Radio lines (Accrual Queue, old Accruals tab) arrive one per spot. Spots from one
 * request share an Asana task named with their range (TCC 2501-2504 - GO - MYEE TV), so they are given
 * one unit and print under one header with their shipping and translation lines. Where Asana has no
 * range task, consecutive job numbers with the same installment count are treated as one request.
 */
function groupCarriedByRequest_(lines, projects, cfg) {
  var carried = lines.filter(function (l) { return (l.section === 'TV' || l.section === 'Radio') && /^[QO]:/.test(String(l.unit)); });
  if (!carried.length) return { changed: 0, translations: 0 };
  var index = asanaRequestIndex_(projects.TV.concat(projects.RADIO));
  var isExtra = function (l) { return /^(shipping|translation)/i.test(String(l.label).trim()); };
  var jobOf = function (s) { var m = /\b([A-Z]{2,6})\s+(\d{4})\b/.exec(String(s || '')); return m ? { prefix: m[1], n: Number(m[2]) } : null; };
  var jobUnit = {}, last = {}, changed = 0;
  carried.forEach(function (l) {
    var slot = l.store + '|' + l.section;
    if (isExtra(l)) {
      var ref = jobOf(l.jobRef);
      var u = (ref && jobUnit[l.store + '|' + ref.n]) || (last[slot] && last[slot].unit);
      if (u && u !== l.unit) { l.unit = u; changed++; }
      if (last[slot]) last[slot].closed = true; // a shipping line ends its request
      return;
    }
    var j = jobOf(l.label), inst = parseInstallment(l.label), of = inst ? inst.of : 0;
    if (!j) { last[slot] = { unit: l.unit }; return; }
    var key = index[j.prefix + ' ' + j.n], unit;
    var prev = last[slot];
    if (key) unit = 'REQ:' + l.store + ':' + key;
    else if (prev && prev.n === j.n - 1 && prev.of === of && !prev.closed) unit = prev.unit;
    else unit = l.unit;
    if (unit !== l.unit) { l.unit = unit; changed++; }
    jobUnit[l.store + '|' + j.n] = unit;
    last[slot] = { unit: unit, n: j.n, of: of };
  });

  // A whole (not installment) carried Hispanic request with no translation line gets one, per script.
  var byUnit = {}, order = [];
  carried.forEach(function (l) { if (!byUnit[l.unit]) { byUnit[l.unit] = []; order.push(l.unit); } byUnit[l.unit].push(l); });
  var added = 0;
  order.forEach(function (u) {
    var ls = byUnit[u];
    if (ls.some(function (l) { return /^translation/i.test(String(l.label).trim()) || parseInstallment(l.label); })) return;
    var spots = ls.filter(function (l) { return !isExtra(l); });
    var n = translationScripts('', spots);
    if (!n) return;
    var lastSpot = spots[spots.length - 1];
    lines.splice(lines.indexOf(lastSpot) + 1, 0, { store: lastSpot.store, section: lastSpot.section, unit: u, label: 'Translations x' + n,
      amount: n * cfg.rates.RATE_TRANSLATION, deferrable: false, source: 'Accrual', shared: lastSpot.shared,
      note: n + ' x $' + cfg.rates.RATE_TRANSLATION + ' (Hispanic script translation — added, none was carried)' });
    added++;
  });
  return { changed: changed, translations: added };
}

/** prefix + job number -> its request's range, from Asana TV/Radio task names like 'TCC 2616-2619 - ...'. */
function asanaRequestIndex_(projectGids) {
  var index = {};
  projectGids.forEach(function (gid) {
    asanaProjectTasks_(gid).forEach(function (t) {
      var m = /^([A-Z]{2,6}(?:\/[A-Z]{2,6})*)\s+(\d{4})-(\d{4})\b/.exec(String(t.name || '').trim());
      if (!m) return;
      var lo = Number(m[2]), hi = Number(m[3]);
      if (!(hi > lo && hi - lo <= 30)) return;
      m[1].split('/').forEach(function (p) {
        for (var n = lo; n <= hi; n++) index[p + ' ' + n] = p + ' ' + lo + '-' + hi;
      });
    });
  });
  return index;
}

/** Adds a job's lines to the right store(s), splitting shared AAG jobs into equal shares. */
function addJob_(cfg, lines, aagLines, payer, section, unit, items, flag) {
  if (payer.kind === 'store') {
    items.forEach(function (it) {
      lines.push({ store: payer.shares[0], section: section, unit: unit, label: it.label, amount: it.amount,
        deferrable: true, flag: it.flag || flag, note: it.note, source: 'Asana' });
    });
    return;
  }
  if (payer.kind === 'aag') {
    items.forEach(function (it) {
      aagLines.push({ store: 'AAG', section: section, unit: unit, label: it.label, amount: it.amount, billToAag: !flag,
        flag: it.flag || flag, note: it.note });
    });
    return;
  }
  // shared job
  var counts = shareCounts(payer.shares, cfg);
  var nShares = payer.shares.length;
  var who = payer.group ? payer.group + ' (' + payer.shares.join(', ') + ')' : payer.shares.join(', ');
  // Show the split in the line name (as on past tabs) when it came from the form or the default.
  var allStores = payer.group === 'All locations';
  var suffix = payer.source === 'default' || (payer.source === 'splits' && allStores) ? ' (Split between all locations)'
    : payer.source === 'form' || payer.source === 'splits' ? ' (Bill across ' + payer.shares.join(', ') + ')' : '';
  var why = payer.source === 'form' ? ' — from request form billing notes'
    : payer.source === 'splits' ? ' — stores set on the RTB Splits tab'
    : payer.source === 'default' ? ' — no split noted, so split across all stores' : '';
  items.forEach(function (it) {
    if (suffix && !/split|bill (across|evenly)/i.test(it.label)) it = Object.assign({}, it, { label: it.label + suffix });
    var share = it.amount == null ? null : round2(it.amount / nShares);
    aagLines.push({ store: 'AAG', section: section, unit: unit, label: it.label, amount: share, full: it.amount,
      flag: it.flag, note: 'Split ' + nShares + ' ways: ' + who + why + (it.note ? ' — ' + it.note : '') });
    Object.keys(counts).forEach(function (store) {
      if (!cfg.storeByCode[store]) return;
      lines.push({ store: store, section: section, unit: unit + ':' + store, label: it.label + (counts[store] > 1 ? ' (x' + counts[store] + ' shares)' : ''),
        amount: share == null ? null : round2(share * counts[store]), deferrable: false, flag: it.aagOnlyFlag ? null : it.flag,
        note: 'Shared: ' + who, source: 'Asana', shared: true });
    });
  });
}

/** Art jobs: Toggl hours in the billing window, named from Asana. */
function togglWindow_(cfg, targetKey) {
  var k = parseMonthKey(targetKey);
  var prev = parseMonthKey(addMonths(targetKey, -1));
  var pad = function (n) { return (n < 10 ? '0' : '') + n; };
  var start = prev.y + '-' + pad(prev.m) + '-' + pad(Number(cfg.settings.TOGGL_WINDOW_START_DAY || 24));
  var endDate = new Date(k.y, k.m - 1, Number(cfg.settings.TOGGL_WINDOW_END_DAY || 23));
  var today = new Date();
  if (today < endDate) endDate = today;
  return { start: start, end: Utilities.formatDate(endDate, Session.getScriptTimeZone(), 'yyyy-MM-dd') };
}

// AAG Billing > Check Toggl time… : lists every Toggl entry the build would see, on a "Toggl Check" tab.
function menuTogglCheck() {
  var ui = SpreadsheetApp.getUi();
  ensureConfigTabs_();
  var now = new Date();
  var r = ui.prompt('Check Toggl time', 'Which billing month? (YYYY-MM)', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  var key = r.getResponseText().trim() || monthKey(now.getFullYear(), now.getMonth() + 1);
  var cfg = loadConfig_();
  var w = togglWindow_(cfg, key);
  var t = togglHoursByJob_(cfg, w.start, w.end);
  var ss = SpreadsheetApp.getActive();
  var sh = ss.getSheetByName('Toggl Check') || ss.insertSheet('Toggl Check', ss.getNumSheets());
  sh.clear();
  var total = t.all.reduce(function (a, e) { return a + e.hours; }, 0);
  var rows = [['Toggl ' + w.start + ' to ' + w.end + ': ' + t.all.length + ' entries, ' + total.toFixed(2) + ' hrs, ' + t.pages + ' page(s) read', '', '', '', '', ''],
    ['Date', 'Who', 'Description', 'Project (archived included)', 'Hours', 'Job number found']];
  t.all.sort(function (a, b) { return (a.job || 'zzz').localeCompare(b.job || 'zzz') || a.date.localeCompare(b.date); })
    .forEach(function (e) { rows.push([e.date, String(e.user), e.description, e.project, Math.round(e.hours * 100) / 100, e.job || 'NONE — not billed']); });
  sh.getRange(1, 1, rows.length, 6).setValues(rows);
  sh.getRange(1, 1, 2, 6).setFontWeight('bold');
  sh.autoResizeColumns(1, 6);
  ss.setActiveSheet(sh);
}

// Art: hours and deployments come from each Asana Art task's request form (Google Doc):
//   (DESIGN + DEVELOPMENT [+ CONQUEST + FLASH/DEV]) x hourly rate,
//   EB Conquest + EB CRM boxes = deployments (one free per client each month, on its first EB project only),
//   WB projects: .25 hr off (2 hrs or less) or .50 hr off (over 2 hrs), highest WB project (most hours) per client each month,
//   Animate/WBV box = animated banners at RATE_ANIMATED each.
// Toggl is only used when a task has no form or the form has no hours.
function buildArt_(cfg, ws, projects, targetKey, keep, log) {
  var w = togglWindow_(cfg, targetKey);
  var toggl = null;
  var getToggl = function () {
    if (toggl) return toggl;
    try { toggl = togglHoursByJob_(cfg, w.start, w.end); log.push('Toggl hours (backup for jobs without a form): ' + w.start + ' to ' + w.end + '.'); }
    catch (e) { toggl = { byJob: {}, unmatched: [] }; log.push('Toggl not read: ' + e.message); }
    return toggl;
  };
  var togglHours = function (j) {
    var t = getToggl().byJob, h = 0;
    Object.keys(t).forEach(function (k) { if (t[k].job === j.job && (!t[k].prefix || t[k].prefix === j.prefix)) h += t[k].hours; });
    return h;
  };

  var isOurs = function (prefix) { return prefix && (prefix === 'AAG' || cfg.storeByCode[prefix] || cfg.aliases[prefix]); };
  var jobs = [];
  asanaTasksForMonth_(cfg, ws, projects.ART, targetKey).filter(keep).forEach(function (t) {
    var p = parseJobName(t.name);
    if (p && isOurs(p.prefix)) jobs.push({ gid: t.gid, job: p.job, prefix: p.prefix, name: t.name, artType: p.artType });
  });
  jobs.sort(function (a, b) { return a.job.localeCompare(b.job); });

  var step = Number(cfg.settings.HOURS_ROUNDING || 0.25);
  var rate = cfg.rates.RATE_ART_HOUR || 80;
  var deployRate = cfg.rates.RATE_EB_DEPLOY || 175;
  var animRate = cfg.rates.RATE_ANIMATED || 50;
  var wbDone = {}, freeUsed = {}, out = [], priced = [], forms = 0, noForm = 0;

  jobs.forEach(function (j, ji) {
    progress_('Step 3 of 6: Art ' + (ji + 1) + ' of ' + jobs.length + ' — ' + j.name);
    if (resolvePayer(j.prefix, j.name, cfg).kind === 'none') return;
    var req = null;
    try { req = readRequestDoc_(j.gid); } catch (e) { req = { error: e.message }; }
    var payer = resolvePayer(j.prefix, j.name, cfg, req && req.billingNote);
    // One WM discount and one free EB deployment per client each month. The client is the job's
    // prefix (BGMC, CHEV and CGR are separate clients even though they bill on one block); an AAG
    // job paid by one store counts as that store's.
    var storeKey = payer.kind === 'store' ? (j.prefix === 'AAG' ? payer.shares[0] : j.prefix) : 'AAG';

    var hours, source, flag = null, deploys = 0, anim = 0, notes = [];
    if (req && !req.error && req.found) {
      forms++;
      hours = req.totalHours;
      deploys = (req.qty.ebConquest || 0) + (req.qty.ebCrm || 0);
      anim = req.qty.animate || 0;
      var hs = req.hours, parts = [];
      if (hs.design) parts.push('Design ' + hs.design);
      if (hs.development) parts.push('Dev ' + hs.development);
      if (hs.conquest) parts.push('Conquest ' + hs.conquest);
      if (hs.flash) parts.push('Flash/Dev ' + hs.flash);
      source = 'Request form: ' + (parts.join(' + ') || 'no hours');
      if (!hours) {
        hours = roundHours(togglHours(j), step);
        source += hours ? '; ' + hours + ' hrs from Toggl' : '';
        if (!hours && !deploys && !anim) flag = 'No hours on request form or in Toggl — price manually';
        else if (!hours) flag = 'No design hours on request form — confirm';
      }
    } else {
      noForm++;
      hours = roundHours(togglHours(j), step);
      source = (req && req.error ? req.error : 'No request form attached in Asana') + (hours ? '; ' + hours + ' hrs from Toggl' : '');
      if (j.artType === 'EB') deploys = 1;
      flag = hours ? 'No request form — hours from Toggl, confirm' : 'No request form and no Toggl time — price manually';
    }
    notes.push(source);

    priced.push({ j: j, payer: payer, storeKey: storeKey, hours: hours, deploys: deploys, anim: anim, notes: notes, flag: flag });
  });

  // One WM discount per client: its own highest WB project (most hours; or, if none has hours yet,
  // its first WB project, with a note to take it off when pricing). One free deployment per client:
  // its own first EB project with deployments. AAG jobs never get either.
  var wbOn = /^y/i.test(String(cfg.settings.APPLY_WB_DISCOUNT));
  priced.forEach(function (x) {
    if (!wbOn || x.j.artType !== 'WB' || x.payer.kind !== 'store' || x.j.prefix === 'AAG') return; // the client's own projects only, never an AAG job
    var cur = wbDone[x.storeKey];
    if (!cur || (x.hours || 0) > (cur.hours || 0)) wbDone[x.storeKey] = x; // most hours wins; a tie keeps the first
  });
  priced.forEach(function (x) {
    if (x.j.artType === 'EB' && x.payer.kind === 'store' && x.j.prefix !== 'AAG' && x.deploys > 0 && !freeUsed[x.storeKey]) freeUsed[x.storeKey] = x; // never an AAG job
  });

  priced.forEach(function (x) {
    var j = x.j, hours = x.hours, notes = x.notes, flag = x.flag, label = j.name;
    if (wbDone[x.storeKey] === x) {
      if (hours > 0) {
        var off = wbDiscountHours(hours);
        hours = Math.max(0, hours - off);
        label += ' (' + off.toFixed(2).replace(/^0/, '') + ' WM Discount)';
        notes.push('less ' + off + ' hr complimentary banner credit');
      } else {
        label += ' (WM Discount)';
        notes.push("this client's WM discount: take .25 hr off (2 hrs or less) or .50 hr (over 2 hrs) when pricing");
      }
    }
    var amount = hours * rate;
    if (x.deploys) {
      var free = freeUsed[x.storeKey] === x ? 1 : 0;
      if (free) label += ' - 1 Free EB Deployment';
      var charged = x.deploys - free;
      amount += charged * deployRate;
      notes.push(x.deploys + ' deployment' + (x.deploys > 1 ? 's' : '') + (free ? ' (1 free)' : '') + (charged ? ' = ' + charged + ' x $' + deployRate : ''));
    }
    notes.unshift(hours + ' hrs x $' + rate);
    var items = [{ label: label, amount: (amount || flag) ? round2(amount) : 0, note: notes.join('; '), flag: flag }];
    if (x.anim) items.push({ label: j.name + ' - ' + x.anim + 'x Animated Banners', amount: round2(x.anim * animRate), note: x.anim + ' x $' + animRate });
    out.push({ key: j.prefix + '-' + j.job, payer: x.payer, items: items });
  });

  log.push('Art: ' + forms + ' job(s) priced from request forms' + (noForm ? ', ' + noForm + ' without a form (highlighted).' : '.'));
  if (toggl && toggl.unmatched.length) {
    var hrs = toggl.unmatched.reduce(function (a, u) { return a + u.hours; }, 0);
    log.push(toggl.unmatched.length + ' Toggl entries (' + hrs.toFixed(2) + ' hrs) have no job number.');
  }
  return out;
}

/* ----------------------------- Queue ----------------------------- */

function readQueue_() {
  var sh = SpreadsheetApp.getActive().getSheetByName(TAB_QUEUE);
  var vals = sh.getDataRange().getValues();
  var out = [];
  for (var i = 1; i < vals.length; i++) {
    var r = vals[i];
    if (!r[0] && !r[1]) continue;
    out.push({ row: i + 1, store: String(r[0]).trim().toUpperCase(), item: String(r[1]), amount: r[2] === '' ? null : Number(r[2]),
      month: normKey_(r[3]), section: r[4], job: String(r[5] || ''), why: String(r[6] || ''), status: String(r[7] || 'Open').trim() || 'Open' });
  }
  return out;
}

function markQueueBilled_(rows, tabName) {
  var sh = SpreadsheetApp.getActive().getSheetByName(TAB_QUEUE);
  sh.getRange('I:I').setNumberFormat('@'); // keep "December 26" as text, not a date
  rows.forEach(function (r) { sh.getRange(r, 8, 1, 2).setValues([['Billed', tabName]]); });
}

// "Billed on tab" may hold text ("December 26") or a date Sheets made from it (12/26/2026).
function tabNameOf_(v) {
  if (Object.prototype.toString.call(v) === '[object Date]') return MONTH_NAMES[v.getMonth()] + ' ' + v.getDate();
  return String(v || '').trim();
}

/** Open Accrual Queue lines for a job moved on RTB Adjustments get that job's new month. */
function applyAdjustMoves_(cfg, targetKey) {
  var sh = SpreadsheetApp.getActive().getSheetByName(TAB_QUEUE);
  if (!sh || sh.getLastRow() < 2) return 0;
  var vals = sh.getDataRange().getValues(), n = 0;
  for (var i = 1; i < vals.length; i++) {
    if (String(vals[i][7]).trim() !== 'Open') continue;
    var month = normKey_(vals[i][3]);
    if (!month || month > targetKey) continue;
    var p = parseJobName(/^shipping|^translation/i.test(String(vals[i][1])) ? vals[i][5] : vals[i][1]) || parseJobName(vals[i][5]);
    var a = p && cfg.adjust[p.prefix + ' ' + p.job];
    if (!a || !a.month || a.month <= targetKey) continue;
    sh.getRange(i + 1, 4).setValue(a.month);
    n++;
  }
  return n;
}

function reopenQueueFor_(tabName) {
  var sh = SpreadsheetApp.getActive().getSheetByName(TAB_QUEUE);
  if (!sh) return;
  var vals = sh.getDataRange().getValues();
  for (var i = vals.length - 1; i >= 1; i--) {
    if (tabNameOf_(vals[i][8]) === tabName) sh.getRange(i + 1, 8, 1, 2).setValues([['Open', '']]);
    // Lines this tab pushed into later months are removed; the rebuild recreates them.
    if (/over budget in |set on RTB Adjustments in /.test(String(vals[i][6])) && String(vals[i][6]).indexOf(monthKeyFromTabName(tabName)) >= 0 && String(vals[i][7]) === 'Open') {
      sh.deleteRow(i + 1);
    }
  }
}

/**
 * Old free-form "Accruals" tab. Every row with an amount that is NOT struck through is
 * billed in the month being built. Struck-through rows are treated as already billed.
 * The shoot sheets further down (pictures) are handled through Accrual Queue instead.
 * Each carried row is logged once in Accrual Queue (status "Carried"), so it is not
 * billed again next month even if nobody strikes it through.
 */
function carryOldAccruals_(cfg, targetKey, lines, aagLines, later) {
  var out = { carried: 0, skipped: 0, moved: 0, movedJobs: [] };
  later = later || {};
  var ss = SpreadsheetApp.getActive();
  var sh = ss.getSheetByName('Accruals');
  if (!sh || sh.getLastRow() < 1) return out;
  var tabName = tabNameFor(targetKey);
  var range = sh.getRange(1, 1, sh.getLastRow(), 4);
  var vals = range.getValues(), fonts = range.getFontLines();

  // What was carried before: job key -> the tab it went to.
  var q = ss.getSheetByName(TAB_QUEUE), qv = q.getDataRange().getValues(), seen = {};
  for (var i = 1; i < qv.length; i++) {
    if (String(qv[i][7]).trim() === 'Carried') seen[String(qv[i][5])] = { row: i + 1, note: String(qv[i][6]) };
  }
  var newRows = [], strike = [], marks = [];
  var section = null, lastJob = null, n = {};
  var moving = null; // TV/Radio request being moved to a later month; ends with a Shipping row
  var endMove = function () {
    if (moving && !moving.shipped && !moving.adjust) newRows = newRows.concat(movedRows_(cfg, moving, 'Shipping', 0, ' — no shipping; $0 row kept so it is not missed'));
    moving = null;
  };
  for (var r = 0; r < vals.length; r++) {
    var label = String(vals[r][0] || '').replace(/\s+/g, ' ').trim();
    var amt = vals[r][2];
    if (/shoot sheet|^subject:|autoflyte/i.test(label)) break; // shoot pictures and reminders start here
    if (!label && amt === '') { endMove(); section = null; lastJob = null; continue; }
    if (/^(tv|radio|digital|art|digital\/art)$/i.test(label)) { endMove(); section = normSection_(label); lastJob = null; continue; }
    if (typeof amt !== 'number' || !label) continue;
    var struck = fonts[r][0] === 'line-through' || fonts[r][2] === 'line-through';
    var isShip = /^shipping/i.test(label);
    var p = parseJobName(label);
    if (!isShip) lastJob = { label: label, p: p };
    if (struck) continue; // already billed

    // Asana's Billing Month for this job is after the month being built: queue it for that month.
    var jp0 = isShip ? (lastJob && lastJob.p) : p;
    var laterMonth = jp0 && later[jp0.prefix + ' ' + jp0.job];
    if (moving && (isShip ? !laterMonth : moving.request !== (laterMonth && laterMonth.request))) endMove();
    if (laterMonth) {
      var sec0 = section || (p && p.artType ? 'Digital/Art' : p && p.len ? 'TV' : jp0.len ? 'TV' : 'Other');
      var mv = moving || { month: laterMonth.month, request: laterMonth.request, adjust: laterMonth.adjust, section: sec0, payer: oldTabPayer_(cfg, jp0.prefix, lastJob.label), tabName: tabName };
      mv.job = laterMonth.request;
      newRows = newRows.concat(movedRows_(cfg, mv, label, amt, ''));
      if (isShip) mv.shipped = true;
      moving = (sec0 === 'TV' || sec0 === 'Radio') && !isShip ? mv : null;
      if (!isShip) { out.moved++; out.movedJobs.push(label.split(' - ')[0] + ' → ' + laterMonth.month); }
      strike.push(r + 1);
      var k0 = 'Accruals tab: ' + label + ' | ' + amt;
      if (seen[k0]) marks.push(seen[k0].row); // carried by an earlier build of this month: no longer
      continue;
    }
    endMove();
    if (amt === 0) { strike.push(r + 1); continue; } // nothing to bill; struck so next month's run removes it

    var key = 'Accruals tab: ' + label + ' | ' + amt;
    n[key] = (n[key] || 0) + 1;
    if (n[key] > 1) key += ' #' + n[key]; // same text twice (e.g. two "Shipping 0")
    var prev = seen[key];
    strike.push(r + 1);
    if (prev && prev.note.indexOf(tabName) < 0) { out.skipped++; continue; } // billed on an earlier tab
    if (!prev) newRows.push(['', label, amt, targetKey, section || '', key, 'Old Accruals tab row — carried to ' + tabName, 'Carried', '']);

    var jp = isShip ? (lastJob && lastJob.p) : p;
    var prefix = jp ? jp.prefix : String(label.split(/\s+/)[0]).toUpperCase();
    var sec = section || (p && p.artType ? 'Digital/Art' : p && p.len ? 'TV' : 'Other');
    var payer = oldTabPayer_(cfg, prefix, label + (isShip && lastJob ? ' ' + lastJob.label : ''));
    var item = { label: label, amount: amt, note: 'From old Accruals tab' + (vals[r][3] ? ' (' + vals[r][3] + ')' : '') };
    if (payer.kind === 'store') {
      lines.push({ store: payer.shares[0], section: sec, unit: 'O:' + key, jobRef: isShip && lastJob ? lastJob.label : label, label: label, amount: amt,
        deferrable: false, note: item.note, source: 'Accrual', shared: prefix === 'AAG' });
    } else if (payer.kind === 'aag') {
      aagLines.push({ store: 'AAG', section: sec, unit: 'O:' + key, label: label, amount: amt, billToAag: !payer.flag,
        flag: payer.flag, note: item.note });
    } else {
      // A split AAG line. Amounts with cents (496.67) were already written as one store's share.
      var cents = Math.round(amt * 100) % 100 !== 0;
      if (cents) {
        var full = amt * payer.shares.length;
        item.amount = Math.abs(full - Math.round(full)) < 0.05 ? Math.round(full) : round2(full); // 496.67 x 3 -> 1490
      }
      // Not highlighted; the note in column F says how the amount was read.
      item.note += ' — ' + (cents ? amt + ' read as each store\'s share' : amt + ' read as the full cost');
      addJob_(cfg, lines, aagLines, payer, sec, 'O:' + key, [item]);
    }
    out.carried++;
  }
  endMove();
  marks.forEach(function (row) { q.getRange(row, 7, 1, 2).setValues([['Old Accruals tab row — moved to a later month (Asana Billing Month or RTB Adjustments)', 'Moved']]); });
  if (newRows.length) q.getRange(q.getLastRow() + 1, 1, newRows.length, 9).setValues(newRows);
  // Strike through what moved into this month; the next month's run deletes struck rows.
  if (strike.length) sh.getRangeList(strike.map(function (x) { return 'A' + x + ':C' + x; })).setFontLine('line-through');
  out.struck = strike.length;
  return out;
}

function oldTabPayer_(cfg, prefix, text) {
  var payer = resolvePayer(prefix, text, cfg);
  if (payer.kind === 'none') payer = { kind: 'aag', shares: [], flag: 'From old Accruals tab — store not recognised, place by hand' };
  return payer;
}

/** Accrual Queue rows (one per paying store) for an old Accruals tab line moved to a later month. */
function movedRows_(cfg, mv, label, amt, why) {
  var tmp = [], tmpAag = [];
  var item = { label: label, amount: amt };
  if (mv.payer.kind === 'split' && Math.round(amt * 100) % 100 !== 0) item.amount = round2(amt * mv.payer.shares.length); // a share, not the full cost
  addJob_(cfg, tmp, tmpAag, mv.payer, mv.section, 'MOVE', [item]);
  var rows = mv.payer.kind === 'split' ? tmp : tmp.concat(tmpAag);
  return rows.map(function (l) {
    return [l.store, label + (l.label.indexOf(label) === 0 ? l.label.slice(label.length).replace(/ \((Split|Bill) [^)]*\)/, '') : ''), l.amount, mv.month,
      mv.section, mv.job, (mv.adjust ? 'Set on RTB Adjustments to bill in ' + mv.month : 'Asana Billing Month is ' + mv.month) + ' — moved from the Accruals tab (' + mv.tabName + ' build)' + why, 'Open', ''];
  });
}

/**
 * Jobs whose Asana Billing Month is after the month being built: "PREFIX NNNN" -> {month, request}.
 * Reads this year's TV and Radio projects and next year's TV, Radio and Art projects.
 */
function asanaLaterJobs_(cfg, ws, projects, targetKey) {
  var out = {}, k = parseMonthKey(targetKey);
  var lists = [{ gids: [projects.TV[0], projects.RADIO[0]], year: k.y }];
  var next = [];
  ['TV', 'RADIO', 'ART'].forEach(function (kind) {
    var gid = asanaFindProject_(ws, String(cfg.settings['ASANA_' + kind + '_PROJECT_NAME']).replace('{YEAR}', k.y + 1));
    if (gid) next.push(gid);
  });
  if (next.length) lists.push({ gids: next, year: k.y + 1 });
  var months = MONTH_NAMES.map(function (m) { return m.slice(0, 3).toLowerCase(); });
  lists.forEach(function (list) {
    list.gids.forEach(function (gid) {
      asanaProjectTasks_(gid).forEach(function (t) {
        var f = (t.custom_fields || []).filter(function (c) { return c.gid === String(cfg.settings.ASANA_BILLING_MONTH_FIELD); })[0];
        var mi = f && f.display_value ? months.indexOf(String(f.display_value).trim().slice(0, 3).toLowerCase()) : -1;
        if (mi < 0) return;
        var key = monthKey(list.year, mi + 1);
        if (key <= targetKey) return;
        var m = /^([A-Z]{2,6}(?:\/[A-Z]{2,6})*)\s+(\d{4})(?:-(\d{4}))?\b/.exec(String(t.name || '').trim());
        if (!m) return;
        var lo = Number(m[2]), hi = m[3] ? Number(m[3]) : lo;
        if (hi < lo || hi - lo > 30) hi = lo;
        m[1].split('/').forEach(function (p) {
          for (var n = lo; n <= hi; n++) out[p + ' ' + n] = { month: key, request: p + ' ' + lo + (hi > lo ? '-' + hi : '') };
        });
      });
    });
  });
  return out;
}

/** Every top-level task in a project (name and custom fields), read once per build. */
var PROJECT_TASKS_ = {};
function asanaProjectTasks_(gid) {
  if (PROJECT_TASKS_[gid]) return PROJECT_TASKS_[gid];
  var all = [], offset = null;
  for (var page = 0; page < 40; page++) {
    var r = asanaGet_('/projects/' + gid + '/tasks', { opt_fields: 'name,custom_fields.gid,custom_fields.display_value', limit: 100, offset: offset });
    all = all.concat(r.data || []);
    offset = r.next_page && r.next_page.offset;
    if (!offset) break;
  }
  return (PROJECT_TASKS_[gid] = all);
}

/* ------------------------- Accruals tab upkeep ------------------------- */

var ACC_TAB = 'Accruals';
var ACC_TITLE = 'Accrued to later months — written by AAG Billing each build (change amounts on the Accrual Queue tab)';
var ACC_END = 'End of AAG Billing accruals';
var ACC_BLUE = '#b8cce4';

// Rows above the shoot-sheet pictures / AutoFlyte note are the editable part of the tab.
function accrualsRegionEnd_(vals) {
  for (var i = 0; i < vals.length; i++) if (/shoot sheet|^subject:|autoflyte/i.test(String(vals[i][0]))) return i;
  return vals.length;
}
function isAccHeader_(t) { return /^(tv|radio|digital|art|digital\/art|other)$/i.test(String(t).trim()); }

/**
 * Start of a build: removes the block the last build wrote at the top, deletes rows that
 * were struck through in an earlier month, then tidies empty section headers and blank rows.
 * Rows struck by an earlier build of this same month are un-struck so they are carried again.
 */
function prepareAccrualsTab_(tabName) {
  var out = { deleted: 0, prevLabels: {} };
  var ss = SpreadsheetApp.getActive(), sh = ss.getSheetByName(ACC_TAB);
  if (!sh || sh.getLastRow() < 1) return out;

  // 1. Last build's block.
  var vals = sh.getRange(1, 1, sh.getLastRow(), 4).getValues();
  var t = -1, e = -1;
  for (var i = 0; i < vals.length; i++) {
    if (String(vals[i][0]).trim() === ACC_TITLE && t < 0) t = i;
    if (String(vals[i][0]).trim() === ACC_END && t >= 0) { e = i; break; }
  }
  if (t >= 0 && e >= t) {
    var lastJob = '';
    for (var j = t + 1; j < e; j++) {
      var l = String(vals[j][0]).trim();
      if (!l || isAccHeader_(l)) continue;
      if (/^shipping/i.test(l)) out.prevLabels[lastJob + ' > ' + l] = 1; else { out.prevLabels[l] = 1; lastJob = l; }
    }
    sh.deleteRows(t + 1, e - t + 1);
  }
  if (sh.getLastRow() < 1) return out;

  // 2. Struck-through rows.
  var carriedHere = {};
  var q = ss.getSheetByName(TAB_QUEUE);
  if (q) q.getDataRange().getValues().forEach(function (r) {
    if (String(r[7]).trim() === 'Carried' && String(r[6]).indexOf(tabName) >= 0) carriedHere[String(r[5]).replace(/ #\d+$/, '')] = 1;
  });
  var range = sh.getRange(1, 1, sh.getLastRow(), 4);
  vals = range.getValues();
  var fonts = range.getFontLines();
  var stop = accrualsRegionEnd_(vals), del = [], unstrike = [];
  for (var r = 0; r < stop; r++) {
    var struck = fonts[r][0] === 'line-through' || fonts[r][2] === 'line-through';
    if (!struck) continue;
    var label = String(vals[r][0] || '').replace(/\s+/g, ' ').trim();
    if (!label && vals[r][2] === '') { unstrike.push(r + 1); continue; } // empty row that only carries the format
    if (carriedHere['Accruals tab: ' + label + ' | ' + vals[r][2]]) unstrike.push(r + 1); else del.push(r + 1);
  }
  unstrike.forEach(function (x) { sh.getRange(x, 1, 1, 3).setFontLine('none'); });
  for (var d = del.length - 1; d >= 0; d--) sh.deleteRow(del[d]);
  out.deleted = del.length;

  // 3. Tidy: section headers with nothing under them, repeated blank rows, blank rows at the top.
  if (del.length && sh.getLastRow() > 0) {
    vals = sh.getRange(1, 1, sh.getLastRow(), 4).getValues();
    stop = accrualsRegionEnd_(vals);
    var blank = function (i) { return i >= stop || (!String(vals[i][0]).trim() && vals[i][2] === ''); };
    var drop = [];
    for (var k = 0; k < stop; k++) {
      if (isAccHeader_(vals[k][0]) && vals[k][2] === '' && (blank(k + 1) || isAccHeader_(vals[k + 1] && vals[k + 1][0]))) drop.push(k);
    }
    var gone = {}; drop.forEach(function (k) { gone[k] = 1; });
    var prevBlank = true; // drops blank rows at the very top too
    for (var b = 0; b < stop; b++) {
      if (gone[b]) continue;
      var isBlank = blank(b);
      if (isBlank && prevBlank) { gone[b] = 1; continue; }
      prevBlank = isBlank;
    }
    Object.keys(gone).map(Number).sort(function (x, y) { return y - x; }).forEach(function (k) { sh.deleteRow(k + 1); });
  }
  return out;
}

/**
 * End of a build: lists Accrual Queue lines at the top of the Accruals tab in that tab's
 * style. Lines billed on this month's tab are struck through; lines owed to later months
 * follow, with their month in column D. The block is rewritten on every build.
 */
var CFG_ALL_ = null; // stores in "all locations", set by the build
function writeAccrualsBlock_(targetKey, tabName, prevLabels) {
  var ss = SpreadsheetApp.getActive(), sh = ss.getSheetByName(ACC_TAB), q = ss.getSheetByName(TAB_QUEUE);
  if (!sh || !q) return 0;
  var items = [];
  q.getDataRange().getValues().slice(1).forEach(function (r) {
    var store = String(r[0]).trim().toUpperCase(), status = String(r[7]).trim(), month = normKey_(r[3]);
    if (!store || !r[1]) return;
    if (isShootLine(r[1])) return; // shoot payments are listed with the shoot sheets lower on the tab
    var now = status === 'Billed' && tabNameOf_(r[8]) === tabName;
    var later = status === 'Open' && month > targetKey;
    if (!now && !later) return;
    items.push({ store: store, label: String(r[1]).trim(), amount: r[2] === '' ? '' : Number(r[2]), month: now ? targetKey : month,
      section: isShootLine(r[1]) ? 'Other' : queueSection_(r[4], r[1], r[5]), job: String(r[5] || r[1]), struck: now });
  });
  if (!items.length) return 0;

  // Same AAG / shoot line for several stores at the same amount -> one row naming the stores.
  var merged = [], byKey = {};
  items.forEach(function (it) {
    var aagShip = /^shipping/i.test(it.label) && /^AAG\b/i.test(it.job); // shipping on a shared AAG request
    var shared = /^AAG\b/i.test(it.label) || isShootLine(it.label) || aagShip;
    var k = shared ? [it.month, it.struck, it.label, it.amount, it.section].join('|') : null;
    if (k && byKey[k]) { byKey[k].stores.push(it.store); return; }
    var m = { store: shared ? 'AAG' : it.store, stores: [it.store], label: it.label, amount: it.amount, month: it.month,
      section: it.section, job: aagShip || /^AAG \d{4}(-\d{4})?$/.test(it.job) ? it.job : shared ? it.label : it.job, struck: it.struck, shared: shared, ship: aagShip };
    if (k) byKey[k] = m;
    merged.push(m);
  });
  merged.forEach(function (m) {
    if (m.ship) return; // the job line above already names the stores
    var all = (CFG_ALL_ || []).length && CFG_ALL_.every(function (c) { return m.stores.indexOf(c) >= 0; }) && m.stores.length === CFG_ALL_.length;
    if (m.shared && !/split|bill (across|evenly)/i.test(m.label)) m.label += all ? ' (Split between all locations)' : ' (' + m.stores.join(', ') + ')';
    else if (!m.shared && !/^shipping/i.test(m.label) && m.label.toUpperCase().indexOf(m.store) !== 0) m.label = m.store + ' - ' + m.label;
  });
  var secOrder = { 'TV': 0, 'Radio': 1, 'Digital/Art': 2, 'Other': 3 };
  merged.sort(function (a, b) {
    return (a.month < b.month ? -1 : a.month > b.month ? 1 : 0) ||
      (a.store === b.store ? 0 : a.store === 'AAG' ? -1 : b.store === 'AAG' ? 1 : a.store < b.store ? -1 : 1) ||
      (secOrder[a.section] - secOrder[b.section]) || (a.job < b.job ? -1 : a.job > b.job ? 1 : 0);
  });
  // Billed this month: only lines the last block listed as owed, so each shows struck once and
  // is deleted next month. Shipping rows are matched together with the job line above them.
  var lastJob = '', prevM = null;
  merged.forEach(function (m) { // shipping with no job line above it: say whose shipping it is
    if (/^shipping/i.test(m.label) && !(prevM && prevM.store === m.store && prevM.section === m.section && prevM.job === m.job)) {
      var jm = String(m.job).match(/^([A-Z]+\s*\d+)/);
      if (jm) m.label = jm[1] + ' ' + m.label;
    }
    prevM = m;
  });
  merged = merged.filter(function (m) {
    var ship = /^shipping/i.test(m.label), key = ship ? lastJob + ' > ' + m.label : m.label;
    if (!ship) lastJob = m.label;
    if (m.amount === 0 && !(ship && !m.struck)) return false; // $0 shipping still owed stays listed
    return !m.struck || !!(prevLabels && prevLabels[key]);
  });
  if (!merged.length) return 0;

  var rows = [[ACC_TITLE, '', '', '']], kind = ['title'], struck = [false];
  var last = {};
  merged.forEach(function (m) {
    var abbr = MONTH_ABBR[parseMonthKey(m.month).m - 1];
    if (last.month && last.month !== m.month) { rows.push(['', '', '', '']); kind.push('blank'); struck.push(false); last = {}; }
    var perJob = m.section === 'TV' || m.section === 'Radio';
    var groupKey = [m.month, m.store, m.section, perJob ? m.job : ''].join('|');
    if (groupKey !== last.group && m.section !== 'Other') {
      rows.push([m.section, '', '', '']); kind.push('header'); struck.push(false);
    }
    last = { month: m.month, group: groupKey };
    rows.push([m.label, '', m.amount, abbr]);
    kind.push(/^([A-Z]+\s*\d+ )?shipping/i.test(m.label) ? 'ship' : 'line'); struck.push(m.struck);
  });
  rows.push(['', '', '', '']); kind.push('blank'); struck.push(false);
  rows.push([ACC_END, '', '', '']); kind.push('end'); struck.push(false);
  rows.push(['', '', '', '']); kind.push('blank'); struck.push(false);

  var n = rows.length;
  sh.insertRowsBefore(1, n);
  var block = sh.getRange(1, 1, n, 4);
  block.clearFormat();
  block.setValues(rows);
  block.setFontFamily('Lato').setFontSize(12).setVerticalAlignment('middle');
  sh.getRange(1, 1, n, 2).mergeAcross();
  sh.getRange(1, 3, n, 1).setNumberFormat('"$"#,##0.00').setHorizontalAlignment('center');
  sh.getRange(1, 4, n, 1).setNumberFormat('@').setHorizontalAlignment('center');
  var pick = function (want) { var a = []; kind.forEach(function (k, i) { if (k === want) a.push('A' + (i + 1) + ':B' + (i + 1)); }); return a; };
  sh.getRange(1, 1, 1, 4).setBackground('#ffff00').setFontWeight('bold');
  var blue = pick('header').concat(pick('ship'));
  if (blue.length) sh.getRangeList(blue).setBackground(ACC_BLUE).setFontWeight('bold').setHorizontalAlignment('center');
  var end = kind.indexOf('end') + 1;
  sh.getRange(end, 1, 1, 4).setFontStyle('italic').setFontColor('#888888').setFontSize(10);
  var st = []; struck.forEach(function (x, i) { if (x) st.push('A' + (i + 1) + ':C' + (i + 1)); });
  if (st.length) sh.getRangeList(st).setFontLine('line-through');
  return merged.length;
}

/** (Older version, no longer used.) Rows whose month column says this month (e.g. 'DEC'). */
function readLegacyAccruals_(targetKey) {
  var sh = SpreadsheetApp.getActive().getSheetByName('Accruals');
  if (!sh) return [];
  var m = parseMonthKey(targetKey).m - 1;
  var tags = [MONTH_ABBR[m], MONTH_NAMES[m].toUpperCase()];
  return sh.getDataRange().getValues().filter(function (r) {
    return r[0] && typeof r[2] === 'number' && tags.indexOf(String(r[3]).trim().toUpperCase()) >= 0;
  }).map(function (r) { return { label: String(r[0]).trim(), amount: r[2] }; });
}

/** A queue row's section; when it says Other (a missing header on the old tab),
 *  the job number decides: KGV 2499 and its shipping go under TV. */
function queueSection_(section, item, job) {
  var sec = normSection_(section);
  if (sec !== 'Other') return sec;
  return sectionFromJob(/^shipping|^translation/i.test(String(item || '')) ? job : item) || sectionFromJob(job) || 'Other';
}

function normSection_(s) {
  s = String(s || '').toLowerCase();
  if (/^tv/.test(s)) return 'TV';
  if (/radio/.test(s)) return 'Radio';
  if (/digital|art|wb|eb/.test(s)) return 'Digital/Art';
  return 'Other';
}

/* ----------------------------- Writer ----------------------------- */

// Colours and sizes copied from the November 26 tab.
var FMT = { title: '#ffff00', header: '#dbe5f1', bar: '#b8cce4', light: '#e2eef1', font: 'Lato', size: 13 };

function writeTab_(cfg, targetKey, tabName, aagLines, results, legacy) {
  var ss = SpreadsheetApp.getActive();
  var sh = ss.insertSheet(tabName, 0);
  var monthName = MONTH_NAMES[parseMonthKey(targetKey).m - 1];
  var rows = [];
  var st = { title: [], header: [], bar: [], light: [], total: [], yellow: [], over: [], blocks: [] };
  var push = function (r) { while (r.length < 6) r.push(''); rows.push(r); return rows.length; };
  var note = function (l) { return [l.note, l.flag].filter(Boolean).join(' — '); };
  var summary = [];

  // One block = yellow title, header row, client name down column A, lines, total row.
  function block(title, client, body, totalLabel, totalFormula) {
    var t = push([title]); st.title.push(t);
    st.header.push(push(['Client', 'Job Number/ ISCI Code', 'Theme', 'Cost']));
    var first = rows.length + 1;
    body();
    var tot = push(['', totalLabel, '', totalFormula(first, rows.length)]);
    st.total.push(tot);
    rows[first - 1][0] = client;
    st.blocks.push({ title: t, first: first, last: tot });
    push([]);
    return tot;
  }
  function line(l) {
    var shipping = /^shipping|^translation/i.test(l.label);
    var rn = push(['', l.label, '', l.amount == null ? '' : l.amount, l.full == null ? '' : l.full, note(l)]);
    if (shipping) st.bar.push(rn);
    else if (l.section === 'Other') st.light.push(rn);
    if (l.amount == null || (l.flag && !shipping)) st.yellow.push(rn);
    return rn;
  }
  function sections(ls, grouped) {
    SECTIONS.forEach(function (sec) {
      var secLines = ls.filter(function (l) { return l.section === sec; });
      if (!secLines.length) return;
      // AAG jobs split across several stores go first in each section.
      secLines = secLines.filter(function (l) { return l.shared; }).concat(secLines.filter(function (l) { return !l.shared; }));
      if (sec === 'Other') { secLines.forEach(line); return; }
      var units = [];
      secLines.forEach(function (l) { if (units.indexOf(l.unit) < 0) units.push(l.unit); });
      var perJob = grouped && (sec === 'TV' || sec === 'Radio');
      if (!perJob) st.bar.push(push(['', sec]));
      units.forEach(function (u) {
        if (perJob) st.bar.push(push(['', sec]));
        secLines.filter(function (l) { return l.unit === u; }).forEach(line);
      });
    });
  }

  // Anderson Automotive Group
  var billToAag = [];
  block(monthName, 'Anderson Automotive Group', function () {
    SECTIONS.forEach(function (sec) {
      var ls = aagLines.filter(function (l) { return l.section === sec; });
      if (!ls.length) return;
      if (sec !== 'Other') st.bar.push(push(['', sec]));
      ls.forEach(function (l) {
        var rn = line(l);
        if (l.billToAag) billToAag.push(rn);
      });
    });
    st.light.push(push([]));
  }, 'BILL TO AAG', function () { return billToAag.length ? '=SUM(' + billToAag.map(function (r) { return 'D' + r; }).join(',') + ')' : 0; });

  if (legacy.length) {
    var lt = push(['Old Accruals tab — tagged ' + MONTH_ABBR[parseMonthKey(targetKey).m - 1] + ': place each in the right store below (not counted in any total)']);
    st.title.push(lt);
    var lf = rows.length + 1;
    legacy.forEach(function (l) { st.yellow.push(push(['', l.label, '', l.amount])); });
    st.blocks.push({ title: lt, first: lf, last: rows.length, noClient: true });
    push([]);
  }

  // Stores
  cfg.stores.forEach(function (s) {
    if (s.code === 'AAG') return;
    var res = results[s.code];
    var ls = res ? res.lines : [];
    var sepLs = res ? res.separate || [] : [];
    if (!ls.length && !sepLs.length && !s.budget) return; // nothing to bill and no budget (e.g. COL once hosting is billed separately)
    var costRow = 0;
    var tot = block(monthName + ' ($' + (s.budget || 0) + ')', s.name, function () {
      var first = rows.length + 1;
      sections(ls, true);
      st.light.push(push([]));
      if (!sepLs.length) return;
      // COST = the monthly production bill (counts toward budget); broken-out lines follow, then TOTAL COST.
      costRow = push(['', 'COST', '', '=SUM(D' + first + ':D' + rows.length + ')', '', 'Monthly production bill (counts toward budget) — use this for the total sheet']);
      st.total.push(costRow);
      sepLs.forEach(function (l, i) {
        var rn = push(['', l.label, '', l.amount == null ? '' : l.amount, '', i === 0 ? 'Billed separately — not part of the monthly production bill; separate line item on the total sheet' : '']);
        st.light.push(rn);
      });
    }, 'TOTAL COST', function (a, b) {
      return costRow ? '=D' + costRow + '+SUM(D' + (costRow + 1) + ':D' + b + ')' : '=SUM(D' + a + ':D' + b + ')';
    });
    // Red: still over budget (or no budget set). Yellow: the build moved lines to
    // later months to get within budget, so Jess should know.
    var stillOver = res && /OVER/.test(res.status);
    if (stillOver) { st.over.push(tot); rows[tot - 1][5] = res.status + (res.actions.length ? ': ' + res.actions.join('; ') : ''); }
    else if (res && res.actions.length) { st.yellow.push(tot); rows[tot - 1][5] = res.status + ': ' + res.actions.join('; '); }
    var billedRef = '=D' + (costRow || tot); // TCC-style blocks: production COST, not the broken-out total
    summary.push([s.code, s.budget, billedRef, billedRef + '-I' + (summary.length + 2), res ? res.status : 'OK']);
  });

  // Write values, then formatting in a few batched calls.
  sh.getRange(1, 1, rows.length, 6).setValues(rows);
  var all = sh.getRange(1, 1, rows.length, 6);
  all.setFontFamily(FMT.font).setFontSize(FMT.size).setVerticalAlignment('middle');
  sh.getRange(1, 4, rows.length, 2).setNumberFormat('"$"#,##0.00');
  sh.getRange(1, 4, rows.length, 1).setHorizontalAlignment('center');
  sh.getRange(1, 6, rows.length, 1).setFontSize(10).setFontStyle('italic').setFontColor('#666666');

  st.blocks.forEach(function (b) {
    sh.getRange(b.title, 1, 1, 4).merge();
    sh.getRange(b.first, 2, b.last - b.first + 1, 2).mergeAcross();
    if (!b.noClient) {
      sh.getRange(b.first, 1, b.last - b.first + 1, 1).merge()
        .setBackground(FMT.bar).setFontWeight('bold').setHorizontalAlignment('center').setWrap(true);
    }
    sh.getRange(b.title, 1, b.last - b.title + 1, 4)
      .setBorder(true, true, true, true, true, true, '#000000', SpreadsheetApp.BorderStyle.SOLID);
  });
  var rl = function (list, cols) { return sh.getRangeList(list.map(function (r) { return cols.replace(/#/g, r); })); };
  if (st.title.length) rl(st.title, 'A#:D#').setBackground(FMT.title).setFontWeight('bold').setHorizontalAlignment('center');
  if (st.header.length) rl(st.header, 'A#:D#').setBackground(FMT.header).setFontWeight('bold').setHorizontalAlignment('center');
  if (st.bar.length) rl(st.bar, 'B#:C#').setBackground(FMT.bar).setFontWeight('bold').setHorizontalAlignment('center');
  if (st.light.length) rl(st.light, 'B#:C#').setBackground(FMT.light).setHorizontalAlignment('center');
  if (st.total.length) rl(st.total, 'B#:C#').setBackground(FMT.header).setHorizontalAlignment('center');
  if (st.yellow.length) rl(st.yellow, 'B#:D#').setBackground(YELLOW);
  if (st.over.length) rl(st.over, 'D#').setBackground(RED).setFontWeight('bold');
  sh.getRange(st.total[0], 2, 1, 3).setFontWeight('bold'); // BILL TO AAG row

  // Budget check off to the right (not part of the billing layout).
  var sum = [['Store', 'Budget', 'Billed', 'Over / (under)', 'Status']].concat(summary);
  sh.getRange(1, 8, sum.length, 5).setValues(sum).setFontFamily(FMT.font).setFontSize(10);
  sh.getRange(1, 8, 1, 5).setFontWeight('bold').setBackground(FMT.header);
  sh.getRange(2, 9, sum.length - 1, 3).setNumberFormat('"$"#,##0.00');

  // Owed in later months, read live from the Accrual Queue tab (Open lines), so the dashboard
  // and anyone reading this tab see changes made on Accrual Queue without a rebuild.
  var q = "'" + TAB_QUEUE + "'!", owed = [[]];
  var ahead = [1, 2, 3].map(function (n) { return addMonths(targetKey, n); });
  ahead.forEach(function (k) { var p = parseMonthKey(k); owed[0].push('Owed ' + MONTH_ABBR[p.m - 1] + ' ' + String(p.y).slice(2)); });
  owed[0].push('Owed later');
  var sepOwed = String(cfg.settings.SEPARATE_SHOOT_STORES == null ? 'TCC' : cfg.settings.SEPARATE_SHOOT_STORES)
    .toUpperCase().split(/[\s,]+/).filter(String);
  for (var i = 2; i <= sum.length; i++) {
    // Broken-out shoots (TCC) are not production, so they are left out of Owed.
    var noShoot = sepOwed.indexOf(sum[i - 1][0]) >= 0 ? ',NOT(REGEXMATCH(' + q + 'B2:B,"(?i)\\bshoot\\b"))' : '';
    var f = function (crit) {
      return '=SUM(IFERROR(FILTER(' + q + 'C2:C,' + q + 'A2:A=H' + i + ',' + q + 'H2:H="Open",' + crit + noShoot + '),0))';
    };
    owed.push(ahead.map(function (k) { return f('TO_TEXT(' + q + 'D2:D)="' + k + '"'); })
      .concat([f('TO_TEXT(' + q + 'D2:D)>"' + ahead[2] + '"')]));
  }
  sh.getRange(1, 13, owed.length, 4).setValues(owed).setFontFamily(FMT.font).setFontSize(10);
  sh.getRange(1, 13, 1, 4).setFontWeight('bold').setBackground(FMT.header);
  sh.getRange(2, 13, owed.length - 1, 4).setNumberFormat('"$"#,##0.00');

  sh.setColumnWidth(1, 220); sh.setColumnWidth(2, 296); sh.setColumnWidth(3, 684);
  sh.setColumnWidth(4, 100); sh.setColumnWidth(5, 100); sh.setColumnWidth(6, 320); sh.setColumnWidth(7, 30);
  sh.autoResizeColumns(8, 9);
  ss.setActiveSheet(sh);
}

function menuDeferSelected() {
  var ui = SpreadsheetApp.getUi();
  var sh = SpreadsheetApp.getActiveSheet();
  var tabKey = monthKeyFromTabName(sh.getName());
  if (!tabKey) { ui.alert('Select a line on a month tab (e.g. "December 26") first.'); return; }
  var row = sh.getActiveRange().getRow();
  var label = String(sh.getRange(row, 2).getValue());
  var amount = sh.getRange(row, 4).getValue();
  if (!label || typeof amount !== 'number') { ui.alert('That row has no job name and cost to move.'); return; }

  var cfg = loadConfig_();
  var store = storeForRow_(sh, row, cfg);
  if (!store) { ui.alert('Could not tell which store this row belongs to.'); return; }

  var max = Number(cfg.settings.MAX_INSTALLMENTS || 3);
  var r = ui.prompt('Defer / split', label + '\n$' + amount.toFixed(2) + ' (' + store + ')\n\nType 2 or ' + max +
    ' to spread it over that many months, or "move" to bill all of it next month.', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  var ans = r.getResponseText().trim().toLowerCase();
  var section = sectionForRow_(sh, row);
  var q = SpreadsheetApp.getActive().getSheetByName(TAB_QUEUE);
  if (ans === 'move') {
    q.appendRow([store, label + ' (moved from ' + sh.getName() + ')', amount, addMonths(tabKey, 1), section, label, 'Moved by hand from ' + sh.getName(), 'Open', '']);
    sh.getRange(row, 4).setValue(0);
    sh.getRange(row, 6).setValue('Moved to ' + tabNameFor(addMonths(tabKey, 1)));
  } else {
    var n = Number(ans);
    if (!(n >= 2 && n <= max)) { ui.alert('Enter a number from 2 to ' + max + ', or "move".'); return; }
    var parts = splitAmount(amount, n);
    sh.getRange(row, 2).setValue(withInstallment(label, 1, n));
    sh.getRange(row, 4).setValue(parts[0]);
    for (var i = 1; i < n; i++) {
      q.appendRow([store, withInstallment(label, i + 1, n), parts[i], addMonths(tabKey, i), section, label, 'Split by hand on ' + sh.getName(), 'Open', '']);
    }
  }
  ui.alert('Done. The rest is on the Accrual Queue and will be pulled in automatically.');
}

function storeForRow_(sh, row, cfg) {
  var vals = sh.getRange(1, 1, row, 1).getValues();
  for (var i = row - 1; i >= 0; i--) {
    var a = String(vals[i][0] || '').trim();
    if (!a) continue;
    var m = /\(([A-Z]{2,6})\)\s*$/.exec(a);
    if (m) return cfg.aliases[m[1]] || m[1];
    if (/anderson automotive group/i.test(a)) return 'AAG';
    var hit = cfg.stores.filter(function (s) { return s.name === a; })[0];
    if (hit) return hit.code;
  }
  return null;
}

function sectionForRow_(sh, row) {
  if (String(sh.getRange(row, 2).getBackground()).toLowerCase() === FMT.light) return 'Other';
  var vals = sh.getRange(1, 2, row, 1).getValues();
  for (var i = row - 1; i >= 0; i--) {
    var b = String(vals[i][0] || '').trim();
    if (/^(tv|radio|digital\s*\/\s*art|other)$/i.test(b)) return normSection_(b);
  }
  return 'Other';
}

/* ------------------------- Rate check ------------------------- */

var TAB_RATE_CHECK = 'Rate Check';
var TAB_RATE_HISTORY = 'Rate History';

function menuRateCheck() {
  var latest = latestMonthTab_();
  if (!latest) { SpreadsheetApp.getUi().alert('No month tab found.'); return; }
  ensureConfigTabs_();
  var r = rateCheck_(loadConfig_(), latest.key, false);
  SpreadsheetApp.getActive().setActiveSheet(SpreadsheetApp.getActive().getSheetByName(TAB_RATE_CHECK));
  SpreadsheetApp.getUi().alert('Rate check', r.summary, SpreadsheetApp.getUi().ButtonSet.OK);
}

/** Every priced line on a month tab: store, section, label, amount (column D), full cost (column E, AAG block). */
function monthTabLines_(sheet) {
  var vals = sheet.getDataRange().getValues(), out = [];
  var store = null, section = '', lastJob = '';
  for (var i = 0; i < vals.length; i++) {
    var a = String(vals[i][0] || '').trim(), b = String(vals[i][1] || '').trim();
    if (vals[i + 1] && /^client$/i.test(String(vals[i + 1][0]).trim()) && MONTH_NAMES.indexOf(a.split(/[\s(]/)[0]) >= 0) {
      var name = String((vals[i + 2] || [])[0] || '').trim(), cm = /\(([A-Z]{2,6})\)\s*$/.exec(name);
      store = cm ? cm[1] : (/anderson automotive group/i.test(name) ? 'AAG' : null);
      section = ''; lastJob = ''; continue;
    }
    if (!store) continue;
    if (/^(tv|radio|digital\s*\/\s*art)$/i.test(b)) { section = /digital/i.test(b) ? 'Digital/Art' : (/radio/i.test(b) ? 'Radio' : 'TV'); continue; }
    if (!b || typeof vals[i][3] !== 'number') continue;
    if (!/^(shipping|translation)/i.test(b)) lastJob = b;
    out.push({ row: i + 1, store: store, section: section, label: b, amount: vals[i][3], full: typeof vals[i][4] === 'number' ? vals[i][4] : null, job: lastJob });
  }
  return out;
}

/**
 * Compares the rates used this month with last month: the rates on RTB Config against the last
 * build's (Rate History) and the rate card, and what each TV/Radio/shipping/translation line on
 * both month tabs was actually billed at. Writes the Rate Check tab.
 */
function rateCheck_(cfg, targetKey, saveHistory) {
  var ss = SpreadsheetApp.getActive();
  var thisTab = ss.getSheetByName(tabNameFor(targetKey));
  var prev = ss.getSheetByName(tabNameFor(addMonths(targetKey, -1))) ? { key: addMonths(targetKey, -1), sheet: ss.getSheetByName(tabNameFor(addMonths(targetKey, -1))) } : null;
  if (!prev) { var lt = latestMonthTab_(tabNameFor(targetKey)); if (lt && lt.key < targetKey) prev = lt; }
  var thisName = tabNameFor(targetKey), prevName = prev ? prev.sheet.getName() : '(none)';
  var issues = 0;

  // 1. Rates on RTB Config vs the last build and the rate card.
  var hist = ss.getSheetByName(TAB_RATE_HISTORY);
  if (!hist) { hist = ss.insertSheet(TAB_RATE_HISTORY, ss.getNumSheets()); hist.getRange(1, 1, 1, 3).setValues([['Month', 'Rate', 'Value']]); hist.getRange('A:A').setNumberFormat('@'); }
  var hv = hist.getDataRange().getValues().slice(1), lastKey = '', lastRates = {};
  hv.forEach(function (r) { var k = normKey_(r[0]); if (k && k < targetKey && k > lastKey) lastKey = k; });
  hv.forEach(function (r) { if (normKey_(r[0]) === lastKey) lastRates[String(r[1])] = Number(r[2]); });
  var card = {}, notes = {};
  DEFAULT_RATES.forEach(function (r) { card[r[0]] = r[1]; notes[r[0]] = r[2]; });
  var rateRows = [];
  Object.keys(cfg.rates).forEach(function (k) {
    var now = Number(cfg.rates[k]), was = lastRates[k], c = card[k];
    var status = 'OK', why = '';
    if (was != null && Math.abs(now - was) > 0.001) { status = 'Changed'; why = 'Was $' + was + ' on the ' + lastKey + ' build (' + pct_(now, was) + ')'; }
    if (c != null && Math.abs(now - c) > 0.001) { status = status === 'OK' ? 'Not rate card' : status; why += (why ? '; ' : '') + 'Rate card is $' + c + ' (' + pct_(now, c) + ')'; }
    if (status !== 'OK') issues++;
    rateRows.push([k, notes[k] || '', c == null ? '' : c, was == null ? '' : was, now, status, why]);
  });

  // 2. What each line was billed at, last month and this month.
  var cats = {}, lineRows = [];
  var scan = function (sheet, tag) {
    if (!sheet) return;
    monthTabLines_(sheet).forEach(function (l) {
      // A store's share of an AAG job is judged once, from the AAG block's full cost.
      if (l.store !== 'AAG' && /^AAG\b/.test(/^(shipping|translation)/i.test(l.label) ? l.job : l.label)) return;
      if (l.store === 'AAG' && l.full == null && /split|bill (across|evenly)|shares/i.test(l.label + ' ' + l.job)) return;
      var c = rateLineCheck(l.label, l.section, l.amount, cfg.rates, l.full);
      if (!c) return;
      var cat = cats[c.category] = cats[c.category] || { rate: c.rate, prev: {}, now: {} };
      var v = c.status === 'OK' ? c.rate : c.implied; // rounding (859.98) counts as the rate
      cat[tag][v] = (cat[tag][v] || 0) + 1;
      if (c.status !== 'OK') {
        lineRows.push([tag === 'prev' ? prevName : thisName, l.store, l.label, l.full != null ? l.full : l.amount, c.implied, c.rate, c.status, c.detail]);
        if (tag === 'now') issues++;
      }
    });
  };
  scan(prev && prev.sheet, 'prev');
  scan(thisTab, 'now');
  var fmt = function (m) { return Object.keys(m).sort(function (a, b) { return a - b; }).map(function (v) { return '$' + v + (m[v] > 1 ? ' ×' + m[v] : ''); }).join(', '); };
  var catRows = Object.keys(cats).sort().map(function (k) {
    var c = cats[k], vals = Object.keys(c.prev).concat(Object.keys(c.now)).map(Number);
    var off = vals.filter(function (v) { return Math.abs(v - c.rate) > 0.5; });
    return [k, c.rate, fmt(c.prev), fmt(c.now), off.length ? 'Look at lines below' : 'OK'];
  });

  // 3. Write the tab.
  var sh = ss.getSheetByName(TAB_RATE_CHECK);
  if (sh) sh.clear(); else sh = ss.insertSheet(TAB_RATE_CHECK, ss.getNumSheets());
  var rows = [], marks = [];
  var add = function (r, kind) { while (r.length < 8) r.push(''); rows.push(r); marks.push(kind || ''); };
  add(['Rate check — ' + thisName + ' compared with ' + prevName, '', '', '', '', '', '', 'Run ' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm')], 'title');
  add([]);
  add(['Rates on RTB Config'], 'section');
  add(['Rate', 'What it is', 'Rate card (2026)', 'Last build (' + (lastKey || 'none yet') + ')', 'This build', 'Status', 'Why'], 'head');
  rateRows.forEach(function (r) { add(r, r[5] === 'OK' ? '' : 'bad'); });
  add([]);
  add(['Billed rates by type (what the lines on each tab work out to)'], 'section');
  add(['Type', 'Rate now', prevName, thisName, 'Status'], 'head');
  catRows.forEach(function (r) { add(r, r[4] === 'OK' ? '' : 'warn'); });
  add([]);
  add(['Lines priced differently from the rate card'], 'section');
  add(['Tab', 'Store', 'Line', 'Billed (full cost)', 'Works out to', 'Rate card', 'Status', 'Detail'], 'head');
  if (!lineRows.length) add(['None — every TV, radio, shipping and translation line matches the rate card.']);
  lineRows.forEach(function (r) { add(r, r[6] === 'Out of line' ? 'bad' : 'warn'); });
  sh.getRange(1, 1, rows.length, 8).setValues(rows);
  marks.forEach(function (m, i) {
    var rg = sh.getRange(i + 1, 1, 1, 8);
    if (m === 'title') rg.setFontWeight('bold').setFontSize(13);
    if (m === 'section') rg.setFontWeight('bold').setBackground('#05668f').setFontColor('#ffffff');
    if (m === 'head') rg.setFontWeight('bold').setBackground('#e8eef2');
    if (m === 'bad') rg.setBackground('#f4cccc');
    if (m === 'warn') rg.setBackground('#fff2cc');
  });
  sh.setFrozenRows(1);
  sh.autoResizeColumns(1, 8);

  if (saveHistory) {
    var keep = hist.getDataRange().getValues().filter(function (r, i) { return i === 0 || normKey_(r[0]) !== targetKey; });
    Object.keys(cfg.rates).forEach(function (k) { keep.push([targetKey, k, cfg.rates[k]]); });
    hist.clear();
    hist.getRange('A:A').setNumberFormat('@');
    hist.getRange(1, 1, keep.length, 3).setValues(keep);
  }
  var prevLines = lineRows.filter(function (r) { return r[0] === prevName; }).length;
  var summary = issues
    ? 'Rate check: ' + issues + ' item(s) to look at on ' + thisName + ' — see the Rate Check tab.'
    : 'Rate check: every rate on ' + thisName + ' matches the rate card and last month.';
  if (prevLines) summary += ' (' + prevLines + ' line(s) on ' + prevName + ' were also priced off the rate card.)';
  return { summary: summary, issues: issues };
}

function pct_(now, was) {
  if (!was) return 'new';
  var p = Math.round((now - was) / was * 1000) / 10;
  return (p > 0 ? '+' : '') + p + '%';
}
