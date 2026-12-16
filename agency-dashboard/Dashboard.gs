/**
 * Agency Real Time Dashboard — one view of this month's billing for every client.
 *
 * Reads the same sources as AAG Real Time Billing (Asana TV / Radio / Art projects by Billing Month,
 * the request forms attached to each task, and Toggl hours when a form has none), prices each job
 * with the same rate rules, and writes:
 *   Dashboard         one row per client: TV, Radio, Art, total vs budget, lines to check
 *   Dashboard Detail  every priced line, with its Asana link
 *
 * Needs, in the same Apps Script project: Logic.gs and Sources.gs from the AAG Real Time Billing
 * folder (unchanged), plus DashLogic.gs and this file.
 * Clients, shared job codes, budgets and rates live on the "Dash …" tabs, not in this code.
 */

var DASH_TAB = 'Dashboard';
var DASH_DETAIL = 'Dashboard Detail';
var DASH_CONFIG = 'Dash Config';
var DASH_CLIENTS = 'Dash Clients';
var DASH_SHARED = 'Dash Shared Codes';
var DASH_RATES = 'Dash Rates';
var DASH_SECTIONS = ['TV', 'Radio', 'Digital/Art'];

var DASH_SETTINGS = [
  ['DASHBOARD_MONTH', '', 'Blank = the current month. Or YYYY-MM to look at another month'],
  ['ASANA_TV_PROJECT_NAME', '{YEAR} - TV Projects', 'Asana project names; {YEAR} is filled in from the month'],
  ['ASANA_RADIO_PROJECT_NAME', '{YEAR} - Radio Projects', ''],
  ['ASANA_ART_PROJECT_NAME', '{YEAR} - Art Projects', ''],
  ['ASANA_BILLING_MONTH_FIELD', '1126445408564384', 'Asana "Billing Month" custom field id'],
  ['ASANA_BILLING_STATUS_FIELD', '187383106469257', 'Asana "Billing" custom field id'],
  ['EXCLUDE_BILLING_STATUSES', 'Canceled, Internal, Meeting Material, Copy Points', 'Tasks with these Billing values are left off'],
  ['ASANA_LOOKBACK_MONTHS', 9, 'Ignore tasks created more than this many months before the month'],
  ['ASANA_WORKSPACE', '', 'Optional; found automatically if blank'],
  ['DELIVERIES_FIELD_NAME', 'Deliveries', 'Number field on TV/Radio tasks; used when the request form has no distribution count'],
  ['USE_TOGGL', 'Yes', 'Use Toggl hours for Art jobs whose request form has no hours'],
  ['TOGGL_WORKSPACE_ID', '', 'Toggl workspace id (found automatically if blank)'],
  ['TOGGL_WINDOW_START_DAY', 24, 'Art hours count from this day of the prior month...'],
  ['TOGGL_WINDOW_END_DAY', 23, '...through this day of the month (or today, if earlier)'],
  ['HOURS_ROUNDING', 0.25, 'Round art hours to the nearest...']
];

// First three clients: the Fred Haas stores. Add a row per client to grow the dashboard.
var DASH_DEFAULT_CLIENTS = [
  ['WORLD', 'Fred Haas Toyota World', 'Fred Haas', '', 'WORLD Project', 0, 'Yes'],
  ['COUN', 'Fred Haas Toyota Country', 'Fred Haas', '', 'COUN Project', 0, 'Yes'],
  ['FHN', 'Fred Haas Nissan', 'Fred Haas', '', 'FHN Project', 0, 'Yes']
];
var DASH_DEFAULT_SHARED = [
  ['FHT', 'WORLD, COUN', 'Fred Haas Toyota jobs (both Toyota stores)'],
  ['HAAS', 'WORLD, COUN, FHN', 'Fred Haas group jobs; split across the client projects the Asana task is in']
];
// Agency rates, copied from the 2026 AAG rate card. Put a client's own rate in its column to override.
var DASH_DEFAULT_RATES = [
  ['RATE_ART_HOUR', 80, 'Design / development, per hour'],
  ['RATE_EB_DEPLOY', 175, 'Each CRM/EB deployment (after the client\'s free ones, set on Dash Clients)'],
  ['RATE_ANIMATED', 50, 'HTML5 animated banner, each'],
  ['RATE_TV_SHIP', 85, 'TV distribution, per delivery'],
  ['RATE_RADIO_SHIP', 20, 'Radio distribution, per delivery'],
  ['RATE_TRANSLATION', 130, 'Spanish translation, per script'],
  ['TV_NEW_30', 1490, ''], ['TV_NEW_15', 860, ''], ['TV_NEW_10', 740, ''], ['TV_NEW_5', 455, ''],
  ['TV_DONUT_30', 985, ''], ['TV_DONUT_15', 735, ''],
  ['TV_REV_30', 735, ''], ['TV_REV_15', 615, ''], ['TV_REV_10', 510, ''], ['TV_REV_5', 325, ''],
  ['TV_VERTICAL', 500, 'Vertical video'],
  ['TV_REV_V', 670, 'Rev: V only (disclaimer change)'],
  ['RADIO_60', 295, ''], ['RADIO_30', 290, ''], ['RADIO_15', 235, ''], ['RADIO_10', 235, ''], ['RADIO_5', 235, '']
];

var DASH_FMT = { title: '#1f3864', header: '#dbe5f1', group: '#e2eef1', total: '#b8cce4', font: 'Lato' };
var DASH_COLORS = { over: '#f4cccc', near: '#fff2cc', ok: '#d9ead3', check: '#fff2cc' };

/* ----------------------------- Menu ----------------------------- */

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Agency Dashboard')
    .addItem('Refresh now', 'menuDashRefresh')
    .addSeparator()
    .addItem('Turn on hourly refresh', 'menuDashAutoOn')
    .addItem('Turn off hourly refresh', 'menuDashAutoOff')
    .addSeparator()
    .addItem('Create / refresh setup tabs', 'menuDashSetup')
    .addItem('Set API tokens…', 'menuDashTokens')
    .addToUi();
}

function menuDashSetup() {
  dashEnsureTabs_();
  SpreadsheetApp.getUi().alert('Setup tabs are ready. Check budgets on "' + DASH_CLIENTS + '" and rates on "' + DASH_RATES + '".');
}

function menuDashTokens() {
  var ui = SpreadsheetApp.getUi(), props = PropertiesService.getScriptProperties();
  var a = ui.prompt('Asana personal access token', 'Leave blank to keep the current one.', ui.ButtonSet.OK_CANCEL);
  if (a.getSelectedButton() !== ui.Button.OK) return;
  if (a.getResponseText().trim()) props.setProperty('ASANA_TOKEN', a.getResponseText().trim());
  var t = ui.prompt('Toggl API token', 'Leave blank to keep the current one.', ui.ButtonSet.OK_CANCEL);
  if (t.getSelectedButton() !== ui.Button.OK) return;
  if (t.getResponseText().trim()) props.setProperty('TOGGL_TOKEN', t.getResponseText().trim());
  ui.alert('Tokens saved with the script (not in the sheet).');
}

function menuDashRefresh() {
  var r = dashRefresh();
  SpreadsheetApp.getActive().setActiveSheet(SpreadsheetApp.getActive().getSheetByName(DASH_TAB));
  SpreadsheetApp.getUi().alert('Dashboard refreshed', r.log.join('\n\n'), SpreadsheetApp.getUi().ButtonSet.OK);
}

function menuDashAutoOn() {
  dashRemoveTriggers_();
  ScriptApp.newTrigger('dashRefresh').timeBased().everyHours(1).create();
  SpreadsheetApp.getUi().alert('The dashboard will refresh itself every hour.');
}
function menuDashAutoOff() { dashRemoveTriggers_(); SpreadsheetApp.getUi().alert('Hourly refresh is off.'); }
function dashRemoveTriggers_() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'dashRefresh') ScriptApp.deleteTrigger(t); });
}

function dashToast_(msg) { try { SpreadsheetApp.getActive().toast(msg, 'Agency Dashboard', 5); } catch (e) {} }

/* ----------------------------- Setup tabs ----------------------------- */

function dashEnsureTabs_() {
  var ss = SpreadsheetApp.getActive();
  var make = function (name, rows, width, money) {
    if (ss.getSheetByName(name)) return;
    var sh = ss.insertSheet(name, ss.getNumSheets());
    sh.getRange(1, 1, rows.length, width).setValues(rows.map(function (r) { while (r.length < width) r.push(''); return r.slice(0, width); }));
    sh.getRange(1, 1, 1, width).setFontWeight('bold').setBackground(DASH_FMT.header);
    sh.setFrozenRows(1);
    if (money) sh.getRange(2, money, Math.max(1, rows.length - 1), 1).setNumberFormat('$#,##0.00');
    sh.autoResizeColumns(1, width);
  };
  make(DASH_CLIENTS, [['Client code (start of the Asana job name)', 'Client name', 'Group', 'Monthly budget', 'Asana client project',
    'Free EB deployments / month', 'Show on dashboard?']].concat(DASH_DEFAULT_CLIENTS), 7, 4);
  make(DASH_SHARED, [['Shared job code', 'Clients that share it', 'Note']].concat(DASH_DEFAULT_SHARED), 3);
  var codes = DASH_DEFAULT_CLIENTS.map(function (c) { return c[0]; });
  make(DASH_RATES, [['Rate', 'Default'].concat(codes, ['Notes'])].concat(DASH_DEFAULT_RATES.map(function (r) {
    return [r[0], r[1]].concat(codes.map(function () { return ''; }), [r[2]]);
  })), 3 + codes.length);
  make(DASH_CONFIG, [['Setting', 'Value', 'Notes']].concat(DASH_SETTINGS), 3);
  var cfgSh = ss.getSheetByName(DASH_CONFIG);
  cfgSh.getRange('B:B').setNumberFormat('@');
}

/** Same shape as the AAG cfg object, so Sources.gs functions work unchanged. */
function dashLoadConfig_() {
  dashEnsureTabs_();
  var ss = SpreadsheetApp.getActive();
  var settings = {};
  DASH_SETTINGS.forEach(function (r) { settings[r[0]] = r[1]; });
  ss.getSheetByName(DASH_CONFIG).getDataRange().getValues().slice(1).forEach(function (r) {
    if (r[0]) settings[String(r[0]).trim()] = r[1];
  });
  var reg = dashRegistry(ss.getSheetByName(DASH_CLIENTS).getDataRange().getValues().slice(1),
    ss.getSheetByName(DASH_SHARED).getDataRange().getValues().slice(1));
  var rv = ss.getSheetByName(DASH_RATES).getDataRange().getValues();
  var rates = {};
  reg.order.forEach(function (c) { rates[c] = dashRatesFor(rv[0], rv.slice(1), c); });
  return { settings: settings, reg: reg, rates: rates, rates0: dashRatesFor(rv[0], rv.slice(1), '') };
}

// Sources.gs saves the Toggl workspace it finds through this.
function setSetting_(key, value) {
  var sh = SpreadsheetApp.getActive().getSheetByName(DASH_CONFIG);
  if (!sh) return;
  var vals = sh.getRange(1, 1, sh.getLastRow(), 1).getValues();
  for (var i = 0; i < vals.length; i++) {
    if (String(vals[i][0]).trim() === key) { sh.getRange(i + 1, 2).setValue(String(value)); return; }
  }
  sh.appendRow([key, String(value), '']);
}

function dashMonthKey_(cfg) {
  var v = cfg.settings.DASHBOARD_MONTH;
  if (v && Object.prototype.toString.call(v) === '[object Date]') return monthKey(v.getFullYear(), v.getMonth() + 1);
  if (v && /^\d{4}-\d{2}/.test(String(v).trim())) return String(v).trim().slice(0, 7);
  var now = new Date();
  return monthKey(now.getFullYear(), now.getMonth() + 1);
}

/* ----------------------------- Refresh ----------------------------- */

/** Rebuilds the Dashboard and Dashboard Detail tabs. Also run by the hourly trigger. */
function dashRefresh() {
  var started = new Date();
  var cfg = dashLoadConfig_();
  DASH_CFG_ = cfg;
  var reg = cfg.reg;
  var key = dashMonthKey_(cfg);
  var log = [];
  if (!reg.order.length) throw new Error('No clients on the "' + DASH_CLIENTS + '" tab.');

  dashToast_('Reading Asana projects for ' + tabNameFor(key) + '…');
  var ws = asanaWorkspace_(cfg);
  var projects = resolveProjects_(cfg, ws, key);
  reg.order.forEach(function (c) {
    var cl = reg.clients[c];
    if (!cl.project) return;
    var gid = /^\d{6,}$/.test(cl.project) ? cl.project : asanaFindProject_(ws, cl.project);
    if (gid) reg.byProject[gid] = c;
    else log.push('Asana project "' + cl.project + '" for ' + c + ' not found; shared jobs for ' + c + ' use the Dash Shared Codes list.');
  });

  var excluded = String(cfg.settings.EXCLUDE_BILLING_STATUSES || '').split(',').map(function (s) { return s.trim().toLowerCase(); }).filter(String);
  var statusOf = function (t) { return String(customValue_(t, String(cfg.settings.ASANA_BILLING_STATUS_FIELD)) || ''); };
  var left = 0;
  var ours = function (t) {
    var p = parseJobName(t.name);
    var prefix = p ? p.prefix : String(t.name).split(/[\s|]+/)[0].toUpperCase();
    if (!dashIsOurs(prefix, reg)) return false;
    if (excluded.indexOf(statusOf(t).trim().toLowerCase()) >= 0) { left++; return false; }
    return true;
  };

  var lines = [], distUsed = {};
  ['TV', 'Radio'].forEach(function (kind) {
    var tasks = asanaTasksForMonth_(cfg, ws, projects[kind.toUpperCase()], key).filter(ours);
    tasks.forEach(function (t, i) {
      dashToast_(kind + ' ' + (i + 1) + ' of ' + tasks.length + ': ' + t.name);
      dashSpotJob_(cfg, t, kind, statusOf(t), distUsed).forEach(function (l) { lines.push(l); });
    });
  });

  var artTasks = asanaTasksForMonth_(cfg, ws, projects.ART, key).filter(ours);
  dashArtJobs_(cfg, artTasks, key, statusOf, log).forEach(function (l) { lines.push(l); });

  var next = addMonths(key, 1), upcoming = {};
  try {
    var nextProjects = resolveProjects_(cfg, ws, next);
    ['TV', 'RADIO', 'ART'].forEach(function (k) {
      asanaTasksForMonth_(cfg, ws, nextProjects[k], next).filter(ours).forEach(function (t) {
        var p = parseJobName(t.name);
        var payer = dashResolvePayer(p ? p.prefix : '', (t.projects || []).map(function (x) { return x.gid; }), reg);
        payer.shares.forEach(function (c) { upcoming[c] = (upcoming[c] || 0) + 1; });
      });
    });
  } catch (e) { log.push('Next month\'s jobs not read: ' + e.message); }

  var sum = dashSummarize(lines, reg);
  dashWrite_(cfg, key, lines, sum, upcoming, started);
  var secs = Math.round((new Date() - started) / 1000);
  log.unshift(lines.length + ' line(s) from ' + Object.keys(lines.reduce(function (a, l) { a[l.job] = 1; return a; }, {})).length +
    ' Asana job(s) for ' + reg.order.length + ' client(s), ' + tabNameFor(key) + ' (' + secs + 's).');
  if (left) log.push(left + ' task(s) left off as ' + cfg.settings.EXCLUDE_BILLING_STATUSES + '.');
  var flagged = lines.filter(function (l) { return l.amount == null || l.flag; }).length;
  if (flagged) log.push(flagged + ' line(s) need a price or a check (yellow on Dashboard Detail).');
  PropertiesService.getScriptProperties().setProperty('DASH_LAST_LOG', log.join('\n'));
  return { log: log };
}

/** One TV or Radio task -> priced lines for each paying client. */
function dashSpotJob_(cfg, t, kind, status, distUsed) {
  var reg = cfg.reg;
  var p = parseJobName(t.name);
  var gids = (t.projects || []).map(function (x) { return x.gid; });
  var prefix = p ? p.prefix : String(t.name).split(/[\s|]+/)[0].toUpperCase();
  var payer = dashResolvePayer(prefix, gids, reg);
  if (payer.kind === 'none') return [];
  var url = 'https://app.asana.com/0/0/' + t.gid;
  if (!p) return dashLinesFor_(payer, kind, t.name, status, url, function () {
    return [{ label: t.name, amount: null, flag: 'No job number in the Asana name — price manually' }];
  });

  var req = null;
  try { req = readRequestDoc_(t.gid); } catch (e) { req = null; }
  var types = (req && req.types) || {};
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
  var formQty = req && !req.error && req.found ? req.dist[kind === 'TV' ? 'tv' : 'radio'] : undefined;
  var deliveries = customValue_(t, new RegExp('^' + String(cfg.settings.DELIVERIES_FIELD_NAME || 'Deliveries'), 'i'));
  var distKey = req && req.docId ? req.docId + ':' + kind : null;
  var shipDone = distKey && distUsed[distKey];
  if (distKey) distUsed[distKey] = t.name;

  return dashLinesFor_(payer, kind, t.name, status, url, function (rates) {
    var items = [];
    if (!spots.length) items.push({ label: t.name, amount: null, flag: 'Spots not found on the request form or in subtasks — price manually' });
    spots.forEach(function (sp) {
      var job = (/\b(\d{4})-/.exec(sp.label) || [])[1];
      var formType = types[job];
      var pr = /^xx$/i.test(sp.len) ? { amount: null, flag: 'Length is XX — price manually' }
        : (kind === 'TV' ? priceTvSpot(sp.label, sp.len, rates, formType) : priceRadioSpot(sp.label, sp.len, rates));
      var note = pr.kind ? (pr.kind === 'Rev V Only' ? 'Rev V Only' : ':' + Number(sp.len) + ' ' + pr.kind) : '';
      if (formType) note += ' (form: ' + formType + ')';
      items.push({ label: sp.label, amount: pr.amount, flag: pr.flag, note: note });
    });
    var trans = translationScripts(t.name, spots);
    if (trans) items.push({ label: 'Translations x' + trans, amount: trans * rates.RATE_TRANSLATION, note: trans + ' x $' + rates.RATE_TRANSLATION });
    var shipRate = kind === 'TV' ? rates.RATE_TV_SHIP : rates.RATE_RADIO_SHIP;
    if (shipDone) {
      // Same request form as an earlier task: shipping is charged once, on that task.
    } else if (typeof formQty === 'number') {
      items.push({ label: 'Shipping', amount: formQty * shipRate, note: formQty + ' x $' + shipRate + ' (request form)' });
    } else if (typeof deliveries === 'number') {
      items.push({ label: 'Shipping', amount: deliveries * shipRate, note: deliveries + ' x $' + shipRate + ' (Asana Deliveries)' });
    } else {
      var why = !req ? 'No request form attached' : req.error ? req.error : 'Distribution is blank on the request form';
      items.push({ label: 'Shipping', amount: null, flag: why + ' — enter # of deliveries x $' + shipRate });
    }
    return items;
  });
}

/**
 * Prices a job once per paying client (each with its own rates) and keeps that client's share.
 * priceFn(rates) -> [{label, amount, flag, note}]
 */
function dashLinesFor_(payer, section, jobName, status, url, priceFn) {
  var cfg = DASH_CFG_;
  var n = payer.shares.length, out = [];
  var sharedNote = n > 1 ? 'Shared ' + n + ' ways: ' + payer.shares.join(', ') +
    (payer.source === 'projects' ? ' (from Asana client projects)' : payer.source === 'default' ? ' (from Dash Shared Codes)' : '') : '';
  payer.shares.forEach(function (c, i) {
    priceFn(cfg.rates[c] || cfg.rates0).forEach(function (it) {
      out.push({ client: c, section: section, job: jobName, label: it.label, amount: dashShare(it.amount, n, i), full: n > 1 ? it.amount : null,
        flag: it.flag || payer.flag || null, note: [sharedNote, it.note].filter(String).join(' — '), status: status, url: url, shared: n > 1 });
    });
  });
  return out;
}
var DASH_CFG_ = null;

/** Toggl billing window for the month (same rule as AAG: 24th of last month to the 23rd, or today). */
function dashTogglWindow_(cfg, key) {
  var k = parseMonthKey(key), prev = parseMonthKey(addMonths(key, -1));
  var pad = function (x) { return (x < 10 ? '0' : '') + x; };
  var start = prev.y + '-' + pad(prev.m) + '-' + pad(Number(cfg.settings.TOGGL_WINDOW_START_DAY || 24));
  var end = new Date(k.y, k.m - 1, Number(cfg.settings.TOGGL_WINDOW_END_DAY || 23));
  if (new Date() < end) end = new Date();
  return { start: start, end: Utilities.formatDate(end, Session.getScriptTimeZone(), 'yyyy-MM-dd') };
}

/** Art tasks: request-form hours (Toggl if the form has none) x hourly rate, EB deployments, animated banners. */
function dashArtJobs_(cfg, tasks, key, statusOf, log) {
  var reg = cfg.reg, out = [];
  var useToggl = /^y/i.test(String(cfg.settings.USE_TOGGL || 'Yes'));
  var toggl = null;
  var togglHours = function (p) {
    if (!useToggl) return 0;
    if (!toggl) {
      var w = dashTogglWindow_(cfg, key);
      try { toggl = togglHoursByJob_(cfg, w.start, w.end); log.push('Toggl hours read for ' + w.start + ' to ' + w.end + ' (Art jobs without form hours).'); }
      catch (e) { toggl = { byJob: {} }; log.push('Toggl not read: ' + e.message); }
    }
    var h = 0;
    Object.keys(toggl.byJob).forEach(function (k) { var x = toggl.byJob[k]; if (x.job === p.job && (!x.prefix || x.prefix === p.prefix)) h += x.hours; });
    return h;
  };
  var step = Number(cfg.settings.HOURS_ROUNDING || 0.25);
  var freeUsed = {};
  tasks.sort(function (a, b) { return String(a.name).localeCompare(String(b.name)); });
  tasks.forEach(function (t, i) {
    dashToast_('Art ' + (i + 1) + ' of ' + tasks.length + ': ' + t.name);
    var p = parseJobName(t.name);
    var url = 'https://app.asana.com/0/0/' + t.gid;
    var payer = dashResolvePayer(p ? p.prefix : String(t.name).split(/[\s|]+/)[0].toUpperCase(), (t.projects || []).map(function (x) { return x.gid; }), reg);
    if (payer.kind === 'none') return;
    if (!p) {
      out = out.concat(dashLinesFor_(payer, 'Digital/Art', t.name, statusOf(t), url, function () {
        return [{ label: t.name, amount: null, flag: 'No job number in the Asana name — price manually' }];
      }));
      return;
    }
    var req = null;
    try { req = readRequestDoc_(t.gid); } catch (e) { req = { error: e.message }; }
    var hours, deploys = 0, anim = 0, source, flag = null;
    if (req && !req.error && req.found) {
      hours = req.totalHours;
      deploys = (req.qty.ebConquest || 0) + (req.qty.ebCrm || 0);
      anim = req.qty.animate || 0;
      source = 'Request form: ' + hours + ' hrs';
      if (!hours) {
        hours = roundHours(togglHours(p), step);
        if (hours) source += '; ' + hours + ' hrs from Toggl';
        if (!hours && !deploys && !anim) flag = 'No hours on the request form or in Toggl — price manually';
        else if (!hours) flag = 'No design hours on the request form — confirm';
      }
    } else {
      hours = roundHours(togglHours(p), step);
      if (p.artType === 'EB') deploys = 1;
      source = (req && req.error ? req.error : 'No request form attached in Asana') + (hours ? '; ' + hours + ' hrs from Toggl' : '');
      flag = hours ? 'No request form — hours from Toggl, confirm' : 'No request form and no Toggl time yet';
    }
    // Free EB deployments are per client per month (Dash Clients), used by that client's own jobs first come.
    var freeFor = {};
    if (deploys && payer.kind === 'client') {
      var c0 = payer.shares[0], allowance = reg.clients[c0].freeEb;
      var used = freeUsed[c0] || 0;
      freeFor[c0] = Math.max(0, Math.min(deploys, allowance - used));
      freeUsed[c0] = used + freeFor[c0];
    }
    var lines = dashLinesFor_(payer, 'Digital/Art', t.name, statusOf(t), url, function (rates) {
      var rate = rates.RATE_ART_HOUR, dRate = rates.RATE_EB_DEPLOY, aRate = rates.RATE_ANIMATED;
      var free = payer.kind === 'client' ? (freeFor[payer.shares[0]] || 0) : 0;
      var charged = deploys - free;
      var amount = round2(hours * rate + charged * dRate);
      var notes = [hours + ' hrs x $' + rate, source];
      if (deploys) notes.push(deploys + ' deployment' + (deploys > 1 ? 's' : '') + (free ? ' (' + free + ' free)' : '') + (charged ? ' = ' + charged + ' x $' + dRate : ''));
      var items = [{ label: t.name, amount: amount || flag ? amount : 0, note: notes.join('; '), flag: flag }];
      if (anim) items.push({ label: t.name + ' - ' + anim + 'x Animated Banners', amount: round2(anim * aRate), note: anim + ' x $' + aRate });
      return items;
    });
    out = out.concat(lines);
  });
  return out;
}

/* ----------------------------- Writing ----------------------------- */

function dashWrite_(cfg, key, lines, sum, upcoming, started) {
  var ss = SpreadsheetApp.getActive(), reg = cfg.reg;
  var sh = ss.getSheetByName(DASH_TAB) || ss.insertSheet(DASH_TAB, 0);
  sh.clear(); sh.clearConditionalFormatRules();
  var when = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'MMM d, yyyy h:mm a');
  var nextName = tabNameFor(addMonths(key, 1));
  var head = ['Client', 'Group', 'Monthly budget', 'TV', 'Radio', 'Digital / Art', 'Total this month', 'Budget left', '% of budget',
    'Of which shared jobs', 'Marked Billed in Asana', 'Jobs', 'Lines to check', 'Status', 'Jobs set for ' + nextName];
  var W = head.length;
  var rows = [];
  rows.push(['Agency Real Time Dashboard — ' + MONTH_NAMES[parseMonthKey(key).m - 1] + ' ' + parseMonthKey(key).y].concat(blanks_(W - 1)));
  rows.push(['Asana jobs with Billing Month = ' + MONTH_NAMES[parseMonthKey(key).m - 1].slice(0, 3) + ', priced at the rates on "' + DASH_RATES +
    '". Refreshed ' + when + '. Totals are estimates until the billing tab is built.'].concat(blanks_(W - 1)));
  rows.push(blanks_(W));
  rows.push(head);
  var firstData = rows.length + 1;
  var styles = [];
  var groups = [];
  reg.order.forEach(function (c) { var g = reg.clients[c].group; if (groups.indexOf(g) < 0) groups.push(g); });
  var rowFor = function (label, group, s, budget) {
    return [label, group, budget == null ? '' : budget, s.TV, s.Radio, s['Digital/Art'], s.total,
      budget == null ? '' : round2(budget - s.total), budget ? s.total / budget : '', s.shared, s.billedInAsana,
      s.jobCount, s.flags, dashStatus(s.total, budget, s.flags)];
  };
  groups.forEach(function (g) {
    var codes = reg.order.filter(function (c) { return reg.clients[c].group === g; });
    var gs = { TV: 0, Radio: 0, 'Digital/Art': 0, total: 0, shared: 0, billedInAsana: 0, jobCount: 0, flags: 0 }, gb = null, up = 0;
    codes.forEach(function (c) {
      var s = sum.byClient[c], cl = reg.clients[c];
      rows.push(rowFor(cl.name + ' (' + c + ')', g, s, cl.budget).concat([upcoming[c] || 0]));
      styles.push({ row: rows.length, kind: 'client', budget: cl.budget, total: s.total, flags: s.flags });
      Object.keys(gs).forEach(function (k) { gs[k] = round2(gs[k] + (s[k] || 0)); });
      if (cl.budget != null) gb = round2((gb || 0) + cl.budget);
      up += upcoming[c] || 0;
    });
    if (codes.length > 1) {
      // Shared jobs count once per client share, so the group's job count is distinct jobs.
      var jobs = {};
      lines.forEach(function (l) { if (codes.indexOf(l.client) >= 0) jobs[l.job] = 1; });
      gs.jobCount = Object.keys(jobs).length;
      rows.push(rowFor(g + ' total', '', gs, gb).concat([up]));
      styles.push({ row: rows.length, kind: 'group' });
    }
  });
  var allJobs = {};
  lines.forEach(function (l) { allJobs[l.job] = 1; });
  var t = sum.total;
  t.jobCount = Object.keys(allJobs).length;
  var upAll = Object.keys(upcoming).reduce(function (a, c) { return a + upcoming[c]; }, 0);
  rows.push(rowFor('Agency total', '', t, t.budget == null ? null : t.budget).concat([upAll]));
  styles.push({ row: rows.length, kind: 'total' });
  var lastData = rows.length;

  // Lines to check
  // A shared job's line is listed once, with every client that shares it.
  var checks = [], seenCheck = {};
  lines.forEach(function (l) {
    if (l.amount != null && !l.flag) return;
    var k = l.url + '|' + l.label + '|' + l.flag;
    if (seenCheck[k]) { seenCheck[k].clients.push(l.client); if (l.amount != null) seenCheck[k].amount = round2(seenCheck[k].amount + l.amount); return; }
    seenCheck[k] = { clients: [l.client], section: l.section, amount: l.amount, label: l.label, flag: l.flag, url: l.url };
    checks.push(seenCheck[k]);
  });
  rows.push(blanks_(W));
  rows.push(['Lines to check (' + checks.length + ')'].concat(blanks_(W - 1)));
  var checkHead = rows.length;
  if (!checks.length) rows.push(['Nothing to check — every line is priced.'].concat(blanks_(W - 1)));
  checks.forEach(function (l) {
    rows.push([l.clients.length > 1 ? 'Shared: ' + l.clients.join(', ') : reg.clients[l.clients[0]].name + ' (' + l.clients[0] + ')', l.section, l.amount == null ? '' : l.amount, l.label, '', '', '', '', '', '', '', '', '',
      l.flag || 'Needs a price', l.url]);
  });

  sh.getRange(1, 1, rows.length, W).setValues(rows);
  sh.getRange(1, 1, rows.length, W).setFontFamily(DASH_FMT.font).setVerticalAlignment('middle');
  sh.getRange(1, 1).setFontSize(16).setFontWeight('bold').setFontColor(DASH_FMT.title);
  sh.getRange(2, 1).setFontStyle('italic').setFontColor('#666666');
  sh.getRange(4, 1, 1, W).setFontWeight('bold').setBackground(DASH_FMT.header).setWrap(true);
  sh.getRange(firstData, 3, lastData - firstData + 1, 9).setNumberFormat('$#,##0.00');
  sh.getRange(firstData, 9, lastData - firstData + 1, 1).setNumberFormat('0%');
  styles.forEach(function (s) {
    var r = sh.getRange(s.row, 1, 1, W);
    if (s.kind === 'group') r.setFontWeight('bold').setBackground(DASH_FMT.group);
    if (s.kind === 'total') r.setFontWeight('bold').setBackground(DASH_FMT.total);
    if (s.kind === 'client') {
      var c = s.budget == null ? null : s.total > s.budget ? DASH_COLORS.over : s.budget > 0 && s.total >= s.budget * 0.9 ? DASH_COLORS.near : DASH_COLORS.ok;
      if (c) sh.getRange(s.row, 14).setBackground(c);
      if (s.flags) sh.getRange(s.row, 13).setBackground(DASH_COLORS.check);
    }
  });
  sh.getRange(checkHead, 1).setFontWeight('bold').setFontSize(12);
  if (checks.length) {
    sh.getRange(checkHead + 1, 3, checks.length, 1).setNumberFormat('$#,##0.00');
    sh.getRange(checkHead + 1, 14, checks.length, 1).setBackground(DASH_COLORS.check);
  }
  sh.setFrozenRows(4);
  sh.setColumnWidth(1, 250);
  sh.setColumnWidths(2, W - 1, 110);
  sh.setColumnWidth(14, 280);
  sh.setRowHeight(4, 42);

  dashWriteDetail_(cfg, key, lines);
}

function dashWriteDetail_(cfg, key, lines) {
  var ss = SpreadsheetApp.getActive(), reg = cfg.reg;
  var sh = ss.getSheetByName(DASH_DETAIL) || ss.insertSheet(DASH_DETAIL, 1);
  sh.clear();
  var order = {};
  reg.order.forEach(function (c, i) { order[c] = i; });
  var sorted = lines.slice().sort(function (a, b) {
    return order[a.client] - order[b.client] || DASH_SECTIONS.indexOf(a.section) - DASH_SECTIONS.indexOf(b.section) ||
      String(a.job).localeCompare(String(b.job));
  });
  var rows = [['Client', 'Section', 'Asana job', 'Line', 'Amount', 'Full cost (shared jobs)', 'Asana Billing', 'How it was priced', 'Check', 'Asana link']];
  sorted.forEach(function (l) {
    rows.push([l.client, l.section, l.job, l.label, l.amount == null ? '' : l.amount, l.full == null ? '' : l.full, l.status || '',
      l.note || '', l.amount == null ? (l.flag || 'Needs a price') : (l.flag || ''), l.url]);
  });
  sh.getRange(1, 1, rows.length, 10).setValues(rows).setFontFamily(DASH_FMT.font);
  sh.getRange(1, 1, 1, 10).setFontWeight('bold').setBackground(DASH_FMT.header);
  if (rows.length > 1) sh.getRange(2, 5, rows.length - 1, 2).setNumberFormat('$#,##0.00');
  sorted.forEach(function (l, i) { if (l.amount == null || l.flag) sh.getRange(i + 2, 1, 1, 10).setBackground(DASH_COLORS.check); });
  sh.setFrozenRows(1);
  sh.autoResizeColumns(1, 7);
  sh.setColumnWidth(3, 320); sh.setColumnWidth(4, 320); sh.setColumnWidth(8, 320); sh.setColumnWidth(9, 280);
}

function blanks_(n) { var a = []; for (var i = 0; i < n; i++) a.push(''); return a; }
