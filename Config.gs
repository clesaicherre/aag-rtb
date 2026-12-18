/**
 * AAG Real Time Billing — config tabs.
 * Created on first run and pre-filled from the newest month tab, so stores,
 * budgets and recurring charges match what is already in the workbook.
 * Edit the tabs, not this code, when budgets, rates or store groups change.
 */

var TAB_CONFIG = 'RTB Config';
var TAB_STORES = 'RTB Stores';
var TAB_GROUPS = 'RTB Groups';
var TAB_RECURRING = 'RTB Recurring';
var TAB_QUEUE = 'Accrual Queue';
var TAB_SPLITS = 'RTB Splits';
var TAB_ADJUST = 'RTB Adjustments';
var TAB_BUDGETS = 'RTB Budget Changes';

var DEFAULT_SETTINGS = [
  ['ASANA_TV_PROJECT_NAME', '{YEAR} - TV Projects', 'Asana project names; {YEAR} is filled in from the billing month'],
  ['ASANA_RADIO_PROJECT_NAME', '{YEAR} - Radio Projects', ''],
  ['ASANA_ART_PROJECT_NAME', '{YEAR} - Art Projects', ''],
  ['ASANA_BILLING_MONTH_FIELD', '1126445408564384', 'Asana "Billing Month" custom field id'],
  ['ASANA_BILLING_STATUS_FIELD', '187383106469257', 'Asana "Billing" custom field id'],
  ['EXCLUDE_BILLING_STATUSES', 'Canceled, Internal, Meeting Material, Copy Points', 'Tasks with these Billing values are skipped'],
  ['ASANA_LOOKBACK_MONTHS', 9, 'Ignore tasks created more than this many months before the billing month'],
  ['ASANA_WORKSPACE', '', 'Optional; found automatically if blank'],
  ['DELIVERIES_FIELD_NAME', 'Deliveries', 'Number field on TV/Radio tasks; shipping = deliveries x rate. Blank shipping is highlighted if missing'],
  ['TOGGL_WORKSPACE_ID', '', 'Toggl workspace id (number in the Toggl URL)'],
  ['TOGGL_WINDOW_START_DAY', 24, 'Art hours are billed from this day of the prior month...'],
  ['TOGGL_WINDOW_END_DAY', 23, '...through this day of the billing month (or today, if earlier)'],
  ['HOURS_ROUNDING', 0.25, 'Round art hours to the nearest...'],
  ['APPLY_WB_DISCOUNT', 'Yes', 'Take .25 hr (2 hrs or less) or .50 hr (over 2 hrs) off the highest WB project (most hours) per client each month'],
  ['SEPARATE_SHOOT_STORES', 'TCC', 'Stores whose shoot installments are broken out under COST (not counted toward the budget). RTB Recurring rows with Section "Separate" are broken out too'],
  ['MAX_INSTALLMENTS', 3, 'Never spread a job over more than this many months'],
  ['LEGACY_IMPORT_DONE', 'No', 'Set to Yes after the one-time import of open "n of m installs" lines']
];

var DEFAULT_RATES = [
  ['RATE_ART_HOUR', 80, 'Design hourly'],
  ['RATE_EB_DEPLOY', 175, 'Each CRM/EB deployment after the 1 free per client per month (free on one EB project only)'],
  ['RATE_ANIMATED', 50, 'HTML5 animated banner, each (Animate/WBV box)'],
  ['RATE_TV_SHIP', 85, 'Distrib TV/Cable, per delivery'],
  ['RATE_RADIO_SHIP', 20, 'Distrib Radio, per delivery'],
  ['RATE_TRANSLATION', 130, 'Spanish translation, per script (Hispanic TV/Radio spots; vertical versions not counted)'],
  ['TV_NEW_30', 1490, ''], ['TV_NEW_15', 860, ''], ['TV_NEW_10', 740, ''], ['TV_NEW_5', 455, ''],
  ['TV_DONUT_30', 985, ''], ['TV_DONUT_15', 735, ''],
  ['TV_REV_30', 735, ''], ['TV_REV_15', 615, ''], ['TV_REV_10', 510, ''], ['TV_REV_5', 325, ''],
  ['TV_VERTICAL', 500, 'Vertical video - custom'],
  ['TV_REV_V', 670, 'Rev: V Only (any length) - used for Disc Change'],
  ['RADIO_60', 295, ''], ['RADIO_30', 290, ''], ['RADIO_15', 235, ''], ['RADIO_10', 235, ''], ['RADIO_5', 235, '']
];

// AAG jobs that only some stores pay for. Checked before anything in the Asana name.
// Old defaults replaced on an existing RTB Splits tab (only if the row was never edited).
var SPLIT_UPDATES = {
  'AAG 7559': { from: 'TCH, TRA, TGR, TSA, KGR, KRA, KGV, SAS, HGR, NRA, NAS', to: 'NAS, NRA, HGR, SAS, TCH, TRA, TGR, TSA' }
};
var DEFAULT_SPLITS = [
  ['AAG 7612', 'CADI', 'vAuto In-Transit Notice'],
  ['AAG 7558', 'KRA, KGR, KGV', 'Service Specials - Dec'],
  ['AAG 7559', 'NAS, NRA, HGR, SAS, TCH, TRA, TGR, TSA', 'Service Specials - Dec / Holiday Theme'],
  ['AAG 7561', 'AFM, AGV', 'Service Specials - Acura - Dec'],
  ['AAG 7614', 'AFM, AGV, BGMC, CADI, CHEV, GGR, HGR, HGV, KGV, KGR, KRA, LFM, NAS, NRA, SAS, TAS, TCC, TCH, TGR, TSA', 'vAuto Art Cards'],
  ['AAG 1655', 'ALL', 'Family Plan Explainer - General'],
  ['AAG 1656', 'ALL', 'Family Plan Explainer - No Car Wash']
];

// One-off changes to single jobs: move to a later month, or split into a set number of installments.
var DEFAULT_ADJUST = [
  ['AAG 6733', '2027-01', '', 'High Mileage Program (split across all stores) — moved to January'],
  ['AAG 3666', '2027-01', '', 'LFM On Hold Message — moved to January'],
  ['AAG 3681', '2027-01', '', 'LFM 8x8 AutoAttendant Message — moved to January'],
  ['AAG 3683', '2027-01', '', 'LFM Voicemail Greeting Message — moved to January'],
  ['LFM 2620', '', 4, '4 installments, shipping too'],
  ['LFM 2621', '', 4, '4 installments, shipping too'],
  ['NAS 5006', '', 4, 'My26 Final Pricing — 4 installments'],
  // LFM December brought to its $4,000 budget: last November installments moved to months with room.
  ['LFM 2375', '2027-03', '', 'New Owners :30, 2 of 2 — moved to March to bring LFM December to $4,000'],
  ['LFM 2376', '2027-02', '', 'New Owners :15, 2 of 2, with shipping — moved to February to bring LFM December to $4,000'],
  ['LFM 3777', '2027-02', '', 'Service Greeting Message, 2 of 2 — moved to February to bring LFM December to $4,000']
];

// Budget changes that start in a given month. Months before keep the RTB Stores budget.
var DEFAULT_BUDGET_CHANGES = [
  ['LFM', '2027-01', 5000, 'Production budget $5,000 from January 2027 (December stays $4,000)']
];

var DEFAULT_GROUPS = [
  ['UPSTATE', 'AGV, HGV, CHEV, BGMC, KGV, KGR, TGR, GGR, HGR', 'Upstate, Greenville Greer'],
  ['RDU', 'KRA, NRA, TRA', 'RDU, Raleigh'],
  ['AVL', 'NAS, SAS, TAS', 'AVL, Asheville'],
  ['FTM', 'AFM, LFM', 'Fort Myers'],
  ['ALL', '', 'all locations, all stores']
];

function ensureConfigTabs_() {
  var ss = SpreadsheetApp.getActive();
  var latest = latestMonthTab_();
  var seed = latest ? readMonthTab_(latest.sheet) : { stores: [], recurring: [] };

  if (!ss.getSheetByName(TAB_CONFIG)) {
    var sh = ss.insertSheet(TAB_CONFIG, ss.getNumSheets());
    var rows = [['Setting', 'Value', 'Notes']].concat(DEFAULT_SETTINGS, [['', '', '']], DEFAULT_RATES);
    sh.getRange(1, 1, rows.length, 3).setValues(rows);
    sh.getRange(1, 1, 1, 3).setFontWeight('bold');
    sh.autoResizeColumns(1, 3);
  }
  if (!ss.getSheetByName(TAB_STORES)) {
    var st = ss.insertSheet(TAB_STORES, ss.getNumSheets());
    var srows = [['Code', 'Store name (as shown on billing tab)', 'Monthly budget', 'Also bill these prefixes here', 'Part of "all locations" splits?']];
    seed.stores.forEach(function (s) {
      var alias = s.code === 'CGR' ? 'CHEV, BGMC' : '';
      var inAll = (s.code === 'AAG' || s.code === 'COL') ? 'No' : 'Yes';
      srows.push([s.code, s.name, s.budget, alias, inAll]);
    });
    st.getRange(1, 1, srows.length, 5).setValues(srows);
    st.getRange(1, 1, 1, 5).setFontWeight('bold');
    st.getRange(2, 3, Math.max(1, srows.length - 1), 1).setNumberFormat('$#,##0.00');
    st.autoResizeColumns(1, 5);
  }
  if (!ss.getSheetByName(TAB_GROUPS)) {
    var g = ss.insertSheet(TAB_GROUPS, ss.getNumSheets());
    var grows = [['Group', 'Stores that share the cost (one share each)', 'Words in an AAG job name that mean this group']].concat(DEFAULT_GROUPS);
    g.getRange(1, 1, grows.length, 3).setValues(grows);
    g.getRange(1, 1, 1, 3).setFontWeight('bold');
    g.getRange(grows.length + 2, 1).setValue('ALL left blank = every store marked "Yes" on RTB Stores.');
    g.autoResizeColumns(1, 3);
  }
  if (!ss.getSheetByName(TAB_SPLITS)) {
    var sp = ss.insertSheet(TAB_SPLITS, ss.getNumSheets());
    var sprows = [['Job (e.g. AAG 7612)', 'Stores that pay (codes, a group name, ALL, or AAG)', 'Note']].concat(DEFAULT_SPLITS);
    sp.getRange(1, 1, sprows.length, 3).setValues(sprows);
    sp.getRange(1, 1, 1, 3).setFontWeight('bold');
    sp.autoResizeColumns(1, 3);
  } else {
    // Rows still holding an old default are brought up to date; rows someone edited are left alone.
    var spTab = ss.getSheetByName(TAB_SPLITS), spVals = spTab.getDataRange().getValues();
    for (var si = 1; si < spVals.length; si++) {
      var job = String(spVals[si][0] || '').trim(), was = String(spVals[si][1] || '').replace(/\s/g, '').toUpperCase();
      var upd = SPLIT_UPDATES[job];
      if (upd && was === upd.from.replace(/\s/g, '').toUpperCase()) spTab.getRange(si + 1, 2).setValue(upd.to);
    }
  }
  var adj = ss.getSheetByName(TAB_ADJUST);
  if (!adj) {
    adj = ss.insertSheet(TAB_ADJUST, ss.getNumSheets());
    adj.getRange(1, 1, 1, 4).setValues([['Job (e.g. AAG 6733)', 'Bill in month (YYYY-MM; blank = no move)', 'Installments (blank = automatic)', 'Note']]);
    adj.getRange(1, 1, 1, 4).setFontWeight('bold');
    adj.getRange('B:B').setNumberFormat('@');
    adj.setFrozenRows(1);
  }
  // Each seed row is added once; a row someone deletes is not put back.
  var adjVals = adj.getDataRange().getValues(), have = {};
  adjVals.forEach(function (r) { have[String(r[0]).trim().toUpperCase()] = 1; });
  var seeded = String(PropertiesService.getDocumentProperties().getProperty('RTB_ADJUST_SEEDED') || '').split(',');
  var add = DEFAULT_ADJUST.filter(function (d) { return !have[d[0]] && seeded.indexOf(d[0]) < 0; });
  if (add.length) {
    adj.getRange(adj.getLastRow() + 1, 1, add.length, 4).setValues(add);
    adj.autoResizeColumns(1, 4);
  }
  if (add.length) PropertiesService.getDocumentProperties().setProperty('RTB_ADJUST_SEEDED',
    seeded.concat(add.map(function (d) { return d[0]; })).filter(String).join(','));

  var bc = ss.getSheetByName(TAB_BUDGETS);
  if (!bc) {
    bc = ss.insertSheet(TAB_BUDGETS, ss.getNumSheets());
    bc.getRange(1, 1, 1, 4).setValues([['Store', 'From month (YYYY-MM)', 'Monthly budget', 'Note']]);
    bc.getRange(1, 1, 1, 4).setFontWeight('bold');
    bc.getRange('B:B').setNumberFormat('@');
    bc.getRange('C:C').setNumberFormat('$#,##0.00');
    bc.setFrozenRows(1);
  }
  var bcHave = {};
  bc.getDataRange().getValues().forEach(function (r) { bcHave[String(r[0]).trim().toUpperCase() + '|' + normKey_(r[1])] = 1; });
  var bcSeeded = String(PropertiesService.getDocumentProperties().getProperty('RTB_BUDGETS_SEEDED') || '').split(',');
  var bcAdd = DEFAULT_BUDGET_CHANGES.filter(function (d) { var k = d[0] + '|' + d[1]; return !bcHave[k] && bcSeeded.indexOf(k) < 0; });
  if (bcAdd.length) {
    bc.getRange(bc.getLastRow() + 1, 1, bcAdd.length, 4).setValues(bcAdd);
    bc.autoResizeColumns(1, 4);
    PropertiesService.getDocumentProperties().setProperty('RTB_BUDGETS_SEEDED',
      bcSeeded.concat(bcAdd.map(function (d) { return d[0] + '|' + d[1]; })).filter(String).join(','));
  }

  if (!ss.getSheetByName(TAB_RECURRING)) {
    var r = ss.insertSheet(TAB_RECURRING, ss.getNumSheets());
    var start = latest ? latest.key : '';
    var rrows = [['Store', 'Item', 'Amount', 'Section', 'First month (YYYY-MM)', 'Last month (blank = ongoing)']];
    seed.recurring.forEach(function (x) { rrows.push([x.store, x.label, x.amount, 'Other', start, '']); });
    r.getRange(1, 1, rrows.length, 6).setValues(rrows);
    r.getRange(1, 1, 1, 6).setFontWeight('bold');
    r.getRange(1, 5, rrows.length, 2).setNumberFormat('@');
    r.autoResizeColumns(1, 6);
  }
  if (!ss.getSheetByName(TAB_QUEUE)) {
    var q = ss.insertSheet(TAB_QUEUE, 1);
    q.getRange(1, 1, 1, 9).setValues([['Store', 'Item', 'Amount', 'Bill in month (YYYY-MM)', 'Section', 'Job', 'Why', 'Status', 'Billed on tab']]);
    q.getRange(1, 1, 1, 9).setFontWeight('bold');
    q.getRange('D:D').setNumberFormat('@');
    q.setFrozenRows(1);
  }
}

/** Reads all config tabs into one object. */
function loadConfig_() {
  var ss = SpreadsheetApp.getActive();
  var cfg = { settings: {}, rates: {}, stores: [], storeByCode: {}, aliases: {}, groups: {}, groupKeywords: {}, splits: {}, recurring: [] };

  ss.getSheetByName(TAB_CONFIG).getDataRange().getValues().slice(1).forEach(function (r) {
    if (!r[0]) return;
    var k = String(r[0]).trim();
    if (/^(RATE_|TV_|RADIO_)/.test(k)) cfg.rates[k] = Number(r[1]);
    else cfg.settings[k] = r[1];
  });
  cfg.rates.TV_VERTICAL = cfg.rates.TV_VERTICAL || 500;
  if (!(cfg.rates.RATE_TRANSLATION >= 0)) cfg.rates.RATE_TRANSLATION = 130; // row added in a later version

  ss.getSheetByName(TAB_STORES).getDataRange().getValues().slice(1).forEach(function (r) {
    if (!r[0]) return;
    var s = { code: String(r[0]).trim().toUpperCase(), name: String(r[1]), budget: Number(r[2]) || 0, inAll: !/^n/i.test(String(r[4])) };
    cfg.stores.push(s);
    cfg.storeByCode[s.code] = s;
    String(r[3] || '').split(',').map(function (a) { return a.trim().toUpperCase(); }).filter(String)
      .forEach(function (a) { cfg.aliases[a] = s.code; });
  });
  if (!cfg.storeByCode.AAG) {
    var aag = { code: 'AAG', name: 'Anderson Automotive Group', budget: 0, inAll: false };
    cfg.stores.unshift(aag); cfg.storeByCode.AAG = aag;
  }

  ss.getSheetByName(TAB_GROUPS).getDataRange().getValues().slice(1).forEach(function (r) {
    if (!r[0] || /left blank/.test(r[0])) return;
    var g = String(r[0]).trim().toUpperCase();
    cfg.groups[g] = String(r[1] || '').split(',').map(function (c) { return c.trim().toUpperCase(); }).filter(String);
    cfg.groupKeywords[g] = String(r[2] || '').split(',').map(function (c) { return c.trim(); }).filter(String);
  });
  if (!cfg.groups.ALL || !cfg.groups.ALL.length) {
    cfg.groups.ALL = cfg.stores.filter(function (s) { return s.inAll; }).map(function (s) { return s.code; });
  }
  delete cfg.groupKeywords.ALL; // 'all locations' is handled by the split-between parser

  var spSheet = ss.getSheetByName(TAB_SPLITS);
  if (spSheet) spSheet.getDataRange().getValues().slice(1).forEach(function (r) {
    var m = /([A-Z]{2,6})\s*(\d{4})/.exec(String(r[0] || '').toUpperCase());
    var codes = String(r[1] || '').split(/[,;\/]/).map(function (c) { return c.trim().toUpperCase(); }).filter(String);
    if (m && codes.length) cfg.splits[m[1] + ' ' + m[2]] = codes;
  });

  cfg.adjust = {};
  var adSheet = ss.getSheetByName(TAB_ADJUST);
  if (adSheet) adSheet.getDataRange().getValues().slice(1).forEach(function (r) {
    var m = /([A-Z]{2,6})\s*(\d{4})/.exec(String(r[0] || '').toUpperCase());
    if (!m) return;
    var month = normKey_(r[1]), parts = Math.floor(Number(r[2]) || 0);
    if (!/^\d{4}-\d{2}$/.test(month)) month = '';
    if (month || parts > 1) cfg.adjust[m[1] + ' ' + m[2]] = { month: month, parts: parts > 1 ? Math.min(parts, 12) : 0 };
  });

  cfg.budgetChanges = [];
  var bcSheet = ss.getSheetByName(TAB_BUDGETS);
  if (bcSheet) bcSheet.getDataRange().getValues().slice(1).forEach(function (r) {
    var code = String(r[0] || '').trim().toUpperCase(), from = normKey_(r[1]);
    if (code && /^\d{4}-\d{2}$/.test(from) && r[2] !== '' && !isNaN(Number(r[2])))
      cfg.budgetChanges.push({ store: cfg.aliases[code] || code, from: from, budget: Number(r[2]) });
  });

  ss.getSheetByName(TAB_RECURRING).getDataRange().getValues().slice(1).forEach(function (r) {
    if (!r[0] || r[2] === '') return;
    cfg.recurring.push({ store: String(r[0]).trim().toUpperCase(), label: String(r[1]), amount: Number(r[2]),
      section: r[3] || 'Other', first: normKey_(r[4]), last: normKey_(r[5]) });
  });
  return cfg;
}

/** Each store's budget for the month being built: the latest RTB Budget Changes row on or before it. */
function applyBudgetChanges_(cfg, targetKey) {
  var n = [];
  cfg.stores.forEach(function (s) {
    var best = null;
    (cfg.budgetChanges || []).forEach(function (b) {
      if (b.store === s.code && b.from <= targetKey && (!best || b.from >= best.from)) best = b;
    });
    if (best && best.budget !== s.budget) { s.budget = best.budget; n.push(s.code + ' $' + best.budget.toFixed(2)); }
  });
  return n;
}

function normKey_(v) {
  if (!v) return '';
  if (Object.prototype.toString.call(v) === '[object Date]') return monthKey(v.getFullYear(), v.getMonth() + 1);
  return String(v).trim().slice(0, 7);
}

/** Newest tab named like 'November 26'. */
function latestMonthTab_(excludeName) {
  var best = null;
  SpreadsheetApp.getActive().getSheets().forEach(function (sh) {
    if (sh.getName() === excludeName) return;
    var key = monthKeyFromTabName(sh.getName());
    if (key && (!best || key > best.key)) best = { key: key, sheet: sh };
  });
  return best;
}

/**
 * Reads an existing month tab: store blocks with budgets, recurring charges,
 * and open 'n of m installs' lines (for the one-time import).
 */
function readMonthTab_(sheet) {
  var vals = sheet.getDataRange().getValues();
  var stores = [], recurring = [], installments = [];
  var cur = null, section = '', lastJob = '';
  for (var i = 0; i < vals.length; i++) {
    var a = String(vals[i][0] || '').trim(), b = String(vals[i][1] || '').trim(), d = vals[i][3];
    var head = /^[A-Za-z]+\s*(?:\(\s*\$?([\d,\.]+)\s*\))?\s*$/.exec(a);
    if (head && MONTH_NAMES.indexOf(a.split(/[\s(]/)[0]) >= 0 && vals[i + 1] && /^client$/i.test(String(vals[i + 1][0]).trim())) {
      var nameRow = vals[i + 2] || [];
      var name = String(nameRow[0] || '').trim();
      var codeM = /\(([A-Z]{2,6})\)\s*$/.exec(name);
      var code = codeM ? codeM[1] : (/anderson automotive group/i.test(name) ? 'AAG' : null);
      cur = code ? { code: code, name: name, budget: head[1] ? Number(head[1].replace(/,/g, '')) : 0 } : null;
      if (cur && !stores.some(function (s) { return s.code === cur.code; })) stores.push(cur);
      section = ''; lastJob = '';
      continue;
    }
    if (!cur) continue;
    if (/^(tv|radio|digital\s*\/\s*art)$/i.test(b)) { section = /digital/i.test(b) ? 'Digital/Art' : (/radio/i.test(b) ? 'Radio' : 'TV'); continue; }
    if (!b || typeof d !== 'number') continue;
    if (/^\d|^[A-Z]{2,6}\s+\d{4}/.test(b) && !/^shipping/i.test(b)) lastJob = b;
    if (cur.code !== 'AAG' && /autoflyte|mystery shop|website hosting/i.test(b)) {
      recurring.push({ store: cur.code, label: b, amount: d });
      continue;
    }
    var inst = parseInstallment(b);
    if (inst && inst.n < inst.of && cur.code !== 'AAG') {
      installments.push({ store: cur.code, label: b, amount: d, inst: inst,
        section: section || sectionFromJob(/^shipping|^translation/i.test(b) ? lastJob : b) || 'Other',
        job: /^shipping|^translation/i.test(b) ? lastJob : b });
    }
  }
  return { stores: stores, recurring: recurring, installments: installments };
}

/**
 * One time only: turns the open 'n of m installs' lines on the newest month tab
 * into Accrual Queue rows for the remaining installments.
 */
function importLegacyInstallments_(cfg) {
  if (/^y/i.test(String(cfg.settings.LEGACY_IMPORT_DONE))) return 0;
  var latest = latestMonthTab_();
  if (!latest) return 0;
  var data = readMonthTab_(latest.sheet);
  var q = SpreadsheetApp.getActive().getSheetByName(TAB_QUEUE);
  var rows = [];
  data.installments.forEach(function (x) {
    for (var n = x.inst.n + 1; n <= x.inst.of; n++) {
      rows.push([x.store, withInstallment(x.label, n, x.inst.of), x.amount, addMonths(latest.key, n - x.inst.n),
        x.section, x.job, 'Carried from ' + latest.sheet.getName(), 'Open', '']);
    }
  });
  if (rows.length) q.getRange(q.getLastRow() + 1, 1, rows.length, 9).setValues(rows);
  setSetting_('LEGACY_IMPORT_DONE', 'Yes');
  return rows.length;
}

function setSetting_(key, value) {
  var sh = SpreadsheetApp.getActive().getSheetByName(TAB_CONFIG);
  var vals = sh.getRange(1, 1, sh.getLastRow(), 1).getValues();
  for (var i = 0; i < vals.length; i++) {
    if (String(vals[i][0]).trim() === key) { sh.getRange(i + 1, 2).setNumberFormat('@').setValue(String(value)); return; }
  }
  sh.appendRow([key, value, '']);
  sh.getRange(sh.getLastRow(), 2).setNumberFormat('@').setValue(String(value));
}

// Budget changes given by Cory (Dec 2026). Written to RTB Stores once, on the next build;
// after that, change budgets on the RTB Stores tab directly.
var BUDGET_UPDATE = { id: '2026-12', budgets: {
  TCC: 20000, CGR: 10500, TRA: 9000, KRA: 7000, KGV: 6000, TGR: 6500, TAS: 7000,
  NAS: 6500, NRA: 7000, TCH: 4000, KGR: 4500, AFM: 4000, LFM: 4000, COL: 0 } };

function applyBudgetUpdate_() {
  var ss = SpreadsheetApp.getActive();
  var cfgSh = ss.getSheetByName(TAB_CONFIG), sh = ss.getSheetByName(TAB_STORES);
  if (!cfgSh || !sh) return 0;
  var done = cfgSh.getDataRange().getValues().some(function (r) {
    return String(r[0]).trim() === 'BUDGETS_APPLIED' && normKey_(r[1]) === BUDGET_UPDATE.id;
  });
  if (done) return 0;
  var vals = sh.getDataRange().getValues(), left = {}, n = 0;
  Object.keys(BUDGET_UPDATE.budgets).forEach(function (k) { left[k] = 1; });
  for (var i = 1; i < vals.length; i++) {
    var code = String(vals[i][0]).trim().toUpperCase();
    if (code in BUDGET_UPDATE.budgets) { sh.getRange(i + 1, 3).setValue(BUDGET_UPDATE.budgets[code]); delete left[code]; n++; }
  }
  Object.keys(left).forEach(function (code) { sh.appendRow([code, code, BUDGET_UPDATE.budgets[code], '', 'Yes']); n++; });
  setSetting_('BUDGETS_APPLIED', BUDGET_UPDATE.id);
  return n;
}

/**
 * Shoot installments read from the shoot-sheet pictures on the old Accruals tab.
 * Added to Accrual Queue once (skipped if a row with the same Job text exists).
 * Shoots already in progress (Greenville Greer, Asheville, Raleigh/Sanford, TCC Location)
 * are already in Accrual Queue from the November tab.
 */
var SHOOT_SEED = [
  { job: 'AAG Raleigh Green Screen Shoot', start: '2027-01', months: 4, amount: 308.13,
    stores: ['TRA', 'TSA', 'TAS', 'TGR', 'TCC', 'KRA', 'KGV', 'KGR', 'CGR', 'HGV', 'SAS'] },
  { job: 'AAG Raleigh Green Screen Shoot', start: '2027-01', months: 6, amount: 918.30,
    stores: ['TCH', 'NRA', 'NAS'] }
];

function seedShoots_() {
  var q = SpreadsheetApp.getActive().getSheetByName(TAB_QUEUE);
  if (!q) return 0;
  var have = {};
  q.getDataRange().getValues().forEach(function (r) { have[String(r[0]).trim() + '|' + String(r[5])] = 1; });
  var rows = [];
  SHOOT_SEED.forEach(function (sd) {
    sd.stores.forEach(function (st) {
      var job = sd.job + ' (' + sd.months + ' months from ' + sd.start + ')';
      if (have[st + '|' + job]) return;
      for (var n = 1; n <= sd.months; n++) {
        rows.push([st, sd.start + ' - ' + sd.job + ' - ' + n + ' of ' + sd.months + ' installs', sd.amount,
          addMonths(sd.start, n - 1), 'Digital/Art', job, 'Shoot sheet on old Accruals tab', 'Open', '']);
      }
    });
  });
  if (rows.length) {
    q.getRange('D:D').setNumberFormat('@');
    q.getRange(q.getLastRow() + 1, 1, rows.length, 9).setValues(rows);
  }
  return rows.length;
}
