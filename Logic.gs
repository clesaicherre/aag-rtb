/**
 * AAG Real Time Billing — pure logic (no Google services used here).
 * Parsing job names, pricing spots, splitting shared jobs, and fitting each
 * store under its budget. Kept separate so it can be tested outside Sheets.
 */

var MONTH_NAMES = ['January', 'February', 'March', 'April', 'May', 'June', 'July',
  'August', 'September', 'October', 'November', 'December'];
var MONTH_ABBR = ['JAN', 'FEB', 'MAR', 'APR', 'MAY', 'JUN', 'JUL', 'AUG', 'SEP', 'OCT', 'NOV', 'DEC'];

/** 'YYYY-MM' key for a year and 1-based month. */
function monthKey(y, m) { return y + '-' + (m < 10 ? '0' : '') + m; }

function parseMonthKey(key) {
  var p = String(key).split('-');
  return { y: Number(p[0]), m: Number(p[1]) };
}

function addMonths(key, n) {
  var k = parseMonthKey(key);
  var idx = k.y * 12 + (k.m - 1) + n;
  return monthKey(Math.floor(idx / 12), (idx % 12) + 1);
}

/** Tab name in the existing style, e.g. 'December 26'. */
function tabNameFor(key) {
  var k = parseMonthKey(key);
  return MONTH_NAMES[k.m - 1] + ' ' + String(k.y).slice(-2);
}

/** Reads a tab name like 'November 26' back into '2026-11' (null if not a month tab). */
function monthKeyFromTabName(name) {
  var m = /^([A-Za-z]+)\s?(\d{2})$/.exec(String(name).trim());
  if (!m) return null;
  var idx = MONTH_NAMES.map(function (s) { return s.toLowerCase(); }).indexOf(m[1].toLowerCase());
  if (idx < 0) return null;
  return monthKey(2000 + Number(m[2]), idx + 1);
}

function round2(x) { return Math.round(x * 100) / 100; }

/** Splits an amount into n installments; the last one absorbs rounding. */
function splitAmount(amount, n) {
  if (amount == null || amount === '') { var blanks = []; for (var b = 0; b < n; b++) blanks.push(null); return blanks; }
  var each = Math.floor((amount / n) * 100) / 100;
  var parts = [];
  for (var i = 0; i < n - 1; i++) parts.push(each);
  parts.push(round2(amount - each * (n - 1)));
  return parts;
}

/**
 * Reads the leading code and job number from an Asana task name.
 *  'TRA 2556-2557 - December Toyotathon - General TV' -> {prefix:'TRA', job:'2556', range:true}
 *  'NAS 2589-30-26 - Certified Nissan Super Sale TV' -> {prefix:'NAS', job:'2589', len:'30'}
 *  'LFM 7640-26 WB - December Offer'                  -> {prefix:'LFM', job:'7640', artType:'WB'}
 */
/** Shoot installments ("2026-04-22 - AAG Greenville Greer 5 of 6", "AAG TCC Location Shoot …")
 *  sit with AutoFlyte and Mystery Shops in the plain "Other" lines, not under Digital/Art. */
function isShootLine(label) {
  var s = String(label || '');
  return /\bshoot\b/i.test(s) || /^\d{4}-\d{2}(-\d{2})?\s*-\s*AAG\b/i.test(s);
}

/** Section from the job number, for lines whose section header is missing or wrong
 *  on a month tab: 1xxx/2xxx = TV, 3xxx = Radio, 6xxx/7xxx = Digital/Art.
 *  'KGV 2499-15-26 - Family Plan TV - 2 of 2 installs' -> 'TV'. Returns '' if no job number. */
function sectionFromJob(label) {
  var m = /\b[A-Z]{2,6}\s+(\d)\d{3}-\d{2}/.exec(String(label || ''));
  if (!m) return '';
  return { '1': 'TV', '2': 'TV', '3': 'Radio', '6': 'Digital/Art', '7': 'Digital/Art' }[m[1]] || '';
}

function parseJobName(name) {
  var s = String(name || '').trim();
  //            prefix        job      range end | len      year   | year only      art type
  var m = /^([A-Z]{2,6})\s+(\d{4})(?:-(\d{4})|-(\d{2}|XX)-(\d{2})|-(\d{2}))?\b\s*([A-Z]{2,4}\b)?/.exec(s);
  if (!m) return null;
  var out = { prefix: m[1], job: m[2], raw: s };
  if (m[3]) { out.range = true; out.rangeEnd = m[3]; } // 2556-2557 -> spots on request form / subtasks
  if (m[4]) out.len = m[4];            // 2589-30-26 -> single spot, :30
  if (m[7] && m[6]) out.artType = m[7]; // 7640-26 WB
  return out;
}

/**
 * Spot (deliverable) subtasks end with ':' and start with an ISCI,
 * e.g. 'TRA 2556-15-26 - December Toyotathon - General:'.
 */
function parseSpotSubtask(name) {
  var s = String(name || '').trim();
  var m = /^([A-Z]{2,6})\s+(\d{4})-(\d{2}|XX)-(\d{2})\b.*:\s*$/.exec(s);
  if (!m) return null;
  return { prefix: m[1], job: m[2], len: m[3], label: s.replace(/:\s*$/, ''), raw: s };
}

/** TV price for one spot. Returns {amount, kind, flag}. */
// formType: the TYPE column on the TV request form for this spot (New, Donut, Disc Change...), if any.
function tvKindFromText(t) {
  t = String(t || '').toLowerCase();
  if (/disc(laimer)?\.?\s*change|\[\s*disclaimer\b|rev\s*:?\s*v\s*only|\bv\s*only\b/.test(t)) return 'RevV';
  if (/charge as revision|\brev(ised|ision)?\b|rev\s*:?\s*a\s*\+?\s*v|a\+v/.test(t)) return 'Rev';
  if (/donut/.test(t)) return 'Donut';
  if (/\bnew\b/.test(t)) return 'New';
  return null;
}
function priceTvSpot(label, len, rates, formType) {
  var t = String(label).toLowerCase();
  if (/vertical/.test(t)) return { amount: rates.TV_VERTICAL, kind: 'Vertical' };
  var kind = tvKindFromText(formType) || tvKindFromText(label) || 'New';
  if (kind === 'RevV') {
    var v = rates.TV_REV_V != null ? rates.TV_REV_V : 670;
    return { amount: v, kind: 'Rev V Only' };
  }
  var key = 'TV_' + kind.toUpperCase() + '_' + String(Number(len));
  if (rates[key] == null) {
    return { amount: null, kind: kind, flag: 'No rate for :' + len + ' ' + kind + ' — enter price' };
  }
  return { amount: rates[key], kind: kind };
}
/**
 * Number of Spanish scripts to translate on a TV/Radio job: spots whose name says Hispanic/Spanish
 * (or every spot, when only the job name says so), not counting vertical versions of a spot.
 */
function translationScripts(jobName, spots) {
  var hisp = /\b(hisp|hispanic|spanish|espa[nñ]ol)\b/i;
  var marked = spots.filter(function (s) { return hisp.test(s.label); });
  var list = marked.length ? marked : (hisp.test(jobName) ? spots : []);
  return list.filter(function (s) { return !/\bvertical\b/i.test(s.label); }).length;
}

function priceRadioSpot(label, len, rates) {
  var t = String(label).toLowerCase();
  if (/on hold|auto ?attendant|voicemail/.test(t)) {
    return { amount: null, kind: 'On Hold', flag: 'On-hold / phone message — enter price' };
  }
  var key = 'RADIO_' + String(Number(len));
  if (rates[key] == null) return { amount: null, kind: 'Radio', flag: 'No radio rate for :' + len + ' — enter price' };
  return { amount: rates[key], kind: 'Radio' };
}

/**
 * Works out who pays for a job.
 *  - Store code (or alias like CHEV->CGR) -> that store
 *  - 'AAG' + 'Bill to AAG'                -> the AAG block
 *  - 'AAG' + 'Split between X, Y'         -> those stores
 *  - 'AAG' + a group keyword (Upstate…)   -> that group's stores
 *  - otherwise null (not an Anderson job) or AAG flagged for a split decision
 * Returns {kind:'store'|'aag'|'split'|'none', shares:[storeCode...], flag}
 */
function resolvePayer(prefix, name, cfg, note) {
  var p = String(prefix || '').toUpperCase();
  var store = cfg.aliases[p] || (cfg.storeByCode[p] ? p : null);
  if (store && store !== 'AAG') return { kind: 'store', shares: [store] };
  if (p !== 'AAG') return { kind: 'none', shares: [] };

  // RTB Splits tab: a fixed list of stores for this job number wins over everything else.
  var fixed = splitOverride(name, cfg);
  if (fixed) return fixed;

  // Explicit instructions in the Asana name win, then the request form's BILLING NOTES,
  // then a group keyword in the name (Upstate, Raleigh...). Nothing noted -> all stores.
  var explicit = function (text) {
    text = String(text || '');
    if (/bill(ed)?\s+to\s+aag/i.test(text)) return { kind: 'aag', shares: [] };
    var sm = /split\s+(?:evenly\s+)?(?:between|across|among)\s+([^)\]]+)/i.exec(text) ||
             /bill(?:ed)?\s+(?:evenly\s+)?(?:between|across|among)\s*\(?\s*([^)\]]+)/i.exec(text);
    if (!sm) return null;
    if (/\ball\b/i.test(sm[1])) return { kind: 'split', shares: cfg.groups.ALL.slice(), group: 'All locations' };
    var codes = sm[1].split(/[,&\/;]|\band\b/i).map(function (c) { return c.replace(/[^A-Za-z]/g, '').toUpperCase(); })
      .filter(function (c) { return c && (cfg.storeByCode[c] || cfg.aliases[c]) && c !== 'AAG'; });
    return codes.length ? { kind: 'split', shares: codes } : null;
  };
  var r = explicit(name);
  if (r) { r.source = 'name'; return r; }
  r = explicit(note);
  if (r) { r.source = 'form'; return r; }

  var text = String(name || '');
  // One store code named in the job (AAG 3665-00-26 - AFM - On Hold Message) -> that store.
  var named = {};
  (text.match(/\b[A-Z]{3,4}\b/g) || []).forEach(function (c) {
    if (c === 'AAG') return;
    var st = cfg.aliases[c] || (cfg.storeByCode[c] ? c : null);
    if (st && st !== 'AAG') named[st] = 1;
  });
  if (Object.keys(named).length === 1) return { kind: 'store', shares: [Object.keys(named)[0]], source: 'name' };
  // Several store codes listed (Service Specials - KRA, KGR, KGV Only) -> split between them.
  var listed = (text.match(/\b[A-Z]{3,4}\b/g) || []).filter(function (c, i, a) {
    return c !== 'AAG' && a.indexOf(c) === i && (cfg.aliases[c] || cfg.storeByCode[c]) && (cfg.aliases[c] || c) !== 'AAG';
  });
  if (Object.keys(named).length > 1) return { kind: 'split', shares: listed, source: 'name' };

  var keys = Object.keys(cfg.groupKeywords);
  for (var i = 0; i < keys.length; i++) {
    var g = keys[i];
    var kws = cfg.groupKeywords[g];
    for (var j = 0; j < kws.length; j++) {
      if (kws[j] && text.toLowerCase().indexOf(kws[j].toLowerCase()) >= 0) {
        return { kind: 'split', shares: cfg.groups[g].slice(), group: g, source: 'name' };
      }
    }
  }
  if (cfg.groups.ALL && cfg.groups.ALL.length) {
    return { kind: 'split', shares: cfg.groups.ALL.slice(), group: 'All locations', source: 'default' };
  }
  return { kind: 'aag', shares: [], flag: 'AAG job with no split noted — confirm with Jess how to split' };
}

/** The RTB Splits row for the job (or any job in a range like AAG 1655-1656), as a payer. */
function splitOverride(name, cfg) {
  if (!cfg.splits) return null;
  var p = parseJobName(name);
  if (!p) return null;
  var lo = Number(p.job), hi = p.rangeEnd ? Number(p.rangeEnd) : lo;
  for (var n = lo; n <= hi && n - lo <= 30; n++) {
    var codes = cfg.splits[p.prefix + ' ' + n];
    if (!codes) continue;
    if (codes.length === 1 && codes[0] === 'AAG') return { kind: 'aag', shares: [], source: 'splits' };
    var shares = [], group = null;
    codes.forEach(function (c) {
      if (cfg.groups[c]) { shares = shares.concat(cfg.groups[c]); group = c === 'ALL' ? 'All locations' : c; }
      else if (cfg.storeByCode[c] || cfg.aliases[c]) shares.push(c);
    });
    if (!shares.length) return null;
    if (shares.length === 1) return { kind: 'store', shares: [cfg.aliases[shares[0]] || shares[0]], source: 'splits' };
    return { kind: 'split', shares: shares, group: codes.length === 1 ? group : null, source: 'splits' };
  }
  return null;
}

/**
 * Rate check for one billed line: the rate it implies and whether that matches the rate card.
 * full = the whole cost (AAG block column E) when the line is one store's share.
 * Returns null for lines it cannot judge (art hours, on-hold messages, shares with no full cost).
 * status: 'OK' | 'Check type' (matches another rate for that length) | 'Out of line'.
 */
function rateLineCheck(label, section, amount, rates, full) {
  var s = String(label || '').trim();
  var amt = typeof full === 'number' && full > 0 ? full : amount;
  if (typeof amt !== 'number' || !(amt > 0) || !s) return null;
  var inst = parseInstallment(s);
  var total = inst ? amt * inst.of : amt;
  var tol = inst ? inst.of + 0.5 : 0.5; // installments are often rounded to whole dollars by hand
  var near = function (a, b) { return a != null && Math.abs(a - b) <= tol; };
  var out = function (category, rate, implied, status, detail) {
    return { category: category, rate: rate, implied: round2(implied), status: status, detail: detail || '' };
  };

  if (/^shipping/i.test(s)) {
    if (section !== 'TV' && section !== 'Radio') return null;
    var r = section === 'TV' ? rates.RATE_TV_SHIP : rates.RATE_RADIO_SHIP;
    var n = Math.round(total / r);
    if (n >= 1 && near(total, n * r)) return out(section + ' shipping (per delivery)', r, total / n, 'OK', n + ' deliver' + (n > 1 ? 'ies' : 'y'));
    return out(section + ' shipping (per delivery)', r, total, 'Out of line', '$' + round2(total) + ' is not a whole number of $' + r + ' deliveries');
  }
  var tm = /^translations?\s*x\s*(\d+)/i.exec(s);
  if (tm || /^translation/i.test(s)) {
    var k = tm ? Number(tm[1]) : Math.max(1, Math.round(total / rates.RATE_TRANSLATION));
    return out('Translation (per script)', rates.RATE_TRANSLATION, total / k, near(total, k * rates.RATE_TRANSLATION) ? 'OK' : 'Out of line', k + ' script' + (k > 1 ? 's' : ''));
  }
  if (section !== 'TV' && section !== 'Radio') return null;
  var p = parseJobName(s);
  if (!p || !p.len || !/^\d+$/.test(p.len) || Number(p.len) === 0) return null; // -00- = live read, EB video, on hold

  var len = Number(p.len), cands = {};
  if (section === 'Radio') {
    var rr = priceRadioSpot(s, len, rates);
    if (rr.amount == null) return null;
    return out('Radio :' + len, rr.amount, total, near(total, rr.amount) ? 'OK' : 'Out of line');
  }
  var exp = priceTvSpot(s, len, rates);
  ['NEW', 'DONUT', 'REV'].forEach(function (kind) { if (rates['TV_' + kind + '_' + len] != null) cands['TV :' + len + ' ' + kind.charAt(0) + kind.slice(1).toLowerCase()] = rates['TV_' + kind + '_' + len]; });
  cands['TV Vertical'] = rates.TV_VERTICAL;
  cands['TV Rev V Only (Disc Change)'] = rates.TV_REV_V;
  var cat = exp.kind === 'Vertical' ? 'TV Vertical' : exp.kind === 'Rev V Only' ? 'TV Rev V Only (Disc Change)' : 'TV :' + len + ' ' + exp.kind;
  if (exp.amount == null) return null;
  if (near(total, exp.amount)) return out(cat, exp.amount, total, 'OK');
  var other = Object.keys(cands).filter(function (c) { return near(total, cands[c]); })[0];
  if (other) return out(cat, exp.amount, total, 'Check type', 'Billed at the ' + other + ' rate ($' + cands[other] + ')');
  return out(cat, exp.amount, total, 'Out of line', 'No TV rate for :' + len + ' is $' + round2(total));
}

/** Turns a list of share codes (may include aliases like CHEV) into {store: count}. */
function shareCounts(shares, cfg) {
  var out = {};
  shares.forEach(function (c) {
    var s = cfg.aliases[c] || c;
    out[s] = (out[s] || 0) + 1;
  });
  return out;
}

/** Rounds hours to the nearest step (0.25 by default). */
function roundHours(h, step) {
  step = step || 0.25;
  return Math.round(h / step) * step;
}

/** Complimentary web-banner discount from the Rules tab: .25 hr if <= 2 hrs, else .50 hr. */
function wbDiscountHours(hours) { return hours <= 2 ? 0.25 : 0.5; }

/** Pulls 'PREFIX ####' job keys out of free text such as a Toggl description. */
function jobKeysInText(text) {
  var out = [];
  var re = /\b([A-Z]{2,6})[\s-]?(\d{4})\b/g;
  var m;
  while ((m = re.exec(String(text || '')))) out.push({ prefix: m[1], job: m[2] });
  if (!out.length) {
    var re2 = /\b(\d{4})-26\b/g;
    while ((m = re2.exec(String(text || '')))) out.push({ prefix: null, job: m[1] });
  }
  return out;
}

/** Reads 'n of m' installment text. */
function parseInstallment(label) {
  var m = /(\d+)\s*of\s*(\d+)(\s*install(ment)?s?)?/i.exec(String(label || ''));
  if (!m) return null;
  var n = Number(m[1]), of = Number(m[2]);
  if (!(of >= 2 && of <= 12 && n >= 1 && n <= of)) return null;
  return { n: n, of: of, text: m[0] };
}

function withInstallment(label, n, of) {
  var base = String(label).replace(/\s*[-:]?\s*\d+\s*of\s*\d+(\s*install(ment)?s?)?\s*$/i, '');
  return base + ' - ' + n + ' of ' + of + ' installs';
}

/**
 * Fits one store within its budget (tolerance is the allowed overage; 0 = none).
 *
 * lines: [{amount, deferrable, unit, label, ...}] — lines that share a `unit`
 *   (a job and its shipping) are split or moved together.
 *
 * Jobs are only ever split, never moved whole. Order of preference:
 *   1. split ONE job in 2 (half now, half next month): the smallest job that
 *      gets the store within budget that way
 *   2. otherwise split ONE job in 3 the same way
 *   3. otherwise split the largest job in 3 and try again with the next job
 * A job's shipping line shares its unit, so it is split the same way.
 * Never splits a job more than 3 ways (maxSplit).
 *
 * Returns {lines, queued:[{line, monthOffset, n, of}], before, after, over, status}
 */
function fitBudget(lines, budget, tolerance, maxSplit) {
  maxSplit = maxSplit || 3;
  var cap = budget + tolerance;
  var total = function (ls) { return round2(ls.reduce(function (a, l) { return a + (l.amount || 0); }, 0)); };
  var before = total(lines);
  var queued = [];
  var working = lines.slice();
  var actions = [];
  var forcedActions = [];

  // Jobs given a set number of installments (RTB Adjustments): split first, budget or not.
  var splitUnit = function (u, n, forced) {
    u.lines.forEach(function (l) {
      var parts = splitAmount(l.amount, n);
      var nowLine = shallowCopy(l);
      nowLine.amount = parts[0];
      nowLine.label = withInstallment(l.label, 1, n);
      nowLine.deferrable = false;
      replaceLine(working, l, nowLine);
      for (var i = 1; i < n; i++) {
        var later = shallowCopy(l);
        later.amount = parts[i];
        later.label = withInstallment(l.label, i + 1, n);
        later.deferrable = false;
        queued.push({ line: later, monthOffset: i, n: i + 1, of: n, forced: forced });
      }
    });
  };
  var forcedUnits = {};
  working.forEach(function (l) {
    if (!l.deferrable || !l.unit) return;
    var u = forcedUnits[l.unit] = forcedUnits[l.unit] || { lines: [], n: 0 };
    u.lines.push(l);
    if (l.forceSplit > 1) u.n = Math.max(u.n, l.forceSplit);
  });
  Object.keys(forcedUnits).forEach(function (k) {
    var u = forcedUnits[k];
    if (!(u.n > 1)) return;
    splitUnit(u, u.n, true);
    forcedActions.push('Split ' + u.lines[0].label + ' over ' + u.n + ' months (set on RTB Adjustments)' +
      (u.lines.length > 1 ? ' (shipping split too)' : ''));
  });
  var base = total(working);

  if (!(budget > 0) || base <= cap) {
    return { lines: working, queued: queued, before: before, after: base, actions: actions, forcedActions: forcedActions,
      status: base > cap ? 'OVER (no budget set)' : before > cap
        ? 'Within budget after splitting $' + round2(before - base).toFixed(2) + ' into later months (was $' + round2(before - budget).toFixed(2) + ' over budget) — tell Jess'
        : 'OK' };
  }

  var guard = 0;
  while (total(working) > cap && guard++ < 50) {
    var over = round2(total(working) - cap);
    var units = {};
    working.forEach(function (l) {
      if (!l.deferrable || !l.unit) return;
      units[l.unit] = units[l.unit] || { key: l.unit, amount: 0, lines: [] };
      units[l.unit].amount = round2(units[l.unit].amount + (l.amount || 0));
      units[l.unit].lines.push(l);
    });
    var list = Object.keys(units).map(function (k) { return units[k]; })
      .filter(function (u) { return u.amount > 0; });
    if (!list.length) break;

    var chosen = null, n = 0;
    for (var ways = 2; ways <= maxSplit && !chosen; ways++) {
      var fits = list.filter(function (u) { return u.amount - u.amount / ways >= over; })
        .sort(function (a, b) { return a.amount - b.amount; });
      if (fits.length) { chosen = fits[0]; n = ways; }
    }

    if (!chosen) { // no single job is big enough: split the largest in 3, then look again
      chosen = list.sort(function (a, b) { return b.amount - a.amount; })[0];
      n = maxSplit;
    }
    splitUnit(chosen, n, false);
    actions.push('Split ' + chosen.lines[0].label + ' over ' + n + ' months' +
      (chosen.lines.length > 1 ? ' (shipping split too)' : ''));
  }
  var after = total(working);
  return {
    lines: working, queued: queued, before: before, after: after, actions: actions, forcedActions: forcedActions,
    status: after > cap ? 'STILL OVER — notify Jess'
      : 'Within budget after splitting $' + round2(before - after).toFixed(2) + ' into later months (was $' +
        round2(before - budget).toFixed(2) + ' over budget) — tell Jess'
  };
}

function shallowCopy(o) { var c = {}; for (var k in o) c[k] = o[k]; return c; }
function replaceLine(arr, oldL, newL) { var i = arr.indexOf(oldL); if (i >= 0) arr[i] = newL; }

/**
 * Reads an art request form (Google Doc) from its table cells, in document order.
 * cells: [{ text, grey }] where grey = the cell has the grey "quantity box" shading.
 * Hours come from "DESIGN: 1.0", "DEVELOPMENT: 1.0" (and CONQUEST / FLASH/DEV if filled).
 * Each quantity sits in the grey box just before its label (e.g. [1] EB Conquest).
 */
var REQUEST_LABELS = {
  'wm': 'wm', 'newwb': 'newWb', 'revisedwb': 'revisedWb', 'resizedwb': 'resizedWb', 'wp': 'wp',
  'ebconquest': 'ebConquest', 'ebcrm': 'ebCrm', 'animate/wbv': 'animate',
  'print': 'print', 'pop': 'pop', 'ooh': 'ooh', 'logo/branding': 'logo'
};
// TV/Radio request forms: DISTRIBUTION table, quantity in the cell right after the label.
var DIST_LABELS = { 'tv/amplifi/dropbox': 'tv', 'radioupload': 'radio', 'youtube': 'youtube' };
function parseRequestCells(cells) {
  var out = { hours: { design: 0, conquest: 0, development: 0, flash: 0 }, qty: {}, dist: {}, totalHours: 0, found: false };
  var num = function (t) { var m = /^\s*(\d+(?:\.\d+)?)\s*$/.exec(String(t || '')); return m ? Number(m[1]) : null; };
  for (var i = 0; i < cells.length; i++) {
    var text = String(cells[i].text || '');
    var h = /^\s*(DESIGN|CONQUEST|DEVELOPMENT|FLASH\s*\/\s*DEV)\s*:\s*(\d+(?:\.\d+)?)?/i.exec(text);
    if (h) {
      out.found = true;
      var key = /^design/i.test(h[1]) ? 'design' : /^conq/i.test(h[1]) ? 'conquest' : /^dev/i.test(h[1]) ? 'development' : 'flash';
      if (h[2]) out.hours[key] += Number(h[2]);
      continue;
    }
    if (/^\s*BILLING NOTES/i.test(text)) {
      if (cells[i + 1]) out.billingNote = String(cells[i + 1].text || '').trim();
      continue;
    }
    var jm = /^([A-Z]{2,6})\s+(\d{4})-(\d{2}|XX)-\d{2}\b/.exec(text.trim());
    if (jm && cells[i + 1] && String(cells[i + 1].text).trim().length < 30) {
      var typ = String(cells[i + 1].text).trim();
      out.types = out.types || {};
      out.types[jm[2]] = typ;
      out.spots = out.spots || [];
      out.spots.push({ prefix: jm[1], job: jm[2], len: jm[3], label: text.trim().split('\n')[0], type: typ });
      continue;
    }
    var norm = text.replace(/\s+/g, '').toLowerCase();
    var dl = DIST_LABELS[norm];
    if (dl) {
      out.found = true;
      var dq = cells[i + 1] ? num(cells[i + 1].text) : null;
      if (dq != null) out.dist[dl] = (out.dist[dl] || 0) + dq;
      continue;
    }
    var label = REQUEST_LABELS[norm];
    if (!label) continue;
    out.found = true;
    var prev = cells[i - 1], next = cells[i + 1];
    var q = null;
    if (prev && (prev.grey || num(prev.text) != null)) q = num(prev.text);
    else if (next && next.grey) q = num(next.text);
    if (q) out.qty[label] = (out.qty[label] || 0) + q;
  }
  var hs = out.hours;
  out.totalHours = hs.design + hs.conquest + hs.development + hs.flash;
  return out;
}

if (typeof module !== 'undefined') {
  module.exports = {
    monthKey: monthKey, addMonths: addMonths, tabNameFor: tabNameFor, monthKeyFromTabName: monthKeyFromTabName,
    splitAmount: splitAmount, parseJobName: parseJobName, parseSpotSubtask: parseSpotSubtask,
    priceTvSpot: priceTvSpot, priceRadioSpot: priceRadioSpot, resolvePayer: resolvePayer, splitOverride: splitOverride, rateLineCheck: rateLineCheck, isShootLine: isShootLine, sectionFromJob: sectionFromJob,
    shareCounts: shareCounts, roundHours: roundHours, wbDiscountHours: wbDiscountHours,
    jobKeysInText: jobKeysInText, parseInstallment: parseInstallment, withInstallment: withInstallment,
    fitBudget: fitBudget, tvKindFromText: tvKindFromText, translationScripts: translationScripts, parseRequestCells: parseRequestCells
  };
}
