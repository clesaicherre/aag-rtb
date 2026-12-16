/**
 * Agency Real Time Dashboard — pure logic (no Google services used here).
 * Works with Logic.gs from the AAG Real Time Billing folder (job-name parsing and spot pricing).
 * Kept separate so it can be tested outside Sheets.
 */

/**
 * Builds the client registry from the "Dash Clients" and "Dash Shared Codes" tab rows (header row removed).
 *  clients: [code, name, group, budget, asanaProject, freeEbPerMonth, active]
 *  shared:  [code, clients, note]
 */
function dashRegistry(clientRows, sharedRows) {
  var reg = { clients: {}, order: [], shared: {}, byProject: {} };
  (clientRows || []).forEach(function (r) {
    var code = String(r[0] || '').trim().toUpperCase();
    if (!code || /^n/i.test(String(r[6] == null ? '' : r[6]).trim())) return;
    var budget = r[3] === '' || r[3] == null ? null : Number(String(r[3]).replace(/[$,]/g, ''));
    reg.clients[code] = {
      code: code, name: String(r[1] || code).trim(), group: String(r[2] || '').trim() || code,
      budget: budget === null || isNaN(budget) ? null : budget,
      project: String(r[4] || '').trim(), freeEb: Number(r[5]) || 0
    };
    reg.order.push(code);
  });
  (sharedRows || []).forEach(function (r) {
    var code = String(r[0] || '').trim().toUpperCase();
    var list = dashCodes(r[1]).filter(function (c) { return reg.clients[c]; });
    if (code && list.length) reg.shared[code] = list;
  });
  return reg;
}

function dashCodes(text) {
  return String(text || '').split(/[,;\/]/).map(function (c) { return c.trim().toUpperCase(); }).filter(String);
}

/** True when a job prefix belongs to a client on the dashboard (its own code or a shared code). */
function dashIsOurs(prefix, reg) {
  var p = String(prefix || '').toUpperCase();
  return !!(reg.clients[p] || reg.shared[p]);
}

/**
 * Who pays for an Asana task.
 *  prefix          job code at the start of the name (WORLD, FHT, HAAS…)
 *  taskProjects    gids of every Asana project the task is in
 *  reg.byProject   client project gid -> client code (filled in once Asana is read)
 * A client's own code -> that client. A shared code (FHT, HAAS) -> the clients whose Asana
 * client project holds the task, else every client listed for that shared code.
 * Returns {kind:'client'|'shared'|'none', shares:[codes], flag, source}
 */
function dashResolvePayer(prefix, taskProjects, reg) {
  var p = String(prefix || '').toUpperCase();
  var inProjects = [];
  (taskProjects || []).forEach(function (gid) {
    var c = reg.byProject[String(gid)];
    if (c && inProjects.indexOf(c) < 0) inProjects.push(c);
  });
  inProjects.sort(function (a, b) { return reg.order.indexOf(a) - reg.order.indexOf(b); });
  if (reg.clients[p]) {
    var out = { kind: 'client', shares: [p], source: 'code' };
    if (inProjects.length && inProjects.indexOf(p) < 0) {
      out.flag = 'Named ' + p + ' but sits in the ' + inProjects.join(', ') + ' Asana project — confirm who pays';
    }
    return out;
  }
  var list = reg.shared[p];
  if (!list) return { kind: 'none', shares: [] };
  var fromProjects = inProjects.filter(function (c) { return list.indexOf(c) >= 0; });
  if (fromProjects.length === 1) return { kind: 'client', shares: fromProjects, source: 'projects' };
  if (fromProjects.length > 1) return { kind: 'shared', shares: fromProjects, source: 'projects' };
  return { kind: list.length > 1 ? 'shared' : 'client', shares: list.slice(), source: 'default' };
}

/**
 * Rates for one client: the Default column of the "Dash Rates" tab, with any value in that
 * client's own column used instead. rows: [key, default, <one column per client code>…, notes]
 */
function dashRatesFor(header, rows, client) {
  var col = -1;
  for (var i = 2; i < header.length; i++) if (String(header[i]).trim().toUpperCase() === client) col = i;
  var rates = {};
  rows.forEach(function (r) {
    var k = String(r[0] || '').trim();
    if (!k) return;
    var v = col >= 0 && r[col] !== '' && r[col] != null ? r[col] : r[1];
    if (v !== '' && v != null && !isNaN(Number(v))) rates[k] = Number(v);
  });
  return rates;
}

/**
 * Totals per client from priced lines.
 * line: {client, section, job, amount (null = needs a price), flag, status, shared}
 * Returns {byClient: {code: {...}}, total: {...}}
 */
function dashSummarize(lines, reg) {
  var blank = function () {
    return { TV: 0, Radio: 0, 'Digital/Art': 0, total: 0, shared: 0, jobs: {}, flags: 0, unpriced: 0, billedInAsana: 0 };
  };
  var by = {};
  reg.order.forEach(function (c) { by[c] = blank(); });
  lines.forEach(function (l) {
    var s = by[l.client];
    if (!s) return;
    var amt = typeof l.amount === 'number' ? l.amount : 0;
    s[l.section] = round2((s[l.section] || 0) + amt);
    s.total = round2(s.total + amt);
    if (l.shared) s.shared = round2(s.shared + amt);
    if (l.job) s.jobs[l.job] = 1;
    if (l.amount == null) s.unpriced++;
    if (l.amount == null || l.flag) s.flags++;
    if (/^billed$/i.test(String(l.status || '').trim())) s.billedInAsana = round2(s.billedInAsana + amt);
  });
  var total = blank();
  Object.keys(by).forEach(function (c) {
    var s = by[c], cl = reg.clients[c];
    s.jobCount = Object.keys(s.jobs).length;
    s.budget = cl.budget;
    s.left = cl.budget == null ? null : round2(cl.budget - s.total);
    s.pct = cl.budget ? s.total / cl.budget : null;
    s.status = dashStatus(s.total, cl.budget, s.flags);
    ['TV', 'Radio', 'Digital/Art', 'total', 'shared', 'flags', 'unpriced', 'billedInAsana', 'jobCount'].forEach(function (k) {
      total[k] = round2((total[k] || 0) + (s[k] || 0));
    });
    if (cl.budget != null) total.budget = round2((total.budget || 0) + cl.budget);
  });
  return { byClient: by, total: total };
}

function dashStatus(total, budget, flags) {
  var tail = flags ? ' — ' + flags + ' line' + (flags > 1 ? 's' : '') + ' to check' : '';
  if (budget == null) return 'No budget set' + tail;
  if (total > budget) return 'OVER by $' + round2(total - budget).toFixed(2) + tail;
  if (budget > 0 && total >= budget * 0.9) return 'Near budget (' + Math.round(total / budget * 100) + '%)' + tail;
  return 'On track' + tail;
}

/** Client i's share (0-based) of an amount split n ways; the last share absorbs rounding. null stays null. */
function dashShare(amount, n, i) {
  if (amount == null) return null;
  return splitAmount(amount, n)[i];
}

if (typeof module !== 'undefined') {
  module.exports = {
    dashRegistry: dashRegistry, dashCodes: dashCodes, dashIsOurs: dashIsOurs, dashResolvePayer: dashResolvePayer,
    dashRatesFor: dashRatesFor, dashSummarize: dashSummarize, dashStatus: dashStatus, dashShare: dashShare
  };
}
