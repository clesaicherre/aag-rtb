/**
 * TMG PO Tracking: entry form and weekly reminders.
 *
 * Status, What's missing and Days open are formulas on the year tabs (columns S:U).
 * This script only reads them. Dropdown choices come from the PO Lists tab and
 * reminder options from the PO Settings tab.
 */

var PO_COL = { PO: 1, DATE: 2, ISSUED_BY: 3, VENDOR: 4, CLIENT: 5, MONTH: 6, DESC: 7, COST: 8, CLIENT_QUOTE: 9,
  MATERIALS: 10, BILLED: 11, CHECK_NO: 12, CARD: 13, OTHER: 14, WAITING: 18, STATUS: 19, MISSING: 20, DAYS: 21 };
var PO_LAST_COL = 21;
var PO_MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October',
  'November', 'December'];
var PO_TRIGGER = 'sendWeeklyPoReminders';

function onOpen() {
  SpreadsheetApp.getUi().createMenu('PO Tracking')
    .addItem('New PO…', 'menuNewPo')
    .addSeparator()
    .addItem('Preview reminders', 'menuPreviewReminders')
    .addItem('Email me a test copy', 'menuTestReminders')
    .addItem('Start weekly schedule…', 'menuStartReminders')
    .addItem('Stop weekly schedule', 'menuStopReminders')
    .addToUi();
}

// ---------------------------------------------------------------- Year tabs

function poSheet_(year) {
  var sh = SpreadsheetApp.getActive().getSheetByName(String(year));
  if (!sh) throw new Error('There is no ' + year + ' tab. Create it before entering POs for ' + year + '.');
  var head = sh.getRange(1, 1, 1, PO_LAST_COL).getDisplayValues()[0];
  if (head[PO_COL.VENDOR - 1] !== 'Vendor' || head[PO_COL.STATUS - 1] !== 'Status') {
    throw new Error('The columns on the ' + year + ' tab have moved. Vendor should be column D and Status column S.');
  }
  return sh;
}

/** Year tabs that have the status columns, e.g. ['2026', '2027']. */
function poYears_() {
  return SpreadsheetApp.getActive().getSheets().filter(function (sh) {
    return /^\d{4}$/.test(sh.getName()) && sh.getMaxColumns() >= PO_LAST_COL &&
      sh.getRange(1, PO_COL.STATUS).getDisplayValue() === 'Status';
  }).map(function (sh) { return sh.getName(); }).sort();
}

function poRowUsed_(r) {
  return [2, 3, 4, 5, 6, 7, 8, 9, 12, 13, 14].some(function (c) { return String(r[c - 1]).trim() !== ''; });
}

// ---------------------------------------------------------------- Lists and settings

function poColumnList_(rows, c) {
  return rows.map(function (r) { return String(r[c]).trim(); }).filter(String);
}

function poEmployees_() {
  return SpreadsheetApp.getActive().getSheetByName('QB Employees').getDataRange().getDisplayValues().slice(3)
    .filter(function (r) { return r[0].indexOf('@') > 0 && r[5] === 'Active' && r[6] !== 'QB Functionality'; })
    .map(function (r) { return { email: r[0].trim().toLowerCase(), first: r[1].trim(), name: r[3].trim() }; });
}

function poSettings_() {
  var ss = SpreadsheetApp.getActive(), s = {};
  ss.getSheetByName('PO Settings').getDataRange().getValues().slice(1).forEach(function (r) {
    s[String(r[0]).trim()] = r[1];
  });
  var hour = Number(s['Reminder hour']), overdue = Number(s['Overdue after (days)']);
  return {
    on: String(s['Reminders on']).trim() === 'Yes',
    managers: String(s['Manager email'] || '').split(',').map(function (x) { return x.trim(); }).filter(String),
    day: String(s['Reminder day'] || 'Monday').trim().toUpperCase(),
    hour: hour >= 0 && hour <= 23 && s['Reminder hour'] !== '' ? hour : 8,
    overdue: overdue > 0 ? overdue : 30,
    from: s['Only POs issued on or after'] instanceof Date ? s['Only POs issued on or after'] : null
  };
}

// ---------------------------------------------------------------- Entry form

function menuNewPo() {
  var html = HtmlService.createHtmlOutputFromFile('PoForm').setWidth(640).setHeight(700);
  SpreadsheetApp.getUi().showModalDialog(html, 'New PO');
}

function getPoFormData() {
  var ss = SpreadsheetApp.getActive(), tz = ss.getSpreadsheetTimeZone(), now = new Date();
  var rows = ss.getSheetByName('PO Lists').getDataRange().getDisplayValues().slice(1);
  return {
    vendors: rows.filter(function (r) { return r[0].trim(); })
      .map(function (r) { return { name: r[0].trim(), materials: r[1].trim() === 'Yes' }; }),
    clients: poColumnList_(rows, 2),
    cards: poColumnList_(rows, 3),
    months: poMonthOptions_(poYears_(), Number(Utilities.formatDate(now, tz, 'yyyy')),
      Number(Utilities.formatDate(now, tz, 'M'))),
    employees: poEmployees_().map(function (e) { return { email: e.email, name: e.name }; }),
    me: Session.getActiveUser().getEmail().toLowerCase(),
    today: Utilities.formatDate(now, tz, 'yyyy-MM-dd')
  };
}

/** Bill months from two back to twelve ahead, then full-year options, for years that have a tab. */
function poMonthOptions_(years, year, month) {
  var out = [];
  for (var i = -2; i <= 12; i++) {
    var n = year * 12 + (month - 1) + i, y = Math.floor(n / 12), m = PO_MONTHS[n % 12];
    out.push({ value: y + '|' + m, label: m + ' ' + y, year: y, current: i === 0 });
  }
  [year, year + 1].forEach(function (y) {
    out.push({ value: y + '|Jan - Dec', label: 'All year, Jan - Dec ' + y, year: y, current: false });
  });
  return out.filter(function (o) { return years.indexOf(String(o.year)) >= 0; });
}

/** Turns a submitted form into one record per PO. Throws a readable message if something is missing. */
function poRecords_(f) {
  var need = [], waiting = f.waiting || '';
  var text = function (v) { return String(v == null ? '' : v).trim(); };
  var money = function (v, label) {
    var t = text(v).replace(/[$,\s]/g, '');
    if (t === '') return '';
    if (!/^(\d+(\.\d{0,2})?|\.\d{1,2})$/.test(t)) throw new Error(label + ' should be a dollar amount, like 125.50.');
    return Number(t);
  };
  if (['', 'Quote', 'Actuals'].indexOf(waiting) < 0) throw new Error('Unknown "waiting on" choice.');
  var clients = (f.clients || []).map(text).filter(String)
    .filter(function (c, i, all) { return all.indexOf(c) === i; });
  var cost = waiting === 'Quote' ? '' : money(f.cost, 'Vendor cost');
  var quote = waiting === 'Quote' ? '' : money(f.clientQuote, 'Client quote');
  var month = /^(\d{4})\|(.+)$/.exec(text(f.month));
  if (!/^\d{4}-\d{2}-\d{2}$/.test(text(f.date))) need.push('date');
  if (!text(f.issuedBy)) need.push('purchaser');
  if (!text(f.vendor)) need.push('vendor');
  if (!clients.length) need.push('client');
  if (!month) need.push('bill month');
  if (!text(f.description)) need.push('description');
  if (f.materials !== true && f.materials !== false) need.push('dealership materials (Yes or No)');
  if (!waiting) {
    if (cost === '') need.push('vendor cost');
    if (f.materials === true && quote === '') need.push('client quote');
    if (!text(f.card)) need.push('card or payment');
  }
  if (need.length) throw new Error('Still needed: ' + need.join(', ') + '.');

  var each = clients.length > 1 && f.multi === 'each';
  var names = each ? clients : [clients.join(', ')];
  var split = each && f.amounts === 'split';
  var costs = split ? poSplit_(cost, names.length) : null, quotes = split ? poSplit_(quote, names.length) : null;
  return names.map(function (client, i) {
    return { year: month[1], date: text(f.date), issuedBy: text(f.issuedBy), vendor: text(f.vendor), client: client,
      month: month[2], description: text(f.description), cost: split ? costs[i] : cost,
      clientQuote: split ? quotes[i] : quote, materials: f.materials, checkNo: text(f.checkNo), card: text(f.card),
      other: text(f.other), waiting: waiting };
  });
}

/** Splits a total into n amounts that add back up to it, to the cent. Blank stays blank. */
function poSplit_(total, n) {
  var out = [], cents = total === '' ? 0 : Math.round(total * 100), base = Math.floor(cents / n), extra = cents - base * n;
  for (var i = 0; i < n; i++) out.push(total === '' ? '' : (base + (i < extra ? 1 : 0)) / 100);
  return out;
}

/** Stops typed text from being read as a formula. */
function poText_(v) { return /^[=+\-@]/.test(v) ? "'" + v : v; }

/** Called by the form. Fills the next empty numbered rows and returns their PO numbers. */
function createPos(form) {
  var recs = poRecords_(form), ss = SpreadsheetApp.getActive(), n = recs.length;
  var lock = LockService.getDocumentLock();
  if (!lock.tryLock(20000)) throw new Error('Someone else is entering a PO. Try again in a moment.');
  try {
    var sh = poSheet_(recs[0].year);
    var rows = sh.getRange(2, 1, sh.getMaxRows() - 1, PO_LAST_COL).getDisplayValues();
    var next = 0;
    rows.forEach(function (r, i) { if (poRowUsed_(r)) next = i + 1; });
    var target = rows.slice(next, next + n);
    if (target.length < n || !target.every(function (r) { return /^\d+-\d{2}$/.test(r[0]); })) {
      throw new Error('The ' + recs[0].year + ' tab has run out of numbered rows. Copy the PO # formulas further down.');
    }
    var first = next + 2, tz = ss.getSpreadsheetTimeZone();
    var date = Utilities.parseDate(recs[0].date, tz, 'yyyy-MM-dd');
    sh.getRange(first, PO_COL.DATE, n, 9).setValues(recs.map(function (r) {
      return [date, r.issuedBy, poText_(r.vendor), poText_(r.client), r.month, poText_(r.description), r.cost,
        r.clientQuote, r.materials];
    }));
    sh.getRange(first, PO_COL.CHECK_NO, n, 3).setValues(recs.map(function (r) {
      return [poText_(r.checkNo), r.card, poText_(r.other)];
    }));
    sh.getRange(first, PO_COL.WAITING, n, 1).setValues(recs.map(function (r) { return [r.waiting]; }));
    SpreadsheetApp.flush();
    return target.map(function (r, i) { return { po: r[0], client: recs[i].client }; });
  } finally {
    lock.releaseLock();
  }
}

// ---------------------------------------------------------------- Reminders

/** Every open PO on the year tabs, oldest first. */
function openPos_(from) {
  var ss = SpreadsheetApp.getActive(), tz = ss.getSpreadsheetTimeZone(), out = [];
  poYears_().forEach(function (year) {
    var sh = poSheet_(year), range = sh.getRange(2, 1, sh.getMaxRows() - 1, PO_LAST_COL);
    var vals = range.getValues(), shown = range.getDisplayValues();
    var link = ss.getUrl().replace(/[#?].*$/, '') + '#gid=' + sh.getSheetId() + '&range=A';
    vals.forEach(function (v, i) {
      var d = shown[i], status = d[PO_COL.STATUS - 1], date = v[PO_COL.DATE - 1];
      if (!status || status === 'Complete') return;
      var dated = date instanceof Date;
      if (from && dated && date < from) return;
      out.push({ po: d[0], email: d[PO_COL.ISSUED_BY - 1].trim().toLowerCase(), vendor: d[PO_COL.VENDOR - 1],
        client: d[PO_COL.CLIENT - 1], description: d[PO_COL.DESC - 1], status: status, missing: d[PO_COL.MISSING - 1],
        date: dated ? Utilities.formatDate(date, tz, 'M/d/yyyy') : d[PO_COL.DATE - 1],
        days: dated ? Number(v[PO_COL.DAYS - 1]) : null, url: link + (i + 2) });
    });
  });
  return out.sort(function (a, b) { return (b.days === null ? 1e9 : b.days) - (a.days === null ? 1e9 : a.days); });
}

/** Works out who gets what. Nothing is sent here. */
function buildReminders_(pos, employees, cfg) {
  var byEmail = {}, mails = [], unknown = [];
  employees.forEach(function (e) { byEmail[e.email] = { person: e, pos: [] }; });
  pos.forEach(function (p) { if (byEmail[p.email]) byEmail[p.email].pos.push(p); else unknown.push(p); });
  Object.keys(byEmail).forEach(function (k) {
    var b = byEmail[k], n = b.pos.length;
    if (!n) return;
    mails.push({ to: k, subject: 'Your open POs: ' + n,
      html: '<p>Hi ' + poEsc_(b.person.first) + ',</p><p>' + (n === 1 ? 'This PO still needs' : 'These ' + n +
        ' POs still need') + ' information. Select a PO number to open its row. If you are waiting on the vendor, ' +
        'choose Quote or Actuals in the "Waiting on" column.</p>' + poTable_(b.pos, false) });
  });
  var overdue = pos.filter(function (p) { return unknown.indexOf(p) < 0 && (p.days === null || p.days > cfg.overdue); });
  if (overdue.length || unknown.length) {
    var html = '';
    if (overdue.length) html += '<p><b>Open more than ' + cfg.overdue + ' days: ' + overdue.length + '</b></p>' +
      poTable_(overdue, true);
    if (unknown.length) html += '<p><b>Purchaser is not an active employee, so no one was reminded: ' + unknown.length +
      '</b></p>' + poTable_(unknown, true);
    mails.push({ to: cfg.managers.join(','), manager: true,
      subject: 'POs that need follow-up: ' + (overdue.length + unknown.length), html: html });
  }
  return mails;
}

function poTable_(pos, showPurchaser) {
  var cell = 'padding:6px 8px;border:1px solid #ccc;text-align:left;vertical-align:top;';
  var head = ['PO', 'Issued'].concat(showPurchaser ? ['Purchaser'] : [])
    .concat(['Vendor', 'Client', 'Description', 'Status', 'Missing', 'Days open']);
  return '<table style="border-collapse:collapse;font-family:Arial,sans-serif;font-size:13px"><tr>' +
    head.map(function (h) { return '<th style="' + cell + 'background:#eee">' + h + '</th>'; }).join('') + '</tr>' +
    pos.map(function (p) {
      var c = ['<a href="' + poEsc_(p.url) + '">' + poEsc_(p.po) + '</a>', poEsc_(p.date)]
        .concat(showPurchaser ? [poEsc_(p.email)] : [])
        .concat([p.vendor, p.client, p.description, p.status, p.missing, p.days === null ? '' : p.days].map(poEsc_));
      return '<tr>' + c.map(function (x) { return '<td style="' + cell + '">' + x + '</td>'; }).join('') + '</tr>';
    }).join('') + '</table>';
}

function poEsc_(v) {
  return String(v).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

function currentReminders_() {
  var cfg = poSettings_();
  return buildReminders_(openPos_(cfg.from), poEmployees_(), cfg);
}

function poDigest_(mails) {
  if (!mails.length) return '<p>No open POs, so nothing would be sent.</p>';
  return '<p>' + mails.length + ' emails would go out. None have been sent.</p>' + mails.map(function (m) {
    return '<hr><p><b>To:</b> ' + poEsc_(m.to || '(no manager email on PO Settings)') + '<br><b>Subject:</b> ' +
      poEsc_(m.subject) + '</p>' + m.html;
  }).join('');
}

function menuPreviewReminders() {
  var html = HtmlService.createHtmlOutput('<base target="_blank"><div style="font-family:Arial,sans-serif;font-size:13px">' +
    poDigest_(currentReminders_()) + '</div>').setWidth(1000).setHeight(650);
  SpreadsheetApp.getUi().showModalDialog(html, 'Reminder preview');
}

function menuTestReminders() {
  var me = Session.getActiveUser().getEmail();
  MailApp.sendEmail({ to: me, subject: '[TEST] Weekly PO reminders', htmlBody: poDigest_(currentReminders_()) });
  SpreadsheetApp.getUi().alert('One test email with every reminder in it was sent to ' + me + '. No one else was emailed.');
}

function menuStartReminders() {
  var ui = SpreadsheetApp.getUi(), cfg = poSettings_();
  if (!cfg.managers.length) { ui.alert('Fill in "Manager email" on the PO Settings tab first.'); return; }
  if (!ScriptApp.WeekDay[cfg.day]) { ui.alert('"Reminder day" on the PO Settings tab is not a day of the week.'); return; }
  var people = currentReminders_().filter(function (m) { return !m.manager; }).length;
  var ok = ui.alert('Start weekly PO reminders?', 'Every ' + cfg.day.charAt(0) + cfg.day.slice(1).toLowerCase() +
    ', real emails will go to each purchaser with open POs (' + people + ' right now) and to ' +
    cfg.managers.join(', ') + '. They are sent from your account.', ui.ButtonSet.YES_NO);
  if (ok !== ui.Button.YES) return;
  removePoTriggers_();
  ScriptApp.newTrigger(PO_TRIGGER).timeBased().onWeekDay(ScriptApp.WeekDay[cfg.day]).atHour(cfg.hour)
    .inTimezone(SpreadsheetApp.getActive().getSpreadsheetTimeZone()).create();
  setRemindersOn_('Yes');
  ui.alert('Weekly reminders are on.');
}

function menuStopReminders() {
  removePoTriggers_();
  setRemindersOn_('No');
  SpreadsheetApp.getUi().alert('Weekly reminders are off.');
}

function removePoTriggers_() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === PO_TRIGGER) ScriptApp.deleteTrigger(t);
  });
}

function setRemindersOn_(v) {
  var sh = SpreadsheetApp.getActive().getSheetByName('PO Settings');
  sh.getDataRange().getValues().forEach(function (r, i) {
    if (String(r[0]).trim() === 'Reminders on') sh.getRange(i + 1, 2).setValue(v);
  });
}

/** Run by the weekly trigger. */
function sendWeeklyPoReminders() {
  var cfg = poSettings_();
  if (!cfg.on) return;
  var lock = LockService.getDocumentLock();
  lock.waitLock(30000);
  try {
    // If two people both started the schedule, only the first run that day sends.
    var props = PropertiesService.getDocumentProperties();
    var today = Utilities.formatDate(new Date(), SpreadsheetApp.getActive().getSpreadsheetTimeZone(), 'yyyy-MM-dd');
    if (props.getProperty('poRemindersSent') === today) return;
    var mails = currentReminders_();
    props.setProperty('poRemindersSent', today);
    var failed = [];
    mails.forEach(function (m) {
      if (!m.to) { failed.push('manager email is blank on PO Settings'); return; }
      try { MailApp.sendEmail({ to: m.to, subject: m.subject, htmlBody: m.html, name: 'PO Tracking' }); }
      catch (e) { failed.push(m.to + ': ' + e.message); }
    });
    // Failing the run makes Google notify the person who started the schedule.
    if (failed.length) throw new Error('Some reminders were not sent. ' + failed.join('; '));
  } finally {
    lock.releaseLock();
  }
}
