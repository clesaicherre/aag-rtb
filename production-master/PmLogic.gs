/**
 * Production Master sync — pure logic (no Google services used here).
 * Reading ISCI codes and Asana task names, finding subtasks, and pulling the
 * talent out of a script. Kept separate so it can be tested outside Sheets.
 */

var PM_DOT = '●'; // ● — the mark used in the WRITTEN / APPROVED columns

/** 'TRA 1001-10-27 - Total Toyota Sale' -> {prefix:'TRA', job:'1001', len:'10', yy:'27'} (null if no ISCI). */
function pmParseIsci(text) {
  var m = /\b([A-Z]{2,6})\s*(\d{4})-(\d{2})-(\d{2})\b/.exec(String(text || '').toUpperCase());
  return m ? { prefix: m[1], job: m[2], len: m[3], yy: m[4] } : null;
}

function pmKey(prefix, job) { return String(prefix).toUpperCase() + ' ' + String(job); }

/**
 * Job numbers an Asana request covers, from its name:
 *   'COUN 1012-1013 - Drive for Less …'  -> COUN 1012, COUN 1013 (no year)
 *   'TCC 1030-30-27 - Service - General' -> TCC 1030, year 27
 *   'FHN 3823-3825 | Make A Deal Radio'  -> FHN 3823, 3824, 3825
 * Returns [{prefix, job, yy|null}].
 */
function pmJobsInTaskName(name) {
  var m = /^\s*([A-Z]{2,6})\s+(\d{4})(?:-(\d{4}))?(?:-(\d{2})-(\d{2}))?/.exec(String(name || '').toUpperCase());
  if (!m) return [];
  var from = Number(m[2]), to = m[3] ? Number(m[3]) : from, out = [];
  if (to < from || to - from > 30) to = from; // not a sane range; take the first number only
  for (var n = from; n <= to; n++) out.push({ prefix: m[1], job: String(n), yy: m[5] || null });
  return out;
}

/** First subtask whose name matches the regex (null if none). */
function pmFindSubtask(subtasks, re) {
  for (var i = 0; i < (subtasks || []).length; i++) if (re.test(String(subtasks[i].name || '').trim())) return subtasks[i];
  return null;
}

function pmIsDone(st) { return !!(st && st.completed); }

// Radio's last step: 'Upload to FTP', 'Upload to Amplifi', or 'Upload to Dropbox & send to Jess' (On Hold messages).
var PM_UPLOAD_RE = /upload\s+to\s+(ftp|amplifi|dropbox)/i;

/**
 * Completion time for the COMPLETE column, or null if not done yet.
 *   TV:    the 'Edit - <ISCI>' subtask for this spot (or the only Edit subtask).
 *   Radio: 'Upload to FTP', 'Upload to Amplifi' or 'Upload to Dropbox …', whichever was checked off first.
 */
function pmCompletedAt(kind, subtasks, isci) {
  subtasks = subtasks || [];
  if (kind === 'TV') {
    var edits = subtasks.filter(function (s) { return /^edit\b/i.test(String(s.name || '').trim()); });
    var key = isci ? pmKey(isci.prefix, isci.job) : null;
    var mine = key ? edits.filter(function (s) {
      var p = pmParseIsci(s.name) || (pmJobsInTaskName(String(s.name).replace(/^edit\s*[-:]?\s*/i, ''))[0]);
      return p && pmKey(p.prefix, p.job) === key;
    }) : [];
    var pick = mine.length ? mine[0] : (edits.length === 1 ? edits[0] : null);
    return pick && pick.completed && pick.completed_at ? pick.completed_at : null;
  }
  var ups = subtasks.filter(function (s) {
    return PM_UPLOAD_RE.test(String(s.name || '')) && s.completed && s.completed_at;
  }).map(function (s) { return s.completed_at; }).sort();
  return ups.length ? ups[0] : null;
}

/**
 * Planned date while the step is open: the due date of the spot's Edit subtask (TV) or of the
 * earliest-due open Upload subtask (radio). 'YYYY-MM-DD', or null.
 */
function pmPlannedOn(kind, subtasks, isci) {
  subtasks = subtasks || [];
  if (kind === 'TV') {
    var edits = subtasks.filter(function (s) { return /^edit\b/i.test(String(s.name || '').trim()); });
    var key = isci ? pmKey(isci.prefix, isci.job) : null;
    var mine = key ? edits.filter(function (s) {
      var p = pmParseIsci(s.name) || (pmJobsInTaskName(String(s.name).replace(/^edit\s*[-:]?\s*/i, ''))[0]);
      return p && pmKey(p.prefix, p.job) === key;
    }) : [];
    var pick = mine.length ? mine[0] : (edits.length === 1 ? edits[0] : null);
    return pick && !pick.completed && pick.due_on ? pick.due_on : null;
  }
  var dues = subtasks.filter(function (s) {
    return PM_UPLOAD_RE.test(String(s.name || '')) && !s.completed && s.due_on;
  }).map(function (s) { return s.due_on; }).sort();
  return dues.length ? dues[0] : null;
}

/**
 * A per-spot subtask whose name doesn't say which spot it is for ('Send Links - Preview').
 * Requests list each spot's subtasks under that spot's heading ('TCH 1032-05-27 - …:', then
 * 'Edit - TCH 1032-05-27 …'), so it belongs to the last spot named above it.
 * Returns {sub, exact} (exact = found under this spot's heading), or null.
 */
function pmSpotSubtask(subtasks, isci, re) {
  var key = isci ? pmKey(isci.prefix, isci.job) : null, cur = null, all = [];
  (subtasks || []).forEach(function (s) {
    var nm = String(s.name || '').trim();
    var p = pmParseIsci(nm.toUpperCase());
    if (p) cur = pmKey(p.prefix, p.job);
    if (re.test(nm)) all.push({ sub: s, key: cur });
  });
  for (var i = 0; i < all.length; i++) if (key && all[i].key === key) return { sub: all[i].sub, exact: true };
  return all.length === 1 ? { sub: all[0].sub, exact: false } : null;
}

/** Radio SHIPPED?: true once every Upload subtask (FTP, Amplifi, Dropbox) is checked off. */
function pmRadioShipped(subtasks) {
  var ups = (subtasks || []).filter(function (s) { return PM_UPLOAD_RE.test(String(s.name || '')); });
  return ups.length > 0 && ups.every(function (s) { return !!s.completed; });
}

/** Why COMPLETE can't be filled yet, in words for the Sync Report tab. */
function pmCompleteWhy(kind, subtasks, isci) {
  subtasks = subtasks || [];
  if (kind === 'TV') {
    var edits = subtasks.filter(function (s) { return /^edit\b/i.test(String(s.name || '').trim()); });
    if (!edits.length) return 'no "Edit - ' + (isci ? pmKey(isci.prefix, isci.job) : '') + '…" subtask on the request';
    var key = isci ? pmKey(isci.prefix, isci.job) : null;
    var mine = edits.filter(function (s) { var p = pmParseIsci(s.name); return p && key && pmKey(p.prefix, p.job) === key; });
    if (!mine.length && edits.length > 1) return 'no Edit subtask names ' + key + ' (there are ' + edits.length + ' Edit subtasks)';
    return '"' + String((mine[0] || edits[0]).name).replace(/\s*\[.*?\]\s*/g, ' ').trim() + '" not checked off yet';
  }
  var ups = subtasks.filter(function (s) { return PM_UPLOAD_RE.test(String(s.name || '')); });
  if (!ups.length) return 'no "Upload to FTP", "Upload to Amplifi" or "Upload to Dropbox" subtask on the request';
  return '"' + ups.map(function (s) { return String(s.name).trim(); }).join('" / "') + '" not checked off yet';
}

/**
 * Talent from a script's lines. TV scripts say 'TALENT: BEN AND RANDI';
 * radio scripts say 'ANNCR: JOHN'. Returns '' if there is none (or it's TBD).
 */
function pmTalentFromLines(lines) {
  var re = /^\s*(?:TALENT|ANNCR|ANNOUNCER|VOICE\s*OVER|VOICEOVER|VO|V\/O)\s*:\s*(.+)$/i;
  for (var i = 0; i < (lines || []).length; i++) {
    var line = String(lines[i] || '').replace(/[*_]/g, '');
    var m = re.exec(line);
    if (!m) continue;
    var t = pmNormalizeTalent(m[1]);
    if (t) return t;
  }
  return '';
}

/** 'BEN AND RANDI' -> 'Ben & Randi' (the way the Production Master writes it). */
function pmNormalizeTalent(raw) {
  var s = String(raw || '').replace(/[*_]/g, ' ');
  // A table row read as one line can run into the next label ('BEN AND RANDI  MUSIC: TBD').
  s = s.replace(/\s*\b(MUSIC|WRITER|LENGTH|DATE|THEME|CLIENT|MEDIUM|SPOT\s*#?|ISCI|SFX|PRODUCER)\s*:.*$/i, '');
  s = s.replace(/\s+/g, ' ').trim().replace(/[.,;:]+$/, '');
  if (!s || /^(tbd|tba|tbc|\?+|-+)$/i.test(s)) return '';
  if (/^n\/?a$/i.test(s)) return 'N/A';
  s = s.replace(/\s+(?:and|\+)\s+/gi, ' & ');
  // Names in title case ('BEN' -> 'Ben'); two-letter initials stay in capitals ('EE', 'NR').
  s = s.replace(/\bn\/a\b/gi, 'NA\u0001');
  return s.split(/(\s+|&|\/|\(|\)|-)/).map(function (w) {
    if (/^[A-Za-z]{2}$/.test(w) && w === w.toUpperCase() && !/^(NO|OF|ON|IN|OR|TO|AT|BY|IS|AN)$/.test(w)) return w;
    if (w.indexOf('\u0001') >= 0) return w.replace('NA\u0001', 'N/A');
    return w.toLowerCase().replace(/^([a-z])/, function (c) { return c.toUpperCase(); });
  }).join('');
}

/**
 * Orders a task's attached Google Docs so the one most likely to hold this spot's
 * script comes first: a doc named with the spot's job number (English before the
 * 'SSP_' Spanish copy), then the request doc(s).
 * docs: [{id, name}]
 */
function pmRankScriptDocs(docs, isci) {
  var key = isci ? pmKey(isci.prefix, isci.job) : '';
  function score(d) {
    var n = String(d.name || '').toUpperCase().replace(/\s+/g, ' ');
    var mine = key && n.indexOf(key) >= 0;
    var spanish = /^SSP[_\s-]/.test(n);
    return (mine ? 0 : 10) + (spanish ? 1 : 0);
  }
  return (docs || []).map(function (d, i) { return { d: d, s: score(d), i: i }; })
    .sort(function (a, b) { return a.s - b.s || a.i - b.i; }).map(function (x) { return x.d; });
}

/**
 * Picks the Asana request for a sheet row among the tasks indexed under its job number.
 * Prefers a task whose name carries the same 2-digit year, then one in that year's
 * project (or next year's, where carried jobs land), then the newest.
 * candidates: [{gid, created_at, yy|null, projectYear}]
 */
function pmPickTask(candidates, isci) {
  if (!candidates || !candidates.length) return null;
  var year = 2000 + Number(isci.yy);
  var ok = candidates.filter(function (c) {
    if (c.yy) return c.yy === isci.yy;
    return c.projectYear === year || c.projectYear === year + 1;
  });
  if (!ok.length) return null;
  ok.sort(function (a, b) {
    var ay = a.yy ? 0 : (a.projectYear === year ? 1 : 2), by = b.yy ? 0 : (b.projectYear === year ? 1 : 2);
    return ay - by || String(b.created_at).localeCompare(String(a.created_at));
  });
  return ok[0];
}

/**
 * Does this request really belong to the row's year? A job number is reused every year
 * (TCH 1031-05-26 and TCH 1031-05-27 are different spots), and request names often leave the
 * year off. names = subtask and attachment names, which carry full ISCIs.
 * Returns true (an ISCI for this job has the row's year), false (only other years), or
 * null (no ISCI for this job found). trusted = the request names the year, or sits in the
 * row's own year project; an untrusted request (next year's project) needs a true.
 */
function pmYearMatches(names, isci, trusted) {
  var seen = false, hit = false;
  (names || []).forEach(function (nm) {
    var re = /(?:^|[^A-Z])([A-Z]{2,6})\s*(\d{4})-(\d{2})-(\d{2})(?!\d)/g, m;
    while ((m = re.exec(String(nm || '').toUpperCase()))) {
      if (m[1] !== isci.prefix || m[2] !== isci.job) continue;
      seen = true;
      if (m[4] === isci.yy) hit = true;
    }
  });
  if (hit) return true;
  if (seen) return false;
  return trusted ? null : false;
}

/** True if the request names the row's year or is in that year's project. */
function pmTaskTrusted(task, isci) {
  return !!task.yy || task.projectYear === 2000 + Number(isci.yy);
}

/** Finds the header row (the one with COMPLETE) and the columns this sync fills. 0-based. */
function pmFindColumns(values) {
  for (var r = 0; r < Math.min(values.length, 8); r++) {
    var row = values[r].map(function (v) { return String(v || '').trim().toUpperCase(); });
    var complete = row.indexOf('COMPLETE');
    if (complete < 0) continue;
    var cols = { headerRow: r, complete: complete, written: row.indexOf('WRITTEN'),
      approved: row.indexOf('APPROVED'), talent: row.indexOf('TALENT'), isci: -1, preview: -1, shipped: row.indexOf('SHIPPED?'),
      sent: row.indexOf('SENT'), received: row.indexOf('RECEIVED') };
    for (var pc = 0; pc < row.length; pc++) if (/^PREVIEW\s*LINKS?$/.test(row[pc])) { cols.preview = pc; break; }
    for (var c = 0; c < row.length; c++) if (/ISCI/.test(row[c])) { cols.isci = c; break; }
    if (cols.isci < 0) { // header cell can be an IMPORTRANGE error; use the column that holds ISCIs
      var best = -1, bestHits = 0;
      for (var cc = 0; cc < Math.min(3, values[0].length); cc++) {
        var hits = 0;
        for (var rr = r + 1; rr < Math.min(values.length, r + 200); rr++) if (pmParseIsci(values[rr][cc])) hits++;
        if (hits > bestHits) { best = cc; bestHits = hits; }
      }
      cols.isci = best;
    }
    return cols;
  }
  return null;
}

/**
 * Two-way columns (Preview Links, SHIPPED?, SENT, RECEIVED): which side follows which.
 *   rows:    the sheet cells tied to one Asana step, [{on: cell has ●, last: true / false / null}]
 *            where last = the value the sheet and Asana last agreed on (null = never seen).
 *   asanaOn: that Asana step is checked off.
 * Whichever side moved away from the last agreed value wins. With no memory, a check wins
 * (nothing is ever unchecked unless both sides were seen checked before).
 * Returns 'same' | 'asanaOn' | 'asanaOff' | 'sheetOn' | 'sheetOff' | 'wait' (some spots marked, not all).
 */
function pmTwoWay(rows, asanaOn) {
  if (!rows || !rows.length) return 'same';
  var on = rows.filter(function (r) { return r.on; });
  if (asanaOn) {
    if (rows.some(function (r) { return r.last === true && !r.on; })) return 'asanaOff'; // cleared on the sheet
    return on.length === rows.length ? 'same' : 'sheetOn';
  }
  if (on.some(function (r) { return r.last === true; })) return 'sheetOff'; // unchecked in Asana
  if (on.length === rows.length) return 'asanaOn';
  return on.length ? 'wait' : 'same';
}

if (typeof module !== 'undefined') module.exports = {
  pmTwoWay: pmTwoWay,
  pmParseIsci: pmParseIsci, pmJobsInTaskName: pmJobsInTaskName, pmCompletedAt: pmCompletedAt, pmPlannedOn: pmPlannedOn,
  pmTalentFromLines: pmTalentFromLines, pmCompleteWhy: pmCompleteWhy, pmNormalizeTalent: pmNormalizeTalent, pmRankScriptDocs: pmRankScriptDocs,
  pmPickTask: pmPickTask, pmRadioShipped: pmRadioShipped, pmSpotSubtask: pmSpotSubtask, pmYearMatches: pmYearMatches, pmTaskTrusted: pmTaskTrusted, pmFindColumns: pmFindColumns, pmFindSubtask: pmFindSubtask, PM_DOT: PM_DOT
};
