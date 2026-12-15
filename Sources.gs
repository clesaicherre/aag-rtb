/**
 * AAG Real Time Billing — Asana and Toggl data pulls.
 * API tokens live in Script Properties (menu: AAG Billing > Set API tokens),
 * never in the spreadsheet.
 */

var ASANA_BASE = 'https://app.asana.com/api/1.0';
var TOGGL_BASE = 'https://api.track.toggl.com';

function getToken_(key) {
  var v = PropertiesService.getScriptProperties().getProperty(key);
  if (v) v = String(v).replace(/^["'\s]+|["'\s]+$/g, '');
  if (!v) throw new Error('Missing ' + key + '. Use AAG Billing > Set API tokens first.');
  return v;
}

/* ----------------------------- Asana ----------------------------- */

function asanaGet_(path, params) {
  var qs = params ? '?' + Object.keys(params).filter(function (k) { return params[k] != null; })
    .map(function (k) { return encodeURIComponent(k) + '=' + encodeURIComponent(params[k]); }).join('&') : '';
  var res = UrlFetchApp.fetch(ASANA_BASE + path + qs, {
    headers: { Authorization: 'Bearer ' + getToken_('ASANA_TOKEN') },
    muteHttpExceptions: true
  });
  var code = res.getResponseCode();
  if (code === 429) { Utilities.sleep(5000); return asanaGet_(path, params); }
  if (code >= 300) throw new Error('Asana ' + code + ' on ' + path + ': ' + res.getContentText().slice(0, 300));
  return JSON.parse(res.getContentText());
}

/** Finds a project by exact name, e.g. '2027 - TV Projects'. */
function asanaFindProject_(workspace, name) {
  var r = asanaGet_('/workspaces/' + workspace + '/typeahead',
    { resource_type: 'project', query: name, count: 20 });
  var hit = (r.data || []).filter(function (p) { return p.name.trim().toLowerCase() === name.trim().toLowerCase(); })[0];
  return hit ? hit.gid : null;
}

function asanaWorkspace_(cfg) {
  if (cfg.settings.ASANA_WORKSPACE) return String(cfg.settings.ASANA_WORKSPACE);
  var me = asanaGet_('/users/me', { opt_fields: 'workspaces.gid,workspaces.name' });
  return me.data.workspaces[0].gid;
}

/** Option gid for e.g. 'Dec' on the Billing Month field. */
function asanaMonthOption_(fieldGid, monthIdx) {
  var f = asanaGet_('/custom_fields/' + fieldGid, { opt_fields: 'enum_options.name,enum_options.gid' });
  var want = MONTH_NAMES[monthIdx].slice(0, 3).toLowerCase();
  var opt = (f.data.enum_options || []).filter(function (o) { return o.name.trim().toLowerCase() === want; })[0];
  if (!opt) throw new Error('Billing Month field has no "' + want + '" option.');
  return opt.gid;
}

/**
 * Every task in the given projects whose Billing Month = target month.
 * Asana search returns 100 at a time, so page backwards by created_at.
 * Tasks created long before the month are skipped so a 'Dec' task from a
 * prior year can never sneak in.
 */
function asanaTasksForMonth_(cfg, workspace, projectGids, targetKey) {
  var k = parseMonthKey(targetKey);
  var optGid = asanaMonthOption_(cfg.settings.ASANA_BILLING_MONTH_FIELD, k.m - 1);
  var earliest = addMonths(targetKey, -Number(cfg.settings.ASANA_LOOKBACK_MONTHS || 9)) + '-01T00:00:00.000Z';
  var out = [], seen = {}, before = null;
  for (var page = 0; page < 30; page++) {
    var params = {
      'projects.any': projectGids.join(','),
      'is_subtask': 'false',
      'created_at.after': earliest,
      'sort_by': 'created_at', 'sort_ascending': 'false', 'limit': 100,
      'opt_fields': 'name,created_at,projects.gid,custom_fields.gid,custom_fields.name,custom_fields.display_value,custom_fields.number_value'
    };
    params['custom_fields.' + cfg.settings.ASANA_BILLING_MONTH_FIELD + '.value'] = optGid;
    if (before) params['created_at.before'] = before;
    var r = asanaGet_('/workspaces/' + workspace + '/tasks/search', params);
    var batch = r.data || [];
    batch.forEach(function (t) { if (!seen[t.gid]) { seen[t.gid] = 1; out.push(t); } });
    if (batch.length < 100) break;
    before = batch[batch.length - 1].created_at;
  }
  return out;
}

function asanaSubtasks_(taskGid) {
  return (asanaGet_('/tasks/' + taskGid + '/subtasks', { opt_fields: 'name', limit: 100 }).data) || [];
}

/** Looks up an Art task by job number (used for Toggl time on jobs billed in another month). */
function asanaFindJob_(workspace, artProjects, job) {
  var r = asanaGet_('/workspaces/' + workspace + '/tasks/search', {
    'projects.any': artProjects.join(','), 'text': job, 'is_subtask': 'false', 'limit': 10, 'opt_fields': 'name'
  });
  return (r.data || []).filter(function (t) { var p = parseJobName(t.name); return p && p.job === job; })[0] || null;
}

function customValue_(task, gidOrRegex) {
  var f = (task.custom_fields || []).filter(function (c) {
    return typeof gidOrRegex === 'string' ? c.gid === gidOrRegex : gidOrRegex.test(c.name || '');
  })[0];
  if (!f) return null;
  return f.number_value != null ? f.number_value : f.display_value;
}

/** Resolves '{YEAR} - TV Projects' style names for the target year. */
function resolveProjects_(cfg, workspace, targetKey) {
  var year = parseMonthKey(targetKey).y;
  var years = [year];
  // Early in the year, jobs set up in last year's projects can still bill now.
  if (parseMonthKey(targetKey).m <= 2) years.push(year - 1);
  var out = { TV: [], RADIO: [], ART: [] };
  ['TV', 'RADIO', 'ART'].forEach(function (kind) {
    var pattern = cfg.settings['ASANA_' + kind + '_PROJECT_NAME'];
    years.forEach(function (y) {
      var gid = asanaFindProject_(workspace, String(pattern).replace('{YEAR}', y));
      if (gid) out[kind].push(gid);
    });
    if (!out[kind].length) throw new Error('Could not find Asana project "' + String(pattern).replace('{YEAR}', year) + '".');
  });
  return out;
}

/* ----------------------------- Toggl ----------------------------- */

function togglFetch_(method, path, body) {
  var auth = Utilities.base64Encode(getToken_('TOGGL_TOKEN') + ':api_token');
  var opts = { method: method, headers: { Authorization: 'Basic ' + auth }, muteHttpExceptions: true, contentType: 'application/json' };
  if (body) opts.payload = JSON.stringify(body);
  var res = UrlFetchApp.fetch(TOGGL_BASE + path, opts);
  var code = res.getResponseCode();
  if (code === 429) { Utilities.sleep(3000); return togglFetch_(method, path, body); }
  if (code >= 300) throw new Error('Toggl ' + code + ' on ' + path + ': ' + res.getContentText().slice(0, 300));
  return res;
}

// Use the workspace id from RTB Config if this token can see it; otherwise pick one
// from the token's own workspaces (the only one, or the one named like "Moran").
function togglWorkspace_(configured) {
  var list = JSON.parse(togglFetch_('get', '/api/v9/me/workspaces').getContentText()) || [];
  if (!list.length) throw new Error('This Toggl token has no workspaces. Use the API token of a user in the Moran Toggl workspace.');
  var want = String(configured || '').replace(/\D/g, '');
  for (var i = 0; i < list.length; i++) if (String(list[i].id) === want) return list[i].id;
  var pick = list.length === 1 ? list[0] : null;
  if (!pick) for (var j = 0; j < list.length; j++) if (/moran/i.test(list[j].name)) { pick = list[j]; break; }
  if (!pick) throw new Error('Toggl workspace ' + (want || '(blank)') + ' not found for this token. Put one of these ids in TOGGL_WORKSPACE_ID on RTB Config: ' +
    list.map(function (w) { return w.id + ' (' + w.name + ')'; }).join(', '));
  try { setSetting_('TOGGL_WORKSPACE_ID', pick.id); } catch (e) {}
  return pick.id;
}

function togglProjects_(wid) {
  var map = {};
  for (var page = 1; page < 50; page++) {
    var arr = JSON.parse(togglFetch_('get', '/api/v9/workspaces/' + wid + '/projects?active=both&per_page=200&page=' + page).getContentText()) || [];
    arr.forEach(function (p) { map[p.id] = p.name; });
    if (arr.length < 200) break;
  }
  return map;
}

/**
 * Hours per job key ('TRA-7373') logged between start and end (YYYY-MM-DD, inclusive).
 * The job is read from the time entry description first, then the Toggl project name.
 * Returns {byJob:{key:{prefix,job,hours,texts:[]}}, unmatched:[{text,hours}]}
 */
function togglHoursByJob_(cfg, start, end) {
  var wid = togglWorkspace_(cfg.settings.TOGGL_WORKSPACE_ID);
  var projects = togglProjects_(wid);
  var byJob = {}, unmatched = [], all = [], seen = {}, next = null, nextId = null, pages = 0;
  for (var page = 0; page < 200; page++) {
    var body = { start_date: start, end_date: end, page_size: 50, enrich_response: true };
    if (next) body.first_row_number = Number(next);
    if (nextId) body.first_id = Number(nextId);
    var res = togglFetch_('post', '/reports/api/v3/workspace/' + wid + '/search/time_entries', body);
    var rows = JSON.parse(res.getContentText()) || [];
    pages++;
    var fresh = 0;
    rows.forEach(function (row) {
      // Count each time entry once, even if Toggl repeats a page.
      var secs = 0, dates = [];
      (row.time_entries || []).forEach(function (te) {
        if (te.id != null) { if (seen[te.id]) return; seen[te.id] = 1; }
        fresh++;
        secs += te.seconds || 0;
        if (te.start) dates.push(String(te.start).slice(0, 10));
      });
      if (!secs) return;
      var pname = row.project_name || projects[row.project_id] || '';
      var text = (row.description || '') + ' | ' + pname;
      var keys = jobKeysInText(row.description).concat(jobKeysInText(pname));
      var k = keys[0];
      all.push({ date: dates.sort()[0] || '', user: row.username || row.user_id || '', description: row.description || '',
        project: pname, hours: secs / 3600, job: k ? (k.prefix ? k.prefix + ' ' : '') + k.job : '' });
      if (!k) { unmatched.push({ text: text, hours: secs / 3600 }); return; }
      var key = (k.prefix || '?') + '-' + k.job;
      byJob[key] = byJob[key] || { prefix: k.prefix, job: k.job, hours: 0, texts: [] };
      byJob[key].hours += secs / 3600;
      if (byJob[key].texts.indexOf(text) < 0) byJob[key].texts.push(text);
    });
    var hdrs = res.getAllHeaders(), h = {};
    Object.keys(hdrs).forEach(function (x) { h[x.toLowerCase()] = hdrs[x]; });
    next = h['x-next-row-number']; nextId = h['x-next-id'];
    if (!next || !rows.length || !fresh) break;
  }
  return { byJob: byJob, unmatched: unmatched, all: all, pages: pages };
}

/* ---------- Art request forms (Google Docs attached to Asana Art tasks) ---------- */

// Finds the request Google Doc attached to an Asana task and reads its form fields.
// Returns null when the task has no Google Doc attached or it can't be opened.
function readRequestDoc_(taskGid) {
  var att = (asanaGet_('/tasks/' + taskGid + '/attachments', { opt_fields: 'name,resource_subtype,view_url,permanent_url' }).data) || [];
  var docs = [];
  att.forEach(function (a) {
    var m = /\/document\/d\/([\w-]{20,})/.exec(String(a.view_url || ''));
    if (m) docs.push({ id: m[1], name: a.name });
  });
  if (!docs.length) return null;
  var firstError = null;
  // The request form is normally the first Google Doc; scripts may be attached too.
  for (var i = 0; i < docs.length && i < 3; i++) {
    var d = docs[i], cells = [];
    try { DocumentApp.openById(d.id).getBody().getTables().forEach(function (t) { collectCells_(t, cells); }); }
    catch (e) { firstError = firstError || { error: 'Could not open request doc "' + d.name + '"', url: 'https://docs.google.com/document/d/' + d.id }; continue; }
    var res = parseRequestCells(cells);
    if (!res.found) continue;
    res.docId = d.id; res.url = 'https://docs.google.com/document/d/' + d.id; res.name = d.name;
    return res;
  }
  return firstError;
}

function collectCells_(table, cells) {
  for (var r = 0; r < table.getNumRows(); r++) {
    var row = table.getRow(r);
    for (var c = 0; c < row.getNumCells(); c++) {
      var cell = row.getCell(c);
      var bg = String(cell.getBackgroundColor() || '').toLowerCase();
      cells.push({ text: cell.getText(), grey: !!bg && bg !== '#ffffff' && bg !== 'white' });
      // tables nested inside a cell
      for (var k = 0; k < cell.getNumChildren(); k++) {
        var ch = cell.getChild(k);
        if (ch.getType() === DocumentApp.ElementType.TABLE) collectCells_(ch.asTable(), cells);
      }
    }
  }
}
