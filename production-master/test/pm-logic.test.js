// Run: node production-master/test/pm-logic.test.js
// Cases are taken from real Asana requests, scripts and Production Master rows (Dec 2026).
const fs = require('fs'), path = require('path'), vm = require('vm'), assert = require('assert');
const ctx = { module: { exports: {} } };
vm.runInNewContext(fs.readFileSync(path.join(__dirname, '..', 'PmLogic.gs'), 'utf8'), ctx);
const L = ctx.module.exports;
let n = 0;
function eq(a, b, msg) { assert.deepStrictEqual(JSON.parse(JSON.stringify(a)), b, msg); n++; }

// ISCI on sheet rows
eq(L.pmParseIsci('TRA 1001-10-27 - Total Toyota Sale  - WRAL'), { prefix: 'TRA', job: '1001', len: '10', yy: '27' });
eq(L.pmParseIsci('WORLD 3004-30-26 - Q1/Q2 Branding  - Hispanic').prefix, 'WORLD');
eq(L.pmParseIsci('Production Master | Video'), null);

// Asana request names
eq(L.pmJobsInTaskName('COUN 1012-1013 - Drive for Less Trade for More/Hybrid MPG TV').map(j => j.job), ['1012', '1013']);
eq(L.pmJobsInTaskName('TCC 1030-30-27 - Service - General TV'), [{ prefix: 'TCC', job: '1030', yy: '27' }]);
eq(L.pmJobsInTaskName('FHN 3823-3825 | Make A Deal Radio').map(j => j.job), ['3823', '3824', '3825']);
eq(L.pmJobsInTaskName('TCH 1031-1033 - 2027 Snipe/Squeezeback - Jan TV').length, 3);
eq(L.pmJobsInTaskName('Pre-Production:'), []);

// Subtasks of COUN 1012-1013 (TV)
const tvSubs = [
  { name: 'Copywriting', completed: true, completed_at: '2026-12-11T15:00:00Z' },
  { name: 'Script Approval', completed: false },
  { name: 'Edit - COUN 1012-30-27 - Drive for Less Trade for More', completed: true, completed_at: '2026-12-16T03:30:00Z' },
  { name: 'Edit - COUN 1013-30-27 - Hybrid MPG (Rev of COUN 2287)', completed: false }
];
eq(L.pmFindSubtask(tvSubs, /^copywriting\b/i).completed, true);
eq(L.pmFindSubtask([{ name: 'Script approval ' }], /^script\s*approval\b/i).name, 'Script approval ');
eq(L.pmCompletedAt('TV', tvSubs, L.pmParseIsci('COUN 1012-30-27 - x')), '2026-12-16T03:30:00Z');
eq(L.pmCompletedAt('TV', tvSubs, L.pmParseIsci('COUN 1013-30-27 - x')), null);
eq(L.pmCompletedAt('TV', [{ name: 'Edit', completed: true, completed_at: 'X' }], L.pmParseIsci('TCC 1030-30-27')), 'X');

// Radio: Upload to FTP / Amplifi, first one checked off
eq(L.pmCompletedAt('RADIO', [{ name: 'Upload to FTP', completed: true, completed_at: '2026-12-03T20:00:00Z' }], null), '2026-12-03T20:00:00Z');
eq(L.pmCompletedAt('RADIO', [
  { name: 'Upload to Amplifi', completed: true, completed_at: '2026-12-05T10:00:00Z' },
  { name: 'Upload to FTP', completed: true, completed_at: '2026-12-04T10:00:00Z' }], null), '2026-12-04T10:00:00Z');
eq(L.pmCompletedAt('RADIO', [{ name: 'Upload to FTP', completed: false }], null), null);

// Talent from scripts
eq(L.pmTalentFromLines(['CLIENT: FRED HAAS TOYOTA COUNTRY', '**TALENT: BEN AND RANDI**', 'MUSIC: TBD']), 'Ben & Randi'); // TV table cell
eq(L.pmTalentFromLines(['SPOT#: RBF 3817-30-26', 'ANNCR: JOHN', 'MUSIC: TBD']), 'John');            // radio
eq(L.pmTalentFromLines(['ANNCR: BEN AND RANDI']), 'Ben & Randi');
eq(L.pmTalentFromLines(['TALENT: BEN AND RANDI  MUSIC: TBD']), 'Ben & Randi');                   // row read as one line
eq(L.pmTalentFromLines(['ANNCR: TBD', 'RANDI: DRIVE FOR LESS…']), '');                          // dialogue isn't talent
eq(L.pmTalentFromLines(['TALENT: N/A']), 'N/A');
eq(L.pmTalentFromLines(['**TALENT: EE**', '**MUSIC: TBD**']), 'EE');                              // LST 1029: initials stay
eq(L.pmNormalizeTalent('BEN AND RANDI'), 'Ben & Randi');
eq(L.pmNormalizeTalent('MARY-KATE'), 'Mary-Kate');

// Why COMPLETE is still blank (Sync Report)
const lst = [{ name: 'Edit - LST 1029-30-27 - Evergreen - Hispanic [AEA: do not assign to anyone]', completed: false }];
eq(L.pmCompleteWhy('TV', lst, L.pmParseIsci('LST 1029-30-27')), '"Edit - LST 1029-30-27 - Evergreen - Hispanic" not checked off yet');
eq(L.pmCompletedAt('TV', lst, L.pmParseIsci('LST 1029-30-27')), null);
eq(L.pmCompleteWhy('TV', [{ name: 'Copywriting' }], L.pmParseIsci('PEDEN 1002-30-27')), 'no "Edit - PEDEN 1002…" subtask on the request');
eq(L.pmCompleteWhy('RADIO', [{ name: 'Upload to FTP', completed: false }], null), '"Upload to FTP" not checked off yet');

// Script doc choice: this spot's doc first, English before SSP_ copy, request doc last
const docs = [
  { id: 'req', name: 'WORLD 12.10.26 Q1 / Q2 Branding Radio 2027 revisions' },
  { id: 'h', name: 'WORLD 3839-30-27 - Q1 Q2 Branding - Hispanic' },
  { id: 'e', name: 'WORLD 3838-30-27 - Q1 Q2 Branding' },
  { id: 'ssp', name: 'SSP_WORLD 3839-30-26 - Q1 Q2 Branding - Hispanic' }];
eq(L.pmRankScriptDocs(docs, L.pmParseIsci('WORLD 3839-30-27')).map(d => d.id), ['h', 'ssp', 'req', 'e']);
eq(L.pmRankScriptDocs(docs, L.pmParseIsci('WORLD 3838-30-27'))[0].id, 'e');

// Matching a row to a request when job numbers repeat across years
const cands = [
  { gid: 'old', created_at: '2025-03-01', yy: null, projectYear: 2025 },
  { gid: 'carried', created_at: '2026-11-02', yy: '26', projectYear: 2027 }];
eq(L.pmPickTask(cands, L.pmParseIsci('TCH 2469-15-26')).gid, 'carried');
eq(L.pmPickTask([{ gid: 'a', created_at: '2026-12-11', yy: null, projectYear: 2027 }], L.pmParseIsci('COUN 1012-30-27')).gid, 'a');
eq(L.pmPickTask([{ gid: 'a', created_at: '2026-12-11', yy: null, projectYear: 2027 }], L.pmParseIsci('COUN 1012-30-25')), null);

// A request in next year's project must prove it is for this row's year (TCH 1031 is reused every year)
const tch27 = { gid: 't', yy: null, projectYear: 2027 };
const tchSubs = ['Copywriting', 'Script Approval', 'Edit - TCH 1031-05-27 - 2027 Squeezeback', 'Edit - TCH 1032-05-27'];
const tch26row = L.pmParseIsci('TCH 1031-05-26 - WCSC CBS Billboard'), tch27row = L.pmParseIsci('TCH 1031-05-27');
eq(L.pmTaskTrusted(tch27, tch26row), false);
eq(L.pmYearMatches(tchSubs, tch26row, L.pmTaskTrusted(tch27, tch26row)), false); // 2026 row: not this request
eq(L.pmYearMatches(tchSubs, tch27row, L.pmTaskTrusted(tch27, tch27row)), true);  // 2027 row: fine
eq(L.pmYearMatches(['Copywriting', 'Upload to FTP'], L.pmParseIsci('TCC 3002-30-27'), true), null); // radio, own year: ok
eq(L.pmYearMatches(['Copywriting', 'Upload to FTP'], L.pmParseIsci('TCC 3002-30-26'), false), false); // radio, next year's project: unproven
eq(L.pmYearMatches(['SSP_TCC 3002-30-26 - Service.docx'], L.pmParseIsci('TCC 3002-30-26'), false), true); // script doc proves it
eq(L.pmYearMatches(['Edit - COUN 1012-30-25'], L.pmParseIsci('COUN 1012-30-27'), true), false); // own year project, but ISCIs say another year

// COMPLETE shows the Edit's due date until it is checked off
const tchEdits = [{ name: 'Edit - TCH 1031-05-27 - 2027 Squeezeback (Vis Rev of TCH 1776)', completed: false, due_on: '2026-12-18' },
  { name: 'Edit - TCH 1032-05-27 - 2026 Snipe', completed: true, completed_at: '2026-12-15T20:00:00Z', due_on: '2026-12-15' }];
eq(L.pmPlannedOn('TV', tchEdits, L.pmParseIsci('TCH 1031-05-27')), '2026-12-18');
eq(L.pmPlannedOn('TV', tchEdits, L.pmParseIsci('TCH 1032-05-27')), null); // done: the real date is used
eq(L.pmPlannedOn('RADIO', [{ name: 'Upload to FTP', completed: false, due_on: '2027-01-04' }, { name: 'Upload to Amplifi', completed: false, due_on: '2027-01-02' }], null), '2027-01-02');
eq(L.pmPlannedOn('TV', [{ name: 'Edit - TCH 1031-05-27', completed: false }], L.pmParseIsci('TCH 1031-05-27')), null); // no due date

// 'Send Links - Preview' belongs to the spot whose heading is above it (real TCH 1031-1033 request)
const tchAll = ['Pre-Production:', 'Copywriting', 'Script Approval',
  'TCH 1031-05-27 - 2027 Squeezeback (Vis Rev of TCH 1776):', 'Edit - TCH 1031-05-27 - 2027 Squeezeback (Vis Rev of TCH 1776)',
  'Spot Approval - TCH 1031-05-27 - 2027 Squeezeback (Vis Rev of TCH 1776)', 'Send Links - Preview', 'Spot Approval - Cliente', 'Send Links - Broadcast',
  'TCH 1032-05-27 - 2026 Snipe (Vis Rev of TCH 1777):', 'Edit - TCH 1032-05-27 - 2026 Snipe (Vis Rev of TCH 1777)', 'Send Links - Preview',
  'TCH 1033-05-27 - WCSC Snipe - 2026 (Vis Rev of TCH 1778):', 'Edit - TCH 1033-05-27 - WCSC Snipe - 2026 (Vis Rev of TCH 1778)', 'Send Links - Preview']
  .map((name, i) => ({ gid: 'g' + i, name }));
const PREV = /^send\s+links\s*-\s*preview\b/i;
eq(L.pmSpotSubtask(tchAll, L.pmParseIsci('TCH 1031-05-27'), PREV), { sub: tchAll[6], exact: true });
eq(L.pmSpotSubtask(tchAll, L.pmParseIsci('TCH 1032-05-27'), PREV).sub.gid, 'g11');
eq(L.pmSpotSubtask(tchAll, L.pmParseIsci('TCH 1033-05-27'), PREV).sub.gid, 'g14');
eq(L.pmSpotSubtask(tchAll, L.pmParseIsci('TCH 1034-05-27'), PREV), null); // not on this request
const lst24 = [{ name: 'Edit - LST 1024-15-27 - Evergreen [AEA: do not assign to anyone]' }, { name: 'Send Links - Preview' }, { name: 'Send Links - Broadcast [Assign to Cory]' }];
eq(L.pmSpotSubtask(lst24, L.pmParseIsci('LST 1024-15-27'), PREV).exact, true);
// TV SHIPPED?: the spot's own 'Send Links - Broadcast'
const BC = /^send\s+links\s*-\s*broadcast\b/i;
eq(L.pmSpotSubtask(tchAll, L.pmParseIsci('TCH 1031-05-27'), BC).sub.gid, 'g8');
eq(L.pmSpotSubtask(lst24, L.pmParseIsci('LST 1024-15-27'), BC).sub.name, 'Send Links - Broadcast [Assign to Cory]');

// On Hold messages end with 'Upload to Dropbox & send to Jess' (real SAS 3001-00-27 request)
const sas = [{ name: 'Pre-Production:' }, { name: 'Copywriting', completed: true }, { name: 'Script approval ', completed: true },
  { name: 'AEA approves Spot', completed: false },
  { name: 'Upload to Dropbox & send to Jess', completed: true, completed_at: '2026-12-16T19:51:32.450Z' }];
eq(L.pmCompletedAt('RADIO', sas, L.pmParseIsci('SAS 3001-00-27')), '2026-12-16T19:51:32.450Z');
eq(L.pmFindSubtask(sas, /^script\s*approval\b/i).completed, true);
// SENT / RECEIVED: radio and TV name the steps a little differently
const SENT = /^send\s+script\s+to\b.*\btalent\b/i, RECV = /^receive\s+audio\b/i;
eq(L.pmFindSubtask([{ name: 'Send script to talent' }], SENT).name, 'Send script to talent');
eq(L.pmFindSubtask([{ name: 'Send script to audio talent' }], SENT).name, 'Send script to audio talent');
eq(L.pmFindSubtask([{ name: 'Receive audio from talent' }], RECV).name, 'Receive audio from talent');
eq(L.pmFindSubtask([{ name: 'Receive audio track from talent' }], RECV).name, 'Receive audio track from talent');

eq(L.pmRadioShipped(sas), true);
eq(L.pmRadioShipped([{ name: 'Upload to FTP', completed: true }, { name: 'Upload to Amplifi ', completed: false }]), false);
eq(L.pmRadioShipped([{ name: 'Copywriting', completed: true }]), false);

// Talent written as in the scripts
eq(L.pmTalentFromLines(['TALENT: N/A, NO AUDIO', 'TV REV/TAG:']), 'N/A, No Audio');
eq(L.pmNormalizeTalent('JOHN/MARY'), 'John/Mary');

// Column layout of the real tabs (header row 3)
const video = [['Production Master | Video'], ['', '', '', 'DATE', 'SCRIPT'],
  ['Editor', 'ISCI + Title', '', 'COMPLETE', 'WRITTEN', 'APPROVED', 'SENT', 'TALENT', 'RECEIVED']];
eq(L.pmFindColumns(video), { headerRow: 2, complete: 3, written: 4, approved: 5, talent: 7, isci: 1, preview: -1, shipped: -1, sent: 6, received: 8 });
video[2].push('Sent For\nApproval', 'Preview\nLinks', 'SHIPPED?');
eq(L.pmFindColumns(video).preview, 10);
const audio = [['Production Master | AUDIO'], ['', '', 'DATE'],
  ['#ERROR!', '', 'COMPLETE', 'WRITTEN', 'APPROVED', 'SENT', 'TALENT', 'PRODUCER'],
  ['WORLD 3002-30-26 - Q1/Q2 Branding', 30, '', '●']];
eq(L.pmFindColumns(audio), { headerRow: 2, complete: 2, written: 3, approved: 4, talent: 6, isci: 0, preview: -1, shipped: -1, sent: 5, received: -1 });
audio[2].push('RECEIVED', 'SHIPPED?', 'NOTES');
eq(L.pmFindColumns(audio).shipped, 9);

// Two-way columns: whichever side moved since they last agreed wins; with no memory a check wins.
const T = L.pmTwoWay, R = (on, last) => ({ on, last });
eq(T([R(true, null)], false), 'asanaOn');      // first sight: ● on sheet, step open -> check off in Asana
eq(T([R(false, null)], true), 'sheetOn');      // first sight: step done -> ● on sheet
eq(T([R(true, null)], true), 'same');
eq(T([R(false, true)], true), 'asanaOff');     // ● cleared on the sheet -> uncheck in Asana
eq(T([R(true, true)], false), 'sheetOff');     // unchecked in Asana -> clear ●
eq(T([R(false, false)], true), 'sheetOn');     // checked in Asana -> ●
eq(T([R(true, false)], false), 'asanaOn');     // ● typed -> check off
eq(T([R(false, null)], false), 'same');
eq(T([R(true, null), R(false, null)], false), 'wait');   // request-level: only some spots marked
eq(T([R(true, null), R(true, false)], false), 'asanaOn'); // every spot marked
eq(T([R(true, true), R(false, true)], true), 'asanaOff'); // one spot cleared -> uncheck (others then cleared)
eq(T([R(true, true), R(true, true)], false), 'sheetOff');
eq(T([], true), 'same');

console.log('ok - ' + n + ' checks passed');
