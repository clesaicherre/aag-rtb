// node agency-dashboard/test/dashlogic.test.js
// Loads Logic.gs and DashLogic.gs the way Apps Script does (one shared global scope).
const fs = require('fs'), vm = require('vm'), path = require('path'), assert = require('assert');
const ctx = { console };
vm.createContext(ctx);
['../../Logic.gs', '../DashLogic.gs'].forEach(f => vm.runInContext(fs.readFileSync(path.join(__dirname, f), 'utf8'), ctx));
const L = ctx;
const eq = (a, b) => assert.deepStrictEqual(JSON.parse(JSON.stringify(a)), JSON.parse(JSON.stringify(b)));

const reg = L.dashRegistry([
  ['WORLD', 'Fred Haas Toyota World', 'Fred Haas', 9000, 'WORLD Project', 0, 'Yes'],
  ['COUN', 'Fred Haas Toyota Country', 'Fred Haas', '', 'COUN Project', 0, 'Yes'],
  ['FHN', 'Fred Haas Nissan', 'Fred Haas', '$3,000', 'FHN Project', 1, 'Yes'],
  ['OLD', 'Old client', 'Other', 100, '', 0, 'No']
], [['FHT', 'WORLD, COUN', ''], ['HAAS', 'WORLD, COUN, FHN', ''], ['XYZ', 'NOPE', '']]);
reg.byProject = { P_WORLD: 'WORLD', P_COUN: 'COUN', P_FHN: 'FHN' };

// registry
eq(reg.order, ['WORLD', 'COUN', 'FHN']);
assert.strictEqual(reg.clients.FHN.budget, 3000);
assert.strictEqual(reg.clients.COUN.budget, null);
assert.ok(!reg.shared.XYZ, 'shared code with no known clients is dropped');
assert.ok(L.dashIsOurs('FHT', reg) && L.dashIsOurs('WORLD', reg) && !L.dashIsOurs('NAS', reg) && !L.dashIsOurs('OLD', reg));

// payer
let p = L.dashResolvePayer('WORLD', ['P_WORLD', 'TV'], reg);
eq([p.kind, p.shares.join(), p.flag], ['client', 'WORLD', undefined]);
p = L.dashResolvePayer('WORLD', ['P_COUN'], reg); // WORLD 7534 sits in COUN Project
assert.ok(/COUN/.test(p.flag) && p.shares[0] === 'WORLD');
p = L.dashResolvePayer('HAAS', ['P_FHN', 'P_COUN', 'P_WORLD'], reg); // order follows Dash Clients
eq([p.kind, p.shares.join()], ['shared', 'WORLD,COUN,FHN']);
p = L.dashResolvePayer('HAAS', ['P_WORLD', 'P_COUN'], reg);
eq(p.shares, ['WORLD', 'COUN']);
p = L.dashResolvePayer('HAAS', ['P_FHN'], reg);
eq([p.kind, p.shares.join()], ['client', 'FHN']);
p = L.dashResolvePayer('FHT', ['ART'], reg); // in no client project -> Dash Shared Codes list
eq([p.kind, p.shares.join(), p.source], ['shared', 'WORLD,COUN', 'default']);
p = L.dashResolvePayer('FHT', ['P_FHN', 'P_WORLD'], reg); // FHN isn't part of FHT
eq(p.shares, ['WORLD']);
assert.strictEqual(L.dashResolvePayer('NAS', ['P_WORLD'], reg).kind, 'none');

// rates: client column wins, blank falls back to Default
const header = ['Rate', 'Default', 'WORLD', 'COUN', 'FHN', 'Notes'];
const rows = [['RATE_ART_HOUR', 80, 95, '', '', ''], ['TV_NEW_30', 1490, '', '', 1400, '']];
eq(L.dashRatesFor(header, rows, 'WORLD'), { RATE_ART_HOUR: 95, TV_NEW_30: 1490 });
eq(L.dashRatesFor(header, rows, 'FHN'), { RATE_ART_HOUR: 80, TV_NEW_30: 1400 });
eq(L.dashRatesFor(header, rows, ''), { RATE_ART_HOUR: 80, TV_NEW_30: 1490 });

// shares
eq([0, 1, 2].map(i => L.dashShare(100, 3, i)), [33.33, 33.33, 33.34]);
assert.strictEqual(L.dashShare(null, 2, 0), null);

// job names seen in the Fred Haas Asana projects
const j = L.parseJobName('FHN 2560-2563 | Nissan Event +TV');
eq([j.prefix, j.job, j.rangeEnd], ['FHN', '2560', '2563']);
assert.strictEqual(L.parseJobName('WORLD 7741-26 WB - Hybrid Connection 2027').artType, 'WB');
assert.strictEqual(L.parseJobName('FHN 2590-15-26 - Service Conquest TV').len, '15');
assert.strictEqual(L.parseJobName('COUN 3789-3790 | Toyotathon Radio').prefix, 'COUN');

// summary
const sum = L.dashSummarize([
  { client: 'WORLD', section: 'TV', job: 'A', amount: 8000 },
  { client: 'WORLD', section: 'Radio', job: 'B', amount: 1500, status: 'Billed' },
  { client: 'WORLD', section: 'TV', job: 'A', amount: null, flag: 'x' },
  { client: 'FHN', section: 'Digital/Art', job: 'C', amount: 2800, shared: true }
], reg);
const w = sum.byClient.WORLD;
eq([w.total, w.TV, w.Radio, w.jobCount, w.flags, w.unpriced, w.billedInAsana, w.left], [9500, 8000, 1500, 2, 1, 1, 1500, -500]);
assert.ok(/^OVER by \$500\.00/.test(w.status));
assert.ok(/^Near budget \(93%\)/.test(sum.byClient.FHN.status));
assert.strictEqual(sum.byClient.COUN.status, 'No budget set');
assert.strictEqual(sum.total.total, 12300);
console.log('dashlogic: all tests passed');
