'use strict';
// Focused tests: Private also ignores trees whose Proposed Mitigation Measure / Recommendations has an exact split item "Removed".
// Remarks exactly "Removed" is still excluded in Private. Construction keeps and marks removed trees as before.

const fs = require('fs');
const path = require('path');
const os = require('os');
const vm = require('vm');
const { execFileSync } = require('child_process');
let XLSXLIB = null;
for (const p of ['/tmp/xlsxmod/xlsx.full.min.js', '/workspace/tree-survey-checker/node_modules/xlsx/dist/xlsx.full.min.js', 'xlsx']) {
  try { XLSXLIB = require(p); break; } catch (e) {}
}
if (!XLSXLIB) throw new Error('SheetJS not found');

const HTML = path.join(__dirname, 'index.html');
function extractInlineScript(html) {
  const re = /<script(?:\s[^>]*)?>([\s\S]*?)<\/script>/g;
  let m, last = '';
  while ((m = re.exec(html))) {
    const tag = m[0].slice(0, m[0].indexOf('>'));
    if (/\ssrc\s*=/.test(tag)) continue;
    last = m[1];
  }
  if (!last) throw new Error('No inline script found in index.html');
  return last;
}
function makeEl(id, extras) {
  return Object.assign({
    id, value: '', innerHTML: '', style: {}, files: [],
    classList: { add() {}, remove() {}, contains() { return false; } },
    addEventListener() {}, click() {}, querySelector() { return null; }, querySelectorAll() { return []; }
  }, extras || {});
}
const html = fs.readFileSync(HTML, 'utf8');
const els = {};
const radios = [
  Object.assign(makeEl('deadU'), { name: 'dead', value: 'Unidentified', checked: true }),
  Object.assign(makeEl('modeC'), { name: 'mode', value: 'construction', checked: true }),
  Object.assign(makeEl('modeP'), { name: 'mode', value: 'private', checked: false }),
  Object.assign(makeEl('f1cur'), { name: 'form1a', value: 'current', checked: true }),
  Object.assign(makeEl('f1dead'), { name: 'form1a', value: 'dead', checked: false }),
  Object.assign(makeEl('f1tri'), { name: 'form1a', value: 'triage', checked: false }),
  Object.assign(makeEl('f1rec'), { name: 'form1a', value: 'rec', checked: false })
];
class FR {
  readAsArrayBuffer(file) {
    const buf = file._buf;
    this.result = buf.buffer.slice(buf.byteOffset, buf.byteOffset + buf.byteLength);
    this.onload({ target: { result: this.result } });
  }
}
const document = {
  getElementById(id) { if (!els[id]) els[id] = makeEl(id); return els[id]; },
  querySelectorAll(sel) { const s = String(sel); return radios.filter(r => s.includes('name=' + r.name)); },
  querySelector(sel) { const s = String(sel); return radios.find(r => s.includes('name=' + r.name) && r.checked) || null; },
  addEventListener() {}, createElement() { return makeEl('x'); }
};
const sandbox = {
  document, console, setTimeout, clearTimeout,
  Number, String, Array, Map, Set, Object, Math, JSON,
  parseInt, parseFloat, isNaN, Infinity, Date, RegExp, Error, Uint8Array, TextEncoder,
  Blob: function () {}, FileReader: FR, XLSX: XLSXLIB,
  URL: { createObjectURL() { return ''; }, revokeObjectURL() {} }, alert() {}
};
sandbox.window = sandbox; sandbox.globalThis = sandbox; sandbox.self = sandbox;
vm.createContext(sandbox);
vm.runInContext(extractInlineScript(html) + `
globalThis.__API = {
  run, buildXlsx, withPhotoRemarks, isRemoved, isRemovedTree,
  get last() { return lastReportData; },
  get out() { return document.getElementById('out').innerHTML; },
  get sim() { const e = document.getElementById('similarDefectOut'); return e ? e.innerHTML : ''; }
};
`, sandbox);
const api = sandbox.__API;

let passed = 0;
function assert(cond, msg) { if (!cond) throw new Error(msg); }
function test(name, fn) { fn(); passed++; console.log('ok  ' + name); }

function load(buf, mode) {
  radios.filter(r => r.name === 'mode').forEach(r => { r.checked = r.value === mode; });
  api.run({ _buf: buf, name: 'test.xlsx' });
  return { rep: api.last, out: api.out, sim: api.sim };
}
function warnHtml(out) { const i = out.indexOf('<h1>'); return i >= 0 ? out.slice(0, i) : out; }
function unzipEntry(bytes, innerPath) {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'mitigation-removed-'));
  const file = path.join(dir, 'out.xlsx');
  fs.writeFileSync(file, Buffer.from(bytes));
  const out = execFileSync('python3', ['-c',
    'import sys,zipfile; z=zipfile.ZipFile(sys.argv[1]); sys.stdout.write(z.read(sys.argv[2]).decode("utf-8"))',
    file, innerPath], { encoding: 'utf8' });
  fs.rmSync(dir, { recursive: true, force: true });
  return out;
}
function excelSheets(rep) {
  const bytes = api.buildXlsx(api.withPhotoRemarks(rep));
  const wb = unzipEntry(bytes, 'xl/workbook.xml');
  const names = [];
  const re = /<sheet name="([^"]+)"[^>]*r:id="rId(\d+)"/g;
  let m;
  while ((m = re.exec(wb))) names.push({ name: m[1], path: 'xl/worksheets/sheet' + m[2] + '.xml' });
  const out = {};
  names.forEach(n => { out[n.name] = unzipEntry(bytes, n.path); });
  return out;
}

const checksOf = rep => JSON.stringify({
  speciesRemarkDead: rep.speciesRemarkDead, nameMismatches: rep.nameMismatches, writingChecks: rep.writingChecks,
  officialChecks: rep.officialChecks, protectedChecks: rep.protectedChecks, postureConflicts: rep.postureConflicts,
  similarDefects: rep.similarDefects, originChecks: rep.originChecks, remarkMismatches: rep.remarkMismatches
});
const speciesNos = rep => rep.species.flatMap(x => x.nos);

// Synthetic schedule. Header uses "Proposed  Mitigation Measure" like Richland Gardens.
// Mitigation exactly Removed (remarks NOT Removed): M-001 "Removed"; M-002 "removed."; M-003 "Crown cleaning, Removed";
//   M-004 "Removed、Wilted"; M-011 "Removed" + protected 白蘭; M-012 "Removed" + official-list 龍柏;
//   M-013 "Removed" + remarks "Dead tree" with a live species; M-014 "Removed" + Leaning/Bending; M-015 "Removed" + similar cavity wording.
// Remarks Removed: R-001.
// Must stay counted: K-001 Tree removal; K-002 Removal; K-003 Remove; K-004 Removal of the defective branch;
//   K-005 Remove broken branch; K-006 Remove the rotten materials after wet season; K-007 mitigation "Removed main trunk";
//   K-008 remarks "Removed main trunk"; K-009 mitigation "Tree removed".
const L = (no, sci, chi, remarks, rec) => [no, sci, chi, '300', '8', '6', 'Fair', 'Fair', 'N.A.', 'Zone 1', remarks, rec, 'TPRP'];
const rows = [
  L('K-000', 'Ficus microcarpa', '細葉榕', 'Wilted', 'N.A.'),
  L('K-010', 'Ficus microcarpa', '細葉榕', 'Leaning, Bending', 'N.A.'),
  L('K-011', 'Ficus microcarpa', '細葉榕', 'Cavity on trunk, Cavity on the trunk', 'N.A.'),
  L('K-012', 'Michelia x alba', '白蘭', 'Wilted', 'Crown cleaning'),
  L('K-013', "Juniperus chinensis 'Kaizuca'", '龍柏', 'Wilted', 'N.A.'),
  L('M-001', 'Ficus microcarpa', '細葉榕', 'Wilted', 'Removed'),
  L('M-002', 'Ficus microcarpa', '細葉榕', 'N.A.', 'removed.'),
  L('M-003', 'Cinnamomum camphora', '樟', 'N.A.', 'Crown cleaning, Removed'),
  L('M-004', 'Cinnamomum camphora', '樟', 'N.A.', 'Removed、Wilted'),
  L('M-011', 'Michelia x alba', '白蘭', 'Wilted', 'Removed'),
  L('M-012', "Juniperus chinensis 'Kaizuca'", '龍柏', 'Wilted', 'Removed'),
  L('M-013', 'Ficus microcarpa', '細葉榕', 'Dead tree', 'Removed'),
  L('M-014', 'Ficus microcarpa', '細葉榕', 'Leaning, Bending', 'Removed'),
  L('M-015', 'Ficus microcarpa', '細葉榕', 'Cavity on trunk, Cavity on the trunk', 'Removed'),
  L('R-001', 'Ficus microcarpa', '細葉榕', 'Removed', '-'),
  L('K-001', 'Ficus microcarpa', '細葉榕', 'Wilted', 'Tree removal'),
  L('K-002', 'Ficus microcarpa', '細葉榕', 'Wilted', 'Removal'),
  L('K-003', 'Ficus microcarpa', '細葉榕', 'Wilted', 'Remove'),
  L('K-004', 'Ficus microcarpa', '細葉榕', 'Wilted', 'Removal of the defective branch'),
  L('K-005', 'Ficus microcarpa', '細葉榕', 'Wilted', 'Remove broken branch'),
  L('K-006', 'Ficus microcarpa', '細葉榕', 'Wilted', 'Remove the rotten materials after wet season'),
  L('K-007', 'Ficus microcarpa', '細葉榕', 'Wilted', 'Removed main trunk'),
  L('K-008', 'Ficus microcarpa', '細葉榕', 'Removed main trunk', 'N.A.'),
  L('K-009', 'Ficus microcarpa', '細葉榕', 'Wilted', 'Tree removed')
];
function workbook2(rows) {
  const header = ['Tree No.', 'Scientific Name', 'Chinese Name', 'DBH (mm)', 'Height (m)', 'Crown Spread (m)',
    'Health', 'Structural', 'TRIAGE', 'Zone', 'Remarks', 'Proposed  Mitigation Measure', 'TPRP/NEW'];
  const ws = XLSXLIB.utils.aoa_to_sheet([header, ...rows]);
  const wb = XLSXLIB.utils.book_new();
  XLSXLIB.utils.book_append_sheet(wb, ws, 'Sheet1');
  return Buffer.from(XLSXLIB.write(wb, { type: 'buffer', bookType: 'xlsx' }));
}
const MIT = ['M-001', 'M-002', 'M-003', 'M-004', 'M-011', 'M-012', 'M-013', 'M-014', 'M-015'];
const KEEP = ['K-000', 'K-010', 'K-011', 'K-012', 'K-013', 'K-001', 'K-002', 'K-003', 'K-004', 'K-005', 'K-006', 'K-007', 'K-008', 'K-009'];
const buf = workbook2(rows);
const setChoice = v => radios.filter(r => r.name === 'form1a').forEach(r => { r.checked = r.value === v; });

test('rule: remarks Removed or mitigation split item exactly Removed/removed', () => {
  assert(api.isRemovedTree({ remarks: 'Wilted', rec: 'Removed' }), 'mit Removed');
  assert(api.isRemovedTree({ remarks: 'Wilted', rec: 'removed.' }), 'mit removed.');
  assert(api.isRemovedTree({ remarks: 'Wilted', rec: 'Crown cleaning, Removed' }), 'mit split');
  assert(api.isRemovedTree({ remarks: 'Removed', rec: '-' }), 'remarks Removed');
  ['Tree removal', 'Removal', 'Remove', 'Removal of the defective branch', 'Remove broken branch',
    'Remove the rotten materials after wet season', 'Removed main trunk', 'Tree removed'].forEach(rec =>
    assert(!api.isRemovedTree({ remarks: 'Wilted', rec }), 'keep rec ' + rec));
  assert(!api.isRemovedTree({ remarks: 'Removed main trunk', rec: 'N.A.' }), 'remarks Removed main trunk');
});

const P = {};
['current', 'dead', 'triage', 'rec'].forEach(c => { setChoice(c); P[c] = load(buf, 'private'); });
setChoice('current');
const C = load(buf, 'construction');

test('synthetic: Private total and species counts exclude mitigation Removed and remarks Removed', () => {
  const p = P.current.rep;
  assert(p.total === KEEP.length, 'private total ' + p.total);
  const nos = speciesNos(p);
  MIT.concat(['R-001']).forEach(no => assert(!nos.includes(no), 'species list has ' + no));
  KEEP.forEach(no => assert(nos.includes(no), 'species list missing ' + no));
  assert(p.groupBlocks.reduce((n, g) => n + g.total, 0) === KEEP.length, 'Section 5 group totals');
  assert(/A total of 14 trees/.test(p.section5Intro), 'section 5 intro ' + p.section5Intro);
});

test('synthetic: Private Form 1 A/B for every Part A choice excludes mitigation Removed', () => {
  ['current', 'dead', 'triage', 'rec'].forEach(c => {
    const p = P[c].rep;
    const ab = p.formA.concat(p.formB).map(t => t.no);
    const zone = p.formZones.flatMap(z => z.formA.concat(z.formB)).map(t => t.no);
    assert(p.total === KEEP.length, c + ' total ' + p.total);
    assert(ab.length === KEEP.length, c + ' A+B ' + ab.length);
    MIT.concat(['R-001']).forEach(no => {
      assert(!ab.includes(no), c + ' Form 1 has ' + no);
      assert(!zone.includes(no), c + ' zone Form 1 has ' + no);
    });
    KEEP.forEach(no => assert(ab.includes(no), c + ' Form 1 missing ' + no));
  });
});

test('synthetic: Private Excel sheets exclude mitigation Removed', () => {
  ['current', 'dead', 'triage', 'rec'].forEach(c => {
    const sheets = excelSheets(P[c].rep);
    Object.keys(sheets).forEach(n => MIT.concat(['R-001']).forEach(no =>
      assert(!new RegExp('\\b' + no + '\\b').test(sheets[n]), c + ' Excel ' + n + ' lists ' + no)));
    KEEP.forEach(no => assert(Object.values(sheets).some(x => new RegExp('\\b' + no + '\\b').test(x)), c + ' Excel missing ' + no));
    console.log('   ' + c + ' sheets: ' + Object.keys(sheets).join(' | '));
  });
});

test('synthetic: Private check tables (screen data) exclude mitigation Removed', () => {
  const p = P.current.rep;
  const all = checksOf(p);
  MIT.concat(['R-001']).forEach(no => assert(!all.includes('"' + no + '"'), 'private checks list ' + no + ': ' + all));
  assert(!p.speciesRemarkDead.some(t => t.no === 'M-013'), 'Remarks死樹 lists M-013');
  const bai = p.protectedChecks.find(r => /alba/.test(r.sci));
  if (bai) assert(!bai.nos.includes('M-011') && bai.nos.includes('K-012'), 'protected ' + JSON.stringify(bai));
  const jun = p.officialChecks.find(r => /Kaizuca/.test(r.sci));
  if (jun) assert(!jun.nos.includes('M-012') && jun.nos.includes('K-013'), 'official ' + JSON.stringify(jun));
  const w = warnHtml(P.current.out) + P.current.sim;
  MIT.forEach(no => assert(!new RegExp('\\b' + no + '\\b').test(w), 'screen warning lists ' + no));
  console.log('   private checks: ' + all);
});

test('synthetic: Construction keeps mitigation Removed trees and does not mark them removed', () => {
  const c = C.rep;
  assert(c.mode === 'construction', 'mode');
  assert(c.total === rows.length, 'construction total ' + c.total);
  const nos = speciesNos(c);
  MIT.forEach(no => assert(nos.includes(no), 'construction species missing ' + no));
  const all = checksOf(c);
  ['M-011', 'M-012', 'M-013'].forEach(no => assert(all.includes('"' + no + '"'), 'construction checks missing ' + no));
  const marked = c.species.filter(x => x.removed).map(x => x.sci + ':' + x.removed);
  assert(marked.length === 1 && /:1$/.test(marked[0]), 'only remarks Removed marked: ' + marked.join(','));
  console.log('   construction removed marks: ' + marked.join(',') + '; Remarks死樹: ' + JSON.stringify(c.speciesRemarkDead.map(x => x.no)));
  assert(c.speciesRemarkDead.some(x => x.no === 'M-013'), 'construction Remarks死樹 keeps M-013');
});

const RICH = '/home/box/agent-data/agents/47c7fdb5-d144-4e20-acd7-2dfed4513e96/attachments/b0a4d21587b3d33a0568c3330a7c130267aedf31384b3cb9007929ebcd39aaf6.xlsx';
test('Richland Gardens: no mitigation cell is exactly Removed; Private 221, Construction 248; Tree removal and T114 kept', () => {
  if (!fs.existsSync(RICH)) { console.log('skip richland'); return; }
  const b = fs.readFileSync(RICH);
  const p = load(b, 'private').rep;
  assert(p.total === 221, 'richland private ' + p.total);
  const nos = speciesNos(p);
  ['T036', 'T114', 'T179', 'T001', 'T064'].forEach(no => assert(nos.includes(no), 'richland private missing ' + no));
  ['T002', 'T017', 'T212'].forEach(no => assert(!nos.includes(no), 'richland remarks Removed ' + no));
  const c = load(b, 'construction').rep;
  assert(c.total === 248, 'richland construction ' + c.total);
});

const SHATIN = '/home/box/agent-data/agents/47c7fdb5-d144-4e20-acd7-2dfed4513e96/attachments/f0d684b47a305aab3db37fc7e84f110d44a9a3491a2131e863f68ca6c8b12332.xlsx';
test('Shatin Staff Quarters: Private 232, Construction 237 unchanged', () => {
  if (!fs.existsSync(SHATIN)) { console.log('skip shatin'); return; }
  const b = fs.readFileSync(SHATIN);
  assert(load(b, 'private').rep.total === 232, 'shatin private');
  assert(load(b, 'construction').rep.total === 237, 'shatin construction');
});

console.log('passed ' + passed + ' tests');
