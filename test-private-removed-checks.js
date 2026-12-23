'use strict';
// Focused tests: Private check tables (screen + Excel) ignore trees whose Remarks are exactly "Removed".
// Construction check tables still include removed trees. "Removed main trunk" etc. stay counted.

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
  run, buildXlsx, withPhotoRemarks, isRemoved,
  get last() { return lastReportData; },
  get out() { return document.getElementById('out').innerHTML; },
  get sim() { const e = document.getElementById('similarDefectOut'); return e ? e.innerHTML : ''; }
};
`, sandbox);
const api = sandbox.__API;

let passed = 0;
function assert(cond, msg) { if (!cond) throw new Error(msg); }
function test(name, fn) { fn(); passed++; console.log('ok  ' + name); }

function workbook(rows) {
  const header = ['Tree No.', 'Scientific Name', 'Chinese Name', 'DBH (mm)', 'Height (m)', 'Crown Spread (m)',
    'Health', 'Structural', 'TRIAGE', 'Zone', 'Remarks', 'Recommendations', 'TPRP/NEW'];
  const ws = XLSXLIB.utils.aoa_to_sheet([header, ...rows]);
  const wb = XLSXLIB.utils.book_new();
  XLSXLIB.utils.book_append_sheet(wb, ws, 'Sheet1');
  return Buffer.from(XLSXLIB.write(wb, { type: 'buffer', bookType: 'xlsx' }));
}
function load(buf, mode) {
  radios.filter(r => r.name === 'mode').forEach(r => { r.checked = r.value === mode; });
  api.run({ _buf: buf, name: 'test.xlsx' });
  return { rep: api.last, out: api.out, sim: api.sim };
}
function warnHtml(out) { const i = out.indexOf('<h1>'); return i >= 0 ? out.slice(0, i) : out; }
function unzipEntry(bytes, innerPath) {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'removed-checks-'));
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
const nosOf = (rows, key) => (rows || []).flatMap(r => r[key] || (r.no ? [r.no] : []));

// Synthetic schedule covering every check table.
// T-901 removed + official-name mismatch species; T-902 removed + protected species; T-903 removed + "Dead tree" remarks;
// T-904 removed + posture conflict; T-905 removed + similar defect wording; T-906/T-907 same sci different chi where T-907 is removed;
// T-908 removed + lowercase scientific writing; X9 removed + only-removed unclassified origin species.
// T-801 "Removed main trunk", T-802 "Main trunk removed", T-803 "One of the main trunks was removed", T-804 "removed in 2026" stay counted.
// T-805 live tree sharing "Wilted" with removed T-904? keep Wilted.
const rows = [
  ['T-001', 'Ficus microcarpa', '細葉榕', '300', '8', '6', 'Fair', 'Fair', 'N.A.', 'Zone 1', 'Wilted', 'N.A.', 'TPRP'],
  ['T-002', 'Ficus microcarpa', '細葉榕', '300', '8', '6', 'Fair', 'Fair', 'N.A.', 'Zone 1', 'Leaning, Bending', 'N.A.', 'TPRP'],
  ['T-003', 'Ficus microcarpa', '細葉榕', '300', '8', '6', 'Fair', 'Fair', 'N.A.', 'Zone 1', 'Cavity on trunk, Cavity on the trunk', 'N.A.', 'TPRP'],
  ['T-901', "Juniperus chinensis 'Kaizuca'", '龍柏', '-', '-', '-', '-', '-', '-', 'Zone 1', 'Removed', 'N.A.', 'TPRP'],
  ['T-902', 'Michelia x alba', '白蘭', '-', '-', '-', '-', '-', '-', 'Zone 1', 'Removed', 'N.A.', 'TPRP'],
  ['T-903', 'Ficus microcarpa', '細葉榕', '-', '-', '-', '-', '-', '-', 'Zone 1', 'Dead tree, Removed', 'N.A.', 'TPRP'],
  ['T-904', 'Ficus microcarpa', '細葉榕', '-', '-', '-', '-', '-', '-', 'Zone 1', 'Removed, Leaning, Bending, Wilted', 'N.A.', 'TPRP'],
  ['T-905', 'Ficus microcarpa', '細葉榕', '-', '-', '-', '-', '-', '-', 'Zone 1', 'Removed, Cavity on trunk, Cavity on the trunk', 'N.A.', 'TPRP'],
  ['T-004', 'Cinnamomum camphora', '樟', '300', '8', '6', 'Fair', 'Fair', 'N.A.', 'Zone 1', 'N.A.', 'N.A.', 'TPRP'],
  ['T-906', 'Cinnamomum camphora', '香樟', '-', '-', '-', '-', '-', '-', 'Zone 1', 'Removed', 'N.A.', 'TPRP'],
  ['T-907', 'ficus microcarpa', '細葉榕', '-', '-', '-', '-', '-', '-', 'Zone 1', 'Removed.', 'N.A.', 'TPRP'],
  ['T-908', 'Bauhinia spp.', '羊蹄甲屬', '-', '-', '-', '-', '-', '-', 'Zone 1', 'Removed', 'N.A.', 'TPRP'],
  ['T-801', 'Ficus microcarpa', '細葉榕', '300', '8', '6', 'Fair', 'Fair', 'N.A.', 'Zone 1', 'Removed main trunk', 'N.A.', 'TPRP'],
  ['T-802', 'Ficus microcarpa', '細葉榕', '300', '8', '6', 'Fair', 'Fair', 'N.A.', 'Zone 1', 'Main trunk removed', 'N.A.', 'TPRP'],
  ['T-803', 'Ficus microcarpa', '細葉榕', '300', '8', '6', 'Fair', 'Fair', 'N.A.', 'Zone 1', 'One of the main trunks was removed', 'N.A.', 'TPRP'],
  ['T-804', 'Ficus microcarpa', '細葉榕', '300', '8', '6', 'Fair', 'Fair', 'N.A.', 'Zone 1', 'removed in 2026', 'N.A.', 'TPRP'],
  ['T-805', 'Michelia x alba', '白蘭', '300', '8', '6', 'Fair', 'Fair', 'N.A.', 'Zone 1', 'Wilted', 'N.A.', 'TPRP'],
  ['T-806', "Juniperus chinensis 'Kaizuca'", '龍柏', '300', '8', '6', 'Fair', 'Fair', 'N.A.', 'Zone 1', 'Wilted', 'N.A.', 'TPRP']
];
const REMOVED = ['T-901', 'T-902', 'T-903', 'T-904', 'T-905', 'T-906', 'T-907', 'T-908'];
const buf = workbook(rows);

test('isRemoved rule unchanged: exact Removed only', () => {
  ['Removed', 'removed', 'Removed.', 'Wilted, Removed', 'Removed、Wilted'].forEach(r => assert(api.isRemoved(r), r));
  ['Removed main trunk', 'Main trunk removed', 'One of the main trunks was removed', 'removed in 2026'].forEach(r => assert(!api.isRemoved(r), r));
});

const P = load(buf, 'private');
const C = load(buf, 'construction');

test('synthetic: Construction checks still include removed trees', () => {
  const c = C.rep;
  const all = checksOf(c);
  REMOVED.forEach(no => assert(all.includes('"' + no + '"'), 'construction check lists ' + no));
  assert(c.remarkMismatches.some(r => /^removed\.?$/i.test(r.item)), 'construction 全部 Remarks lists Removed');
});

test('synthetic: Private checks omit exact Removed trees', () => {
  const p = P.rep;
  const all = checksOf(p);
  REMOVED.forEach(no => assert(!new RegExp('"' + no + '"').test(all), 'private checks must not list ' + no + ': ' + all));
  assert(!p.remarkMismatches.some(r => /^removed\.?$/i.test(r.item)), 'private 全部 Remarks has no Removed row');
  const w = warnHtml(P.out) + P.sim;
  REMOVED.forEach(no => assert(!new RegExp('\\b' + no + '\\b').test(w), 'screen warning lists ' + no));
});

test('synthetic: "Removed main trunk" family and shared remarks of live trees stay counted', () => {
  const items = Object.fromEntries(P.rep.remarkMismatches.map(r => [r.item, r.nos]));
  ['Removed main trunk', 'Main trunk removed', 'One of the main trunks was removed', 'removed in 2026'].forEach(k =>
    assert(items[k] && items[k].length === 1, k + ' kept: ' + JSON.stringify(items[k])));
  assert(items['Wilted'] && items['Wilted'].includes('T-001') && items['Wilted'].includes('T-805') && items['Wilted'].includes('T-806'), 'Wilted of live trees kept');
  assert(!items['Wilted'].includes('T-904'), 'removed T-904 dropped from Wilted');
  const jun = P.rep.officialChecks.find(r => /Kaizuca/.test(r.sci));
  if (jun) assert(jun.nos.join() === 'T-806' && jun.n === 1, 'official Kaizuca only T-806: ' + JSON.stringify(jun));
  const bai = P.rep.protectedChecks.find(r => /alba/.test(r.sci));
  if (bai) assert(bai.nos.join() === 'T-805' && bai.n === 1, 'protected 白蘭 only T-805: ' + JSON.stringify(bai));
});

test('synthetic: Private Excel check sheets match the screen (no removed trees)', () => {
  const sheets = excelSheets(P.rep);
  const checkNames = ['Remarks死樹', '名稱不一致', '寫法核對', '官方清單不符', '保護樹種', 'Bending Leaning', '類似Defect', '未分類品種', 'Remarks用字'];
  let seen = 0;
  checkNames.forEach(n => {
    if (!sheets[n]) return;
    seen++;
    REMOVED.forEach(no => assert(!new RegExp('\\b' + no + '\\b').test(sheets[n]), n + ' lists ' + no));
  });
  assert(seen >= 3, 'some check sheets exist: ' + Object.keys(sheets).join('|'));
  const cs = excelSheets(C.rep);
  const call = checkNames.map(n => cs[n] || '').join('');
  REMOVED.forEach(no => assert(new RegExp('\\b' + no + '\\b').test(call), 'construction Excel checks list ' + no));
});

const SHATIN = '/home/box/agent-data/agents/47c7fdb5-d144-4e20-acd7-2dfed4513e96/attachments/f0d684b47a305aab3db37fc7e84f110d44a9a3491a2131e863f68ca6c8b12332.xlsx';
test('Shatin Staff Quarters: Private checks drop EQ-010/023/045/082/109; Construction keeps them', () => {
  if (!fs.existsSync(SHATIN)) { console.log('skip shatin'); return; }
  const b = fs.readFileSync(SHATIN);
  const removed = ['EQ-010', 'EQ-023', 'EQ-045', 'EQ-082', 'EQ-109'];
  const p = load(b, 'private');
  assert(p.rep.total === 232, 'private total ' + p.rep.total);
  const all = checksOf(p.rep);
  removed.forEach(no => assert(!all.includes('"' + no + '"'), 'private ' + no));
  assert(p.rep.officialChecks.length === 3, 'official ' + p.rep.officialChecks.length);
  assert(p.rep.protectedChecks.length === 3 && !p.rep.protectedChecks.some(r => /alba/.test(r.sci)), 'protected ' + p.rep.protectedChecks.length);
  assert(p.rep.remarkMismatches.length === 52, 'remarks ' + p.rep.remarkMismatches.length);
  ['Main trunk removed', 'One of the main trunks was removed', 'One of the main trunks leader was removed'].forEach(k =>
    assert(p.rep.remarkMismatches.some(r => r.item === k), k));
  const ps = excelSheets(p.rep);
  ['官方清單不符', '保護樹種', 'Remarks用字'].forEach(n => removed.forEach(no => assert(!ps[n].includes(no), 'excel ' + n + ' ' + no)));
  const c = load(b, 'construction');
  assert(c.rep.total === 237, 'construction total ' + c.rep.total);
  const call = checksOf(c.rep);
  removed.forEach(no => assert(call.includes('"' + no + '"'), 'construction ' + no));
  assert(c.rep.officialChecks.length === 4 && c.rep.protectedChecks.length === 4, 'construction checks unchanged');
  assert(/\(Removed\)/.test(c.out), 'construction removed marking');
});

console.log('passed ' + passed + ' tests');
