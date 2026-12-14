'use strict';
// Focused tests for the Private Form 1 Part A choice 'rec' (all trees with a real recommendation).

const fs = require('fs');
const path = require('path');
const os = require('os');
const vm = require('vm');
let XLSXLIB = null;
try { XLSXLIB = require('/tmp/xlsxmod/xlsx.full.min.js'); } catch (e) {}
const { execFileSync } = require('child_process');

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
function setChoice(v) {
  radios.filter(r => r.name === 'form1a').forEach(r => { r.checked = r.value === v; });
}
class FR {
  readAsArrayBuffer(file) {
    const buf = file._buf;
    this.result = buf.buffer.slice(buf.byteOffset, buf.byteOffset + buf.byteLength);
    this.onload({ target: { result: this.result } });
  }
}
const document = {
  getElementById(id) { if (!els[id]) els[id] = makeEl(id); return els[id]; },
  querySelectorAll(sel) {
    const s = String(sel);
    return radios.filter(r => s.includes('name=' + r.name));
  },
  querySelector(sel) {
    const s = String(sel);
    return radios.find(r => s.includes('name=' + r.name) && r.checked) || null;
  },
  addEventListener() {},
  createElement() { return makeEl('x'); }
};
const sandbox = {
  document, console, setTimeout, clearTimeout,
  Number, String, Array, Map, Set, Object, Math, JSON,
  parseInt, parseFloat, isNaN, Infinity, Date, RegExp, Error, Uint8Array, TextEncoder,
  Blob: function () {}, FileReader: FR, XLSX: XLSXLIB || {},
  URL: { createObjectURL() { return ''; }, revokeObjectURL() {} }, alert() {}
};
sandbox.window = sandbox; sandbox.globalThis = sandbox; sandbox.self = sandbox;
vm.createContext(sandbox);
vm.runInContext(extractInlineScript(html) + `
globalThis.__API = {
  isDeadTreeForTriage, selectedForm1AChoice, normalizeForm1AChoice,
  splitFormABOfficial, splitFormABByTreeRemoval, splitFormABDeadOnly,
  splitFormABForScreen, splitFormABForExcel, excelForm1FromActive, hasRealRecommendation, splitFormABRecommendationOnly,
  reportActiveTrees, formARows, formBGroups, formZoneReports,
  buildPrivateXlsx, run, get last() { return lastReportData; }
};
`, sandbox);
const api = sandbox.__API;


let passed = 0;
function assert(cond, msg) { if (!cond) throw new Error(msg); }
function test(name, fn) { fn(); passed++; console.log('ok  ' + name); }
const ids = list => list.map(t => t.no).join(',');
function tree(no, extra) {
  return Object.assign({
    no, sci: 'Ficus microcarpa', chi: '細葉榕', remarks: '', rec: 'N.A.', triage: 'N.A.', zone: '',
    dbh: '200', ht: '4', spread: '3', health: 'Fair', struct: 'Fair', complete: '', status: ''
  }, extra || {});
}
function unzipEntry(bytes, innerPath) {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'form1a-rec-'));
  const file = path.join(dir, 'out.xlsx');
  fs.writeFileSync(file, Buffer.from(bytes));
  const out = execFileSync('python3', ['-c',
    'import sys,zipfile; z=zipfile.ZipFile(sys.argv[1]); sys.stdout.write(z.read(sys.argv[2]).decode("utf-8"))',
    file, innerPath], { encoding: 'utf8' });
  fs.rmSync(dir, { recursive: true, force: true });
  return out;
}
function workbookSheets(xlsx) {
  const wb = unzipEntry(xlsx, 'xl/workbook.xml');
  const names = [];
  const re = /<sheet name="([^"]+)"[^>]*r:id="rId(\d+)"/g;
  let m;
  while ((m = re.exec(wb))) names.push({ name: m[1], path: 'xl/worksheets/sheet' + m[2] + '.xml' });
  return names;
}
function sheetXml(xlsx, name) {
  const hit = workbookSheets(xlsx).find(x => x.name === name);
  if (!hit) throw new Error('Sheet not found: ' + name + ' in ' + workbookSheets(xlsx).map(x => x.name).join(' | '));
  return unzipEntry(xlsx, hit.path);
}
function subtotalA(xml) {
  const m = xml.match(/Sub-total No\. of Trees in Table \(A\): (\d+)/);
  return m ? Number(m[1]) : null;
}
function report(list, choice, mode) {
  const screen = api.splitFormABForScreen(list, mode || 'private', choice);
  return {
    mode: mode || 'private', project: 'Test', monthYear: '', section5Intro: '', section6Intro: '',
    species: [], total: list.length, triageRows: [], recSummary: [], recTable1: [], recDetails: [],
    formA: screen.formA, formB: screen.formB,
    formAView: api.formARows(screen.formA), formBView: api.formBGroups(screen.formB),
    formZones: api.formZoneReports(screen.formA, screen.formB),
    form1AChoice: choice
  };
}
function setChoice(v) {
  radios.filter(r => r.name === 'form1a').forEach(r => { r.checked = r.value === v; });
}

// R1 Yellow, no rec                  -> official A, rec-only B  (the difference from 'triage')
// R2 no triage, Crown reduction      -> rec-only A
// R3 Black dead, Tree removal        -> A
// R4 Red, no rec, remarks pruning    -> rec-only B (Remarks are not recommendations)
// R5 Orange, rec "-"                 -> rec-only B
// R6 Yellow, rec ""                  -> rec-only B
// R7 no triage, rec "no mitigation"  -> B
// R8 Black, rec "N.A."               -> rec-only B
// R9 N.A., "Re-inspection in 6 months" -> rec-only A
// R10 N.A., rec "NA"                 -> B
// R11 Yellow, "Remove broken branch" -> rec-only A
// R12 N.A., remarks "Crown cleaning", rec blank -> B
const active = [
  tree('R1', { triage: 'Yellow', zone: 'Zone 1' }),
  tree('R2', { rec: 'Crown reduction', zone: 'Zone 1' }),
  tree('R3', { sci: 'Dead tree', chi: '死樹', remarks: 'Dead tree', health: 'Dead', triage: 'Black', rec: 'Tree removal', zone: 'Zone 2' }),
  tree('R4', { triage: 'Red', remarks: 'Remove broken branch, Crown cleaning', zone: 'Zone 2' }),
  tree('R5', { triage: 'Orange', rec: '-', zone: 'Zone 1' }),
  tree('R6', { triage: 'Yellow', rec: '', zone: 'Zone 2' }),
  tree('R7', { rec: 'no mitigation', zone: 'Zone 1' }),
  tree('R8', { triage: 'Black', rec: 'N.A.', zone: 'Zone 2' }),
  tree('R9', { rec: 'Re-inspection in 6 months', zone: 'Zone 1' }),
  tree('R10', { rec: 'NA', zone: 'Zone 2' }),
  tree('R11', { triage: 'Yellow', rec: 'Remove broken branch', zone: 'Zone 2' }),
  tree('R12', { remarks: 'Crown cleaning', rec: '', zone: 'Zone 1' })
];
const REC_A = 'R2,R3,R9,R11';

test('fourth option exists with the label, default stays current', () => {
  assert(/name="form1a" value="rec"[^>]*> Form 1 A：所有有 recommendations 的樹</.test(html), 'rec label');
  assert(/name="form1a" value="current" checked/.test(html), 'current checked by default');
  ['current', 'dead', 'triage', 'rec'].forEach(v => assert(html.includes('name="form1a" value="' + v + '"'), 'radio ' + v));
  assert(api.selectedForm1AChoice() === 'current');
  setChoice('rec');
  assert(api.selectedForm1AChoice() === 'rec');
  assert(api.normalizeForm1AChoice('rec') === 'rec');
  setChoice('current');
});

test('real recommendation reuses the official "有建議" rule; placeholders and Remarks do not count', () => {
  ['Crown reduction', 'Tree removal', 'Re-inspection in 6 months', 'Remove broken branch'].forEach(rec =>
    assert(api.hasRealRecommendation(tree('X', { rec })), rec));
  ['', '-', 'N.A.', 'N.A', 'NA', 'n.a.', 'no mitigation', 'No mitigation required'].forEach(rec =>
    assert(!api.hasRealRecommendation(tree('X', { rec })), 'placeholder ' + JSON.stringify(rec)));
  assert(!api.hasRealRecommendation(tree('X', { rec: '', remarks: 'Crown cleaning, Tree removal' })), 'remarks ignored');
  // Same predicate as splitFormABOfficial for trees without a TRIAGE colour.
  const noTriage = active.filter(t => !/yellow|orange|red|black/i.test(t.triage));
  assert(ids(api.splitFormABOfficial(noTriage).formA) === ids(noTriage.filter(t => api.hasRealRecommendation(t))));
});

test('rec choice: Part A is only trees with a real recommendation, on screen/Word and Excel', () => {
  const s = api.splitFormABForScreen(active, 'private', 'rec');
  const x = api.excelForm1FromActive(active, 'rec');
  assert(ids(s.formA) === REC_A, 'screen ' + ids(s.formA));
  assert(ids(x.formA) === REC_A, 'excel ' + ids(x.formA));
  ['R1', 'R4', 'R5', 'R6', 'R8'].forEach(no => {
    assert(s.formB.some(t => t.no === no) && x.formB.some(t => t.no === no), no + ' TRIAGE without recommendation stays in B');
  });
  assert(s.formA.length + s.formB.length === active.length && x.formA.length + x.formB.length === active.length, 'A+B');
  // Difference from triage choice: triage includes R1, R4, R5, R6, R8.
  const tri = api.splitFormABForScreen(active, 'private', 'triage');
  assert(ids(tri.formA) === 'R1,R2,R3,R4,R5,R6,R8,R9,R11', ids(tri.formA));
});

test('existing three choices and Construction are unchanged', () => {
  const off = api.splitFormABOfficial(active);
  const rem = api.splitFormABByTreeRemoval(active);
  [undefined, 'current'].forEach(c => {
    assert(ids(api.splitFormABForScreen(active, 'private', c).formA) === ids(off.formA), 'screen default');
    assert(ids(api.excelForm1FromActive(active, c).formA) === ids(rem.formA), 'excel default');
  });
  assert(ids(api.splitFormABForScreen(active, 'private', 'dead').formA) === 'R3', 'dead screen');
  assert(ids(api.excelForm1FromActive(active, 'dead').formA) === 'R3', 'dead excel');
  assert(ids(api.excelForm1FromActive(active, 'triage').formA) === ids(off.formA), 'triage excel');
  ['current', 'dead', 'triage', 'rec'].forEach(c => {
    assert(ids(api.splitFormABForScreen(active, 'construction', c).formA) === ids(off.formA), 'construction ' + c);
  });
});

test('Excel sheets for rec choice: combined, zones, paste, Sheet1/Sheet2, 貼上說明', () => {
  const xlsx = api.buildPrivateXlsx(report(active, 'rec'));
  const names = workbookSheets(xlsx).map(x => x.name);
  assert(subtotalA(sheetXml(xlsx, 'Form 1 A')) === 4, 'Form 1 A');
  assert(sheetXml(xlsx, 'Form 1 A').includes('Total No. of Trees (A + B) : ' + active.length), 'total');
  assert(subtotalA(sheetXml(xlsx, 'Form 1 A Zone 1')) === 2, 'zone 1');
  assert(subtotalA(sheetXml(xlsx, 'Form 1 A Zone 2')) === 2, 'zone 2');
  const s1 = sheetXml(xlsx, 'Sheet1');
  const dim = s1.match(/<dimension ref="A1:M(\d+)"\/>/);
  assert(dim && Number(dim[1]) === 4, 'Sheet1 rows ' + (dim && dim[1]));
  assert(s1.includes('R2') && s1.includes('R11') && !s1.includes('>R1<') && !s1.includes('>R8<'), 'Sheet1 trees');
  assert(names.includes('Sheet2'), 'Sheet2 present');
  assert((sheetXml(xlsx, 'Form 1 A 貼上').match(/<row /g) || []).length === 4, 'paste A rows');
  assert((sheetXml(xlsx, 'Form 1 A 貼上 Z2').match(/<row /g) || []).length === 2, 'paste Z2 rows');
  const note = sheetXml(xlsx, '貼上說明');
  assert(note.includes('Table A 有 4 列（只含有建議的樹木）'), 'note ' + note.slice(0, 300));
  // Other choices keep their own note wording.
  const notes = { current: '只含建議為 Tree removal 的樹木', dead: '只含死樹', triage: '含 TRIAGE 為 Yellow／Orange／Red／Black 或有建議的樹木' };
  Object.keys(notes).forEach(c => assert(sheetXml(api.buildPrivateXlsx(report(active, c)), '貼上說明').includes('（' + notes[c] + '）'), 'note ' + c));
});

const ATTACHED = '/home/box/agent-data/agents/47c7fdb5-d144-4e20-acd7-2dfed4513e96/attachments/f0d684b47a305aab3db37fc7e84f110d44a9a3491a2131e863f68ca6c8b12332.xlsx';
test('Shatin Staff Quarters: rec choice A 35 / B 197; other choices unchanged; Construction unchanged', () => {
  if (!fs.existsSync(ATTACHED) || !XLSXLIB) { console.log('skip attached workbook'); return; }
  const buf = fs.readFileSync(ATTACHED);
  const load = (mode, choice) => {
    radios.filter(r => r.name === 'mode').forEach(r => { r.checked = r.value === mode; });
    setChoice(choice);
    api.run({ _buf: buf, name: 'attached.xlsx' });
    return api.last;
  };
  const expected = {
    current: { s: 87, x: ['TQ-004', 'EQ-030', 'EQ-076'] },
    dead: { s: 2, x: ['TQ-004', 'EQ-076'] },
    triage: { s: 87, x: null }
  };
  let activeList = null;
  Object.keys(expected).forEach(c => {
    const rep = load('private', c);
    activeList = api.reportActiveTrees(rep);
    assert(rep.total === 232 && activeList.length === 232, 'total ' + rep.total);
    const x = api.excelForm1FromActive(activeList, rep.form1AChoice);
    assert(rep.formA.length === expected[c].s, c + ' screen A ' + rep.formA.length);
    if (expected[c].x) assert(ids(x.formA) === expected[c].x.join(','), c + ' excel ' + ids(x.formA));
    else assert(x.formA.length === 87 && x.formB.length === 145, 'triage excel ' + x.formA.length);
    const d = api.splitFormABDeadOnly(activeList);
    if (c === 'dead') assert(ids(rep.formA) === ids(d.formA), 'dead screen list');
  });
  const rep = load('private', 'rec');
  assert(rep.form1AChoice === 'rec', 'choice stored');
  const act = api.reportActiveTrees(rep);
  const x = api.excelForm1FromActive(act, 'rec');
  assert(rep.formA.length === 35 && rep.formB.length === 197, 'rec screen ' + rep.formA.length + '/' + rep.formB.length);
  assert(x.formA.length === 35 && x.formB.length === 197, 'rec excel ' + x.formA.length + '/' + x.formB.length);
  assert(ids(rep.formA) === ids(x.formA), 'screen = excel');
  assert(rep.formA.every(t => t.rec && !/^(n\.?a\.?|-)$/i.test(String(t.rec).trim())), 'every A has rec');
  assert(rep.formB.every(t => !t.rec || /^(n\.?a\.?|-|no mitigation)/i.test(String(t.rec).trim())), 'every B lacks rec');
  const zones = rep.formZones.map(z => z.label + ' ' + z.formA.length + '/' + z.formB.length).join('; ');
  const xlsx = api.buildPrivateXlsx(rep);
  assert(subtotalA(sheetXml(xlsx, 'Form 1 A')) === 35, 'xlsx Form 1 A');
  ['Zone 1', 'Zone 2', 'Zone 3'].forEach(z => {
    const zz = rep.formZones.find(q => q.label === z);
    assert(subtotalA(sheetXml(xlsx, 'Form 1 A ' + z)) === zz.formA.length, 'xlsx ' + z);
    const n = (sheetXml(xlsx, 'Form 1 A 貼上 ' + z.replace('Zone ', 'Z')).match(/<row /g) || []).length;
    assert(n === zz.formA.length, 'paste ' + z + ' ' + n);
  });
  assert((sheetXml(xlsx, 'Form 1 A 貼上').match(/<row /g) || []).length === 35, 'paste A');
  const s1 = sheetXml(xlsx, 'Sheet1');
  const dim = s1.match(/<dimension ref="A1:M(\d+)"\/>/);
  assert(dim && Number(dim[1]) === 35, 'Sheet1 ' + (dim && dim[1]));
  assert(sheetXml(xlsx, '貼上說明').includes('Table A 有 35 列（只含有建議的樹木）'), 'note');
  console.log('   Shatin rec Part A (' + rep.formA.length + '): ' + ids(rep.formA).replace(/,/g, ', '));
  console.log('   Shatin rec zones: ' + zones);
  // Construction ignores the rec choice.
  const con = load('construction', 'rec');
  const conCur = load('construction', 'current');
  assert(con.mode === 'construction' && ids(con.formA) === ids(conCur.formA) && ids(con.formB) === ids(conCur.formB), 'construction unchanged');
  radios.filter(r => r.name === 'mode').forEach(r => { r.checked = r.value === 'construction'; });
  setChoice('current');
});

console.log('passed ' + passed + ' tests');
