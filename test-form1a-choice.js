'use strict';
// Focused tests for the Private Form 1 Part A choice (name="form1a").

const fs = require('fs');
const path = require('path');
const os = require('os');
const vm = require('vm');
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
  Object.assign(makeEl('f1tri'), { name: 'form1a', value: 'triage', checked: false })
];
function setChoice(v) {
  radios.filter(r => r.name === 'form1a').forEach(r => { r.checked = r.value === v; });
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
  Blob: function () {}, FileReader: function () {}, XLSX: {}
};
sandbox.window = sandbox; sandbox.globalThis = sandbox; sandbox.self = sandbox;
vm.createContext(sandbox);
vm.runInContext(extractInlineScript(html) + `
globalThis.__API = {
  isDeadTreeForTriage, selectedForm1AChoice, normalizeForm1AChoice,
  splitFormABOfficial, splitFormABByTreeRemoval, splitFormABDeadOnly,
  splitFormABForScreen, splitFormABForExcel, excelForm1FromActive,
  reportActiveTrees, formARows, formBGroups, formZoneReports,
  buildPrivateXlsx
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

// Population (already Private-triaged):
//  T1 Yellow, no rec            -> official A, excel default B
//  T2 no triage, pruning rec    -> official A, excel default B
//  T3 dead tree, Tree removal   -> A in every rule
//  T4 "Dead branch", cleaning   -> official A; NOT a dead tree
//  T5 no triage, no rec         -> B everywhere
//  T6 "Dead branches", no rec   -> B everywhere; NOT a dead tree
//  T7 unidentified dead species -> dead A; Black triage so official A
//  T8 living, Tree removal      -> A in official and excel default; NOT dead
//  T9 "Dead fronds"             -> official A (cleaning); NOT dead
//  T10 health Dead, no rec      -> dead
//  T11 "Exposed dead wood"      -> B; NOT dead
//  T12 "Minor dead branch"      -> official A (cleaning); NOT dead
const active = [
  tree('T1', { triage: 'Yellow', zone: 'Zone 1' }),
  tree('T2', { rec: 'Crown reduction', zone: 'Zone 1' }),
  tree('T3', { sci: 'Dead tree', chi: '死樹', remarks: 'Dead tree', health: 'Dead', struct: 'Dead', triage: 'Black', rec: 'Tree removal', zone: 'Zone 2' }),
  tree('T4', { remarks: 'Dead branch', rec: 'Crown cleaning', zone: 'Zone 2' }),
  tree('T5', { zone: 'Zone 1' }),
  tree('T6', { remarks: 'Dead branches', zone: 'Zone 2' }),
  tree('T7', { sci: 'Unidentified', chi: 'Unidentified', triage: 'Black', zone: 'Zone 1' }),
  tree('T8', { rec: 'Tree removal', zone: 'Zone 2' }),
  tree('T9', { remarks: 'Dead fronds', rec: 'Crown cleaning', zone: 'Zone 1' }),
  tree('T10', { health: 'Dead', triage: 'Black', zone: 'Zone 2' }),
  tree('T11', { remarks: 'Exposed dead wood', zone: 'Zone 1' }),
  tree('T12', { remarks: 'Minor dead branch', rec: 'Crown cleaning', zone: 'Zone 2' })
];
const official = api.splitFormABOfficial(active);
const removal = api.splitFormABByTreeRemoval(active);

function unzipEntry(bytes, innerPath) {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'form1a-choice-'));
  const file = path.join(dir, 'out.xlsx');
  fs.writeFileSync(file, Buffer.from(bytes));
  const out = execFileSync('python3', ['-c',
    'import sys,zipfile; z=zipfile.ZipFile(sys.argv[1]); sys.stdout.write(z.read(sys.argv[2]).decode("utf-8"))',
    file, innerPath], { encoding: 'utf8' });
  fs.rmSync(dir, { recursive: true, force: true });
  return out;
}
function sheetXml(xlsx, name) {
  const wb = unzipEntry(xlsx, 'xl/workbook.xml');
  const re = /<sheet name="([^"]+)"[^>]*r:id="rId(\d+)"/g;
  let m;
  while ((m = re.exec(wb))) if (m[1] === name) return unzipEntry(xlsx, 'xl/worksheets/sheet' + m[2] + '.xml');
  throw new Error('Sheet not found: ' + name);
}
function report(choice) {
  const screen = api.splitFormABForScreen(active, 'private', choice);
  return {
    mode: 'private', project: 'Test', monthYear: '', section5Intro: '', section6Intro: '',
    species: [], total: active.length, triageRows: [], recSummary: [], recTable1: [], recDetails: [],
    formA: screen.formA, formB: screen.formB,
    formAView: api.formARows(screen.formA), formBView: api.formBGroups(screen.formB),
    formZones: api.formZoneReports(screen.formA, screen.formB),
    form1AChoice: choice
  };
}
function subtotalA(xml) {
  const m = xml.match(/Sub-total No\. of Trees in Table \(A\): (\d+)/);
  return m ? Number(m[1]) : null;
}

test('control exists, is Traditional Chinese, and defaults to the current split', () => {
  assert(/name="form1a" value="current" checked/.test(html), 'current checked by default');
  assert(html.includes('現時分法（畫面／Word：TRIAGE 或有建議；Excel：只有 Tree removal）'), 'default label');
  assert(/name="form1a" value="dead"[^>]*> Form 1 A 只有死樹</.test(html), 'dead label');
  assert(html.includes('Form 1 A：所有 TRIAGE 及有 recommendation 的樹'), 'triage label');
  assert(html.includes("input[name=dead], input[name=mode], input[name=form1a]"), 'choice re-runs like mode radios');
  assert(api.selectedForm1AChoice() === 'current');
  assert(api.normalizeForm1AChoice(undefined) === 'current' && api.normalizeForm1AChoice('x') === 'current');
});

test('dead tree test: dead branch / frond / exposed dead wood are not dead trees', () => {
  ['Dead branch', 'Dead branches', 'Dead frond', 'Dead fronds', 'Minor dead branch', 'Exposed dead wood'].forEach(rem => {
    assert(!api.isDeadTreeForTriage(tree('X', { remarks: rem })), rem + ' is not a dead tree');
  });
  assert(api.isDeadTreeForTriage(tree('X', { remarks: 'Dead tree' })));
  assert(api.isDeadTreeForTriage(tree('X', { sci: 'Unidentified', chi: 'Unidentified' })));
  assert(api.isDeadTreeForTriage(tree('X', { struct: 'Dead' })));
  assert(ids(api.splitFormABDeadOnly(active).formA) === 'T3,T7,T10', ids(api.splitFormABDeadOnly(active).formA));
});

test('default choice keeps screen/Word official split and Excel Tree removal split', () => {
  assert(ids(official.formA) === 'T1,T2,T3,T4,T7,T8,T9,T10,T12', ids(official.formA));
  assert(ids(removal.formA) === 'T3,T8', ids(removal.formA));
  [undefined, 'current'].forEach(choice => {
    const s = api.splitFormABForScreen(active, 'private', choice);
    assert(ids(s.formA) === ids(official.formA) && ids(s.formB) === ids(official.formB), 'screen default ' + choice);
    const x = api.excelForm1FromActive(active, choice);
    assert(ids(x.formA) === ids(removal.formA) && ids(x.formB) === ids(removal.formB), 'excel default ' + choice);
  });
  // Construction ignores the choice.
  ['dead', 'triage'].forEach(choice => {
    const s = api.splitFormABForScreen(active, 'construction', choice);
    assert(ids(s.formA) === ids(official.formA), 'construction screen unchanged ' + choice);
  });
});

test('dead-only choice: Part A is only dead trees on screen/Word and Excel', () => {
  setChoice('dead');
  assert(api.selectedForm1AChoice() === 'dead');
  const s = api.splitFormABForScreen(active, 'private', api.selectedForm1AChoice());
  assert(ids(s.formA) === 'T3,T7,T10', ids(s.formA));
  assert(ids(s.formB) === 'T1,T2,T4,T5,T6,T8,T9,T11,T12', ids(s.formB));
  const x = api.excelForm1FromActive(active, 'dead');
  assert(ids(x.formA) === 'T3,T7,T10', ids(x.formA));
  assert(!x.formA.some(t => ['T4', 'T6', 'T9', 'T12'].includes(t.no)), 'dead branch trees stay out of A');
  assert(!x.formA.some(t => t.no === 'T8'), 'living Tree removal tree is not dead');
  setChoice('current');
});

test('triage choice: Part A is all TRIAGE or recommendation trees on screen/Word and Excel', () => {
  setChoice('triage');
  assert(api.selectedForm1AChoice() === 'triage');
  const s = api.splitFormABForScreen(active, 'private', 'triage');
  const x = api.excelForm1FromActive(active, 'triage');
  assert(ids(s.formA) === ids(official.formA) && ids(x.formA) === ids(official.formA), ids(x.formA));
  assert(ids(x.formB) === 'T5,T6,T11', ids(x.formB));
  setChoice('current');
});

test('A + B equals the active total for every choice, screen and Excel', () => {
  ['current', 'dead', 'triage'].forEach(choice => {
    const s = api.splitFormABForScreen(active, 'private', choice);
    const x = api.excelForm1FromActive(active, choice);
    assert(s.formA.length + s.formB.length === active.length, 'screen ' + choice);
    assert(x.formA.length + x.formB.length === active.length, 'excel ' + choice);
    assert(!s.formA.some(t => s.formB.includes(t)) && !x.formA.some(t => x.formB.includes(t)), 'disjoint ' + choice);
    const zsum = x.formZones.reduce((n, z) => n + z.totalAB, 0);
    assert(zsum === active.length, 'zones ' + choice);
  });
});

test('Excel sheets (combined, zones, paste, Sheet1) and 貼上說明 follow the choice', () => {
  const expect = {
    current: { A: 2, z1: 0, z2: 2, note: '只含建議為 Tree removal 的樹木' },
    dead: { A: 3, z1: 1, z2: 2, note: '只含死樹' },
    triage: { A: 9, z1: 4, z2: 5, note: '含 TRIAGE 為 Yellow／Orange／Red／Black 或有建議的樹木' }
  };
  Object.keys(expect).forEach(choice => {
    const e = expect[choice];
    const xlsx = api.buildPrivateXlsx(report(choice));
    const a = sheetXml(xlsx, 'Form 1 A');
    assert(subtotalA(a) === e.A, choice + ' Form 1 A ' + subtotalA(a));
    assert(a.includes('Total No. of Trees (A + B) : ' + active.length), choice + ' total');
    assert(subtotalA(sheetXml(xlsx, 'Form 1 A Zone 1')) === e.z1, choice + ' zone 1');
    assert(subtotalA(sheetXml(xlsx, 'Form 1 A Zone 2')) === e.z2, choice + ' zone 2');
    const s1 = sheetXml(xlsx, 'Sheet1');
    const dim = s1.match(/<dimension ref="A1:M(\d+)"\/>/);
    assert(dim && Number(dim[1]) === e.A, choice + ' Sheet1 rows ' + (dim && dim[1]));
    const pasteA = sheetXml(xlsx, 'Form 1 A 貼上');
    const pasteRows = (pasteA.match(/<row /g) || []).length;
    assert(pasteRows === e.A, choice + ' paste A rows ' + pasteRows);
    const z2paste = (sheetXml(xlsx, 'Form 1 A 貼上 Z2').match(/<row /g) || []).length;
    assert(z2paste === e.z2, choice + ' paste Z2 rows ' + z2paste);
    const note = sheetXml(xlsx, '貼上說明');
    assert(note.includes('Table A 有 ' + e.A + ' 列（' + e.note + '）'), choice + ' note: ' + note.slice(0, 300));
  });
  // Dead-only Sheet1 lists exactly the dead trees.
  const s1 = sheetXml(api.buildPrivateXlsx(report('dead')), 'Sheet1');
  assert(s1.includes('T3') && s1.includes('T7') && s1.includes('T10') && !s1.includes('>T8<'), s1.slice(0, 600));
});

test('Word/screen report data: dead-only changes Part A, triage choice matches default screen', () => {
  const d = report('dead');
  assert(ids(d.formA) === 'T3,T7,T10');
  const z = Object.fromEntries(d.formZones.map(x => [x.label, ids(x.formA)]));
  assert(z['Zone 1'] === 'T7' && z['Zone 2'] === 'T3,T10', JSON.stringify(z));
  assert(ids(report('triage').formA) === ids(report('current').formA));
});

console.log('passed ' + passed + ' tests');
