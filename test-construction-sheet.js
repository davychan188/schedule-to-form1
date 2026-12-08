'use strict';

const fs = require('fs');
const path = require('path');
const vm = require('vm');
const { execFileSync } = require('child_process');

const ROOT = __dirname;
const HTML = path.join(ROOT, 'index.html');
const extractedPath = path.join(require('os').tmpdir(), 'schedule-to-form1-construction-sheet.js');
function loadXlsx() {
  const tries = ['/tmp/xlsxmod/xlsx.full.min.js', 'xlsx'];
  for (const name of tries) {
    try { return require(name); } catch (e) {}
  }
  throw new Error('SheetJS not found');
}
const XLSX = loadXlsx();
const SAMPLE = '/home/box/agent-data/agents/47c7fdb5-d144-4e20-acd7-2dfed4513e96/attachments/318c7dd3d33246350294c737c7ce7113b5d5fd26aeebd69ed2d7e5f169fb9e33.xlsx';

function extractInlineScript(html) {
  const re = /<script(?:\s[^>]*)?>([\s\S]*?)<\/script>/g;
  let m, last = '';
  while ((m = re.exec(html))) {
    const tag = m[0].slice(0, m[0].indexOf('>'));
    if (/\ssrc\s*=/.test(tag)) continue;
    last = m[1];
  }
  if (!last) throw new Error('No inline script found');
  return last;
}

function makeEl(id) {
  return {
    id, value: '', style: {}, innerHTML: '', textContent: '',
    classList: { add() {}, remove() {}, contains() { return false; } },
    addEventListener() {}, click() {}, files: null
  };
}

function loadApi() {
  const html = fs.readFileSync(HTML, 'utf8');
  const script = extractInlineScript(html);
  fs.writeFileSync(extractedPath, script);
  execFileSync(process.execPath, ['--check', extractedPath], { stdio: 'pipe' });
  const els = {};
  const radios = [
    Object.assign(makeEl('deadU'), { name: 'dead', value: 'Unidentified', checked: true }),
    Object.assign(makeEl('modeC'), { name: 'mode', value: 'construction', checked: true }),
    Object.assign(makeEl('modeP'), { name: 'mode', value: 'private', checked: false })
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
    querySelectorAll(sel) {
      const s = String(sel);
      if (s.includes('name=dead')) return radios.filter(r => r.name === 'dead');
      if (s.includes('name=mode')) return radios.filter(r => r.name === 'mode');
      return [];
    },
    querySelector(sel) {
      const s = String(sel);
      if (s.includes('name=mode')) return radios.find(r => r.name === 'mode' && r.checked) || null;
      if (s.includes('name=dead')) return radios.find(r => r.name === 'dead' && r.checked) || null;
      return null;
    },
    addEventListener() {},
    createElement() { return makeEl('x'); }
  };
  const sandbox = {
    document, console, setTimeout, clearTimeout,
    Number, String, Array, Map, Set, Object, Math, JSON,
    parseInt, parseFloat, isNaN, Infinity, Date, RegExp, Error,
    Uint8Array, TextEncoder, Blob: function () {}, FileReader: FR, XLSX
  };
  sandbox.window = sandbox;
  sandbox.globalThis = sandbox;
  sandbox.self = sandbox;
  vm.createContext(sandbox);
  vm.runInContext(script + `
    globalThis.__API = {
      looks, findHeader, selectScheduleSheet,
      isNewfoundTree, isTprpIndividualTree, classifyKind,
      countIdentifiedSpecies, speciesBreakdown, isDashSpeciesPlaceholder,
      isRemoved, run
    };
  `, sandbox);
  return { api: sandbox.__API, els, sandbox };
}

function assert(cond, msg) {
  if (!cond) throw new Error(msg);
}
let passed = 0;
function test(name, fn) {
  fn();
  passed++;
  console.log('ok  ' + name);
}

const { api, els } = loadApi();

test('QA prose mentioning Tree No. is not a column header', () => {
  const raw = [
    ['Initial Tree Schedule – 資料質素檢查摘要'],
    ['範圍：工作表「Initial Tree Schedule」第 6–821 行共 816 棵'],
    [],
    ['Check ID', '檢查項目', '判斷規則 / 範圍', '發現數量', '結論'],
    [],
    [],
    [],
    ['C04', '多餘空格', '學名、中文名、Tree No.、Remarks、N 欄的前後/重複/不換行空格', '4', 'Tree species']
  ];
  assert(api.findHeader(raw) === -1, 'QA prose header index ' + api.findHeader(raw));
});

test('two-row schedule header is the row that contains Tree No.', () => {
  const raw = [
    ['', 'San Tin Technopole'],
    ['', 'Initial Tree Survey for Individual Tree'],
    ['', 'Tree Assessment Schedule'],
    ['Part', 'Tree No.', 'Drawing No.', 'Species'],
    ['', '', '', 'Scientific Name', 'Chinese Name', 'Height (m)', 'DBH (mm)'],
    ['', 'T-1900', 'I-013', 'Macaranga tanarius var. tomentosa', '血桐']
  ];
  assert(api.findHeader(raw) === 3, 'header ' + api.findHeader(raw));
});

test('TPI marker (*) is accepted without renaming the tree number', () => {
  assert(api.looks('T-1998(*)'), 'T-1998(*)');
  assert(api.looks('T-5437A'), 'T-5437A');
  assert(!api.looks('(*)'), 'bare marker');
});

test('dash placeholder is not an identified species but remains a row', () => {
  const list = [
    { no: 'T1', sci: 'Ficus microcarpa', chi: '細葉榕', remarks: '' },
    { no: 'T2', sci: '-', chi: '-', remarks: 'Removed' },
    { no: 'T3', sci: 'Unidentified', chi: 'Unidentified', remarks: 'Dead tree' }
  ];
  assert(api.countIdentifiedSpecies(list) === 1, 'species ' + api.countIdentifiedSpecies(list));
  const rows = api.speciesBreakdown(list);
  const dash = rows.find(r => r.sci === '-');
  const dead = rows.find(r => r.sci === 'Unidentified');
  assert(dash && dash.nonSpecies && dash.n === 1 && dash.removed === 1, JSON.stringify(dash));
  assert(dead && dead.nonSpecies, JSON.stringify(dead));
  assert(rows.filter(r => !r.nonSpecies).length === 1, JSON.stringify(rows));
});

test('missing Tree Group column is individual, recorded N.A. stays newly found', () => {
  const noCol = { no: 'T-1900', sci: 'Ficus virens', chi: '黃葛樹', zone: '', source: '', zoneColumn: false };
  const na = { no: 'T-1901', sci: 'Ficus virens', chi: '黃葛樹', zone: 'N.A.', source: '', zoneColumn: true };
  const blankCell = { no: 'T-1902', sci: 'Ficus virens', chi: '黃葛樹', zone: '', source: '', zoneColumn: true };
  assert(api.isTprpIndividualTree(noCol) === true, 'no column individual');
  assert(api.isNewfoundTree(noCol) === false, 'no column newly found');
  assert(api.isNewfoundTree(na) === true, 'N.A. newly found');
  assert(api.isTprpIndividualTree(na) === false, 'N.A. not individual');
  assert(api.isNewfoundTree(blankCell) === true, 'blank cell in zone column newly found');
});

test('attached workbook: Construction uses Initial Tree Schedule and full totals', () => {
  if (!fs.existsSync(SAMPLE)) {
    console.log('skip attached workbook (file not on this machine)');
    return;
  }
  const buf = fs.readFileSync(SAMPLE);
  const wb = XLSX.read(buf, { type: 'buffer' });
  const picked = api.selectScheduleSheet(wb);
  assert(picked.name === 'Initial Tree Schedule', 'picked ' + picked.name);
  assert(picked.hr === 3, 'header row ' + picked.hr);

  api.run({ _buf: buf });
  const html = els.out.innerHTML;
  const text = html.replace(/<[^>]+>/g, '\n').replace(/\n+/g, '\n');
  assert(text.includes('San Tin Technopole Phase 1 Stage 1 (West)'), 'project');
  assert(!text.includes('範圍：工作表'), 'QA summary must not be the project title');
  assert(text.includes('total of 816 nos. of surveyed tree'), text.slice(text.indexOf('This initial'), text.indexOf('This initial') + 400));
  assert(text.includes('816 nos. of trees recorded in the form of individual trees in TPRP'), 'individual wording');
  assert(!/816 nos\. of trees newly found/.test(text), 'should not call all trees newly found');
  assert(text.includes('A total of 47 species were recorded'), 'species count');
  assert(text.includes('22 dead trees with unknown species'), 'dead sentence');
  assert(text.includes('704 (Alive) + 22 (Dead Trees) + 90 (Removed) = 816.'), 'section 4 totals');
  assert(text.includes('90 (Removed)'), 'removed kept and marked');
  assert(text.includes('19 native species (383 trees) and 26 exotic species (152 trees)'), 'table 1');
  assert(text.includes('T-1998(*)'), 'TPI tree kept as written');
  assert(text.includes('Individual trees in TPRP (816 nos.)'), 'group summary');
  const remarks = text.match(/全部 Remarks（(\d+) 項用字/);
  assert(remarks && Number(remarks[1]) > 10, 'remarks table should list schedule remarks, got ' + (remarks && remarks[1]));
});

console.log('passed ' + passed + ' tests');
