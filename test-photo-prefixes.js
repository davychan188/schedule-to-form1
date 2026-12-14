'use strict';

const fs = require('fs');
const path = require('path');
const vm = require('vm');
const { execFileSync } = require('child_process');

const HTML = path.join(__dirname, 'index.html');
const PASTE = '/workspace/compare-t74u/paths.txt';

function extractInlineScript(html) {
  const re = /<script(?:\s[^>]*)?>([\s\S]*?)<\/script>/g;
  let m, last = '';
  while ((m = re.exec(html))) {
    const tag = m[0].slice(0, m[0].indexOf('>'));
    if (/\ssrc\s*=/.test(tag)) continue;
    last = m[1];
  }
  if (!last) throw new Error('No inline script');
  return last;
}

function loadApi() {
  const script = extractInlineScript(fs.readFileSync(HTML, 'utf8'));
  const extracted = path.join(require('os').tmpdir(), 'stf-photo-prefixes.js');
  fs.writeFileSync(extracted, script);
  execFileSync(process.execPath, ['--check', extracted], { stdio: 'pipe' });
  const el = () => ({ value: '', style: {}, innerHTML: '', classList: { add() {}, remove() {}, contains() { return false; }, toggle() {} }, addEventListener() {}, querySelector() { return null; }, querySelectorAll() { return []; } });
  const document = { getElementById: el, querySelectorAll() { return []; }, querySelector() { return null; }, addEventListener() {} };
  const sandbox = { document, console, setTimeout, clearTimeout, XLSX: {} };
  sandbox.window = sandbox;
  sandbox.globalThis = sandbox;
  vm.createContext(sandbox);
  vm.runInContext(script + `
    globalThis.__API = { parsePhotoFilename, analyzePhotoPaths, splitGluedPhotoPathLine };
  `, sandbox);
  return sandbox.__API;
}

function assert(cond, msg) { if (!cond) throw new Error(msg); }
let passed = 0;
function test(name, fn) { fn(); passed++; console.log('ok  ' + name); }

const api = loadApi();
const p = f => api.parsePhotoFilename(f);

test('letter-prefix tree numbers TQ, EA, SQ are kept as written', () => {
  assert(p('TQ-001.JPG').treeNo === 'TQ-001' && p('TQ-001.JPG').rest === '', JSON.stringify(p('TQ-001.JPG')));
  assert(p('TQ-001_Galls on branches.JPG').rest === 'Galls on branches');
  assert(p('EA-312_Abnormal bark crack on trunk.JPG').treeNo === 'EA-312');
  assert(p('SQ-001.JPG').treeNo === 'SQ-001');
  assert(p('TQ-001A_Wound on trunk.JPG').treeNo === 'TQ-001A');
});

test('existing T, T-, TG-T and AT- numbers keep previous parsing and leading zeros', () => {
  assert(p('T001.JPG').treeNo === 'T001');
  assert(p('T3_Wound on trunk (1).JPG').treeNo === 'T3' && p('T3_Wound on trunk (1).JPG').rest === 'Wound on trunk');
  assert(p('T-2225.JPG').treeNo === 'T-2225');
  assert(p('TG-T0175_Co-dominant branches.jpg').treeNo === 'TG-T0175');
  assert(p('AT-0351_Crown.jpg').treeNo === 'AT-0351' && p('AT-0351_Crown.jpg').rest === 'Crown');
});

test('camera filenames IMG_#### are not tree numbers', () => {
  assert(p('IMG_1611.JPG') === null);
  assert(p('IMG_1639.JPG') === null);
  assert(p('IMG-1611.JPG') === null);
  assert(p('DSC_0100.JPG') === null);
});

test('trailing photo index is dropped and spelling is kept as written', () => {
  assert(p('TQ-002_Dead branch (2).JPG').rest === 'Dead branch');
  assert(p('TQ-011_Mino wound on trunk (1).JPG').rest === 'Mino wound on trunk');
  assert(p('SQ-018_Pruning wound on trunk (2).JPG').rest === 'Pruning wound on trunk');
});

test('Crown is a view; trailing _Close up is a view note unless the wording is official', () => {
  const a = api.analyzePhotoPaths('"R:\\x\\SQ\\SQ-001_Crown.JPG"\n"R:\\x\\SQ\\SQ-001_Wound on branch.JPG"');
  assert(a.skippedView === 1, 'crown skipped ' + a.skippedView);
  assert(a.rows.length === 1 && a.rows[0].item === 'Wound on branch', JSON.stringify(a.rows));
  assert(p('SQ-007_Wound on branch_Close up.JPG').treeNo === 'SQ-007');
  assert(p('SQ-007_Wound on branch_Close up.JPG').rest === 'Wound on branch');
  assert(p('T17_Dead branch_close up (2).JPG').rest === 'Dead branch_close up', 'official Dead branch_close up kept');
});

test('glued quoted paths are split so both files are read', () => {
  const glued = '"R:\\x\\TQ\\TQ-022.JPG""R:\\x\\EA\\EA-310.JPG"';
  assert(api.splitGluedPhotoPathLine(glued).length === 2, JSON.stringify(api.splitGluedPhotoPathLine(glued)));
  const a = api.analyzePhotoPaths(glued + '\n"R:\\x\\EA\\IMG_1639.JPG""R:\\x\\SQ\\SQ-001_Crown.JPG"');
  assert(a.photoCount === 3, 'parsed files ' + a.photoCount);
  assert(a.unparsed.length === 1 && /IMG_1639/.test(a.unparsed[0]), JSON.stringify(a.unparsed));
  assert(api.splitGluedPhotoPathLine('"R:\\x\\TQ-001.JPG"').length === 1);
});

test('full pasted list: TQ, EA, SQ parsed, IMG unparsed, trees grouped', () => {
  if (!fs.existsSync(PASTE)) { console.log('skip pasted list'); return; }
  const a = api.analyzePhotoPaths(fs.readFileSync(PASTE, 'utf8'));
  assert(a.photoCount === 150, 'photoCount ' + a.photoCount);
  assert(a.unparsed.length === 17 && a.unparsed.every(u => /IMG_\d+/.test(u)), JSON.stringify(a.unparsed));
  const row = item => a.rows.find(r => r.item === item);
  assert(row('Wound on branch').nos.includes('SQ-007') && row('Wound on branch').nos.includes('SQ-001'), JSON.stringify(row('Wound on branch')));
  assert(!a.rows.some(r => /close up/i.test(r.item)), 'close up not a remark');
  assert(!a.rows.some(r => r.item === 'Crown'), 'Crown not a remark');
  assert(row('Mino wound on trunk') && row('Mino wound on trunk').photos === 2, 'typo kept');
  const sq7 = a.treeItems.find(t => t.no === 'SQ-007');
  assert(sq7 && sq7.items.filter(x => x === 'Wound on branch').length === 2, JSON.stringify(sq7));
  assert(row('Galls on branches').nos[0] === 'TQ-001');
  assert(row('Abnormal bark crack on trunk').nos[0] === 'EA-312');
});

console.log('passed ' + passed + ' tests');
