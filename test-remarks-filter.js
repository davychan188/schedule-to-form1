'use strict';

const fs = require('fs');
const path = require('path');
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
  if (!last) throw new Error('No inline script');
  return last;
}

function makeEl(id) {
  return {
    id, value: '', innerHTML: '', textContent: '',
    classList: { add() {}, remove() {}, contains() { return false; }, toggle() {} },
    style: {}, addEventListener() {}, querySelector() { return null; }, querySelectorAll() { return []; }
  };
}

function loadApi() {
  const script = extractInlineScript(fs.readFileSync(HTML, 'utf8'));
  const extracted = path.join(require('os').tmpdir(), 'stf-remarks-filter.js');
  fs.writeFileSync(extracted, script);
  execFileSync(process.execPath, ['--check', extracted], { stdio: 'pipe' });
  const els = {};
  const document = {
    getElementById(id) { if (!els[id]) els[id] = makeEl(id); return els[id]; },
    querySelectorAll() { return []; },
    querySelector() { return null; },
    addEventListener() {}
  };
  const sandbox = { document, console, setTimeout, clearTimeout, XLSX: {} };
  sandbox.window = sandbox;
  sandbox.globalThis = sandbox;
  vm.createContext(sandbox);
  vm.runInContext(script + `
    globalThis.__API = {
      filterRemarkRowsBySelection,
      remarkItemSelected,
      remarkFilterMatchesQuery,
      remarksFilterControlHtml,
      photoRemarksHtml,
      analyzePhotoPaths
    };
  `, sandbox);
  return sandbox.__API;
}

function assert(cond, msg) { if (!cond) throw new Error(msg); }
let passed = 0;
function test(name, fn) { fn(); passed++; console.log('ok  ' + name); }

const api = loadApi();

test('no selection means every distinct wording stays visible', () => {
  const rows = [{ item: 'Leaning' }, { item: 'leaning' }, { item: 'Slightly leaning' }];
  assert(api.filterRemarkRowsBySelection(rows, null).length === 3);
});

test('checkbox selection keeps only the exact wordings ticked', () => {
  const rows = [{ item: 'Leaning' }, { item: 'leaning' }, { item: 'Slightly leaning' }];
  const selected = new Set(['Leaning']);
  const got = api.filterRemarkRowsBySelection(rows, selected).map(r => r.item);
  assert(JSON.stringify(got) === JSON.stringify(['Leaning']), JSON.stringify(got));
});

test('clearing every checkbox hides all wording rows', () => {
  const rows = [{ item: 'Leaning' }, { item: 'Wound on trunk' }];
  assert(api.filterRemarkRowsBySelection(rows, new Set()).length === 0);
});

test('search narrows the checkbox list by substring and does not merge variants', () => {
  assert(api.remarkFilterMatchesQuery('Slightly leaning', 'lean'));
  assert(api.remarkFilterMatchesQuery('Leaning', 'LEAN'));
  assert(!api.remarkFilterMatchesQuery('Wound on trunk', 'lean'));
  const rows = [{ item: 'Leaning' }, { item: 'leaning' }];
  const visible = rows.filter(r => api.remarkFilterMatchesQuery(r.item, 'lean')).map(r => r.item);
  assert(visible.length === 2, 'both spellings remain separate options');
});

test('filter control is a checkbox list on the Remarks wording header', () => {
  const html = api.remarksFilterControlHtml('schedule', [
    { item: 'Leaning' },
    { item: 'Co-dominant branches' }
  ]);
  assert(html.includes('篩選 ▾'), html);
  assert(html.includes('全選') && html.includes('清除'), html);
  assert((html.match(/type="checkbox"/g) || []).length === 2, html);
  assert(html.includes('value="Leaning"'), html);
  assert(html.includes('value="Co-dominant branches"'), html);
});

test('photo remarks table includes the same wording filter', () => {
  const analysis = api.analyzePhotoPaths('"R:\\Photos\\T3_Wound on trunk (1).JPG"\n"R:\\Photos\\AT-0351_Crown.jpg"\n"R:\\Photos\\T4_Leaning.jpg"');
  const html = api.photoRemarksHtml(analysis);
  assert(html.includes('data-remarks-table="photo"'), html.slice(0, 500));
  assert(html.includes('data-remarks-toggle="photo"'), 'photo filter button');
  assert(html.includes('Wound on trunk'), html);
});

console.log('passed ' + passed + ' tests');
