'use strict';
// Recommendation wordings "remove of defective branch" and "broken branch" count as pruning (t77u).
const fs = require('fs');
const path = require('path');
const vm = require('vm');
const { execFileSync } = require('child_process');

const HTML = path.join(__dirname, 'index.html');
const ATTACHED = '/home/box/agent-data/agents/47c7fdb5-d144-4e20-acd7-2dfed4513e96/attachments/f0d684b47a305aab3db37fc7e84f110d44a9a3491a2131e863f68ca6c8b12332.xlsx';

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
    id, value: '', innerHTML: '', textContent: '', style: {}, files: [],
    classList: { add() {}, remove() {}, contains() { return false; } },
    addEventListener() {}, click() {}, querySelector() { return null; }, querySelectorAll() { return []; }
  }, extras || {});
}
const html = fs.readFileSync(HTML, 'utf8');
const els = {};
const radios = [
  Object.assign(makeEl('deadU'), { name: 'dead', value: 'Unidentified', checked: true }),
  Object.assign(makeEl('modeC'), { name: 'mode', value: 'construction', checked: false }),
  Object.assign(makeEl('modeP'), { name: 'mode', value: 'private', checked: true }),
  Object.assign(makeEl('f1cur'), { name: 'form1a', value: 'current', checked: true }),
  Object.assign(makeEl('f1dead'), { name: 'form1a', value: 'dead', checked: false }),
  Object.assign(makeEl('f1tri'), { name: 'form1a', value: 'triage', checked: false })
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
  querySelectorAll(sel) { const q = String(sel); return radios.filter(r => q.includes('name=' + r.name)); },
  querySelector(sel) { const q = String(sel); return radios.find(r => q.includes('name=' + r.name) && r.checked) || null; },
  addEventListener() {},
  createElement() { return makeEl('x'); }
};
let XLSX = {};
try { XLSX = require('/tmp/xlsxmod/xlsx.full.min.js'); } catch (e) { try { XLSX = require('xlsx'); } catch (e2) {} }
const sandbox = {
  document, console, setTimeout, clearTimeout,
  Number, String, Array, Map, Set, Object, Math, JSON,
  parseInt, parseFloat, isNaN, Infinity, Date, RegExp, Error, Uint8Array, TextEncoder,
  Blob: function () {}, FileReader: FR, XLSX,
  URL: { createObjectURL() { return ''; }, revokeObjectURL() {} }, alert() {}
};
sandbox.window = sandbox; sandbox.globalThis = sandbox; sandbox.self = sandbox;
vm.createContext(sandbox);
vm.runInContext(extractInlineScript(html) + `
globalThis.__API = {
  run, buildRecommendationSummary, remedialFormLabel, remedialEnglish,
  recommendationHasTreeRemoval, selectedForm1AChoice, splitFormABDeadOnly,
  get last() { return lastReportData; }
};
`, sandbox);
const api = sandbox.__API;

let passed = 0;
function assert(cond, msg) { if (!cond) throw new Error(msg); }
function test(name, fn) { fn(); passed++; console.log('ok  ' + name); }
function ficus(no, extra) {
  return Object.assign({ no, sci: 'Ficus microcarpa', chi: '細葉榕', remarks: '', rec: 'N.A.', triage: '' }, extra || {});
}
const SP = 'Structural Pruning 結構修剪 ';
const others = sum => sum.otherGroups.map(g => g.label + ' (' + g.nos + ')');

test('remove of defective branch / removal of defective branch is pruning', () => {
  ['remove of defective branch', 'removal of defective branch', 'Removal of defective branch'].forEach(rec => {
    const sum = api.buildRecommendationSummary([ficus('D1', { rec })]);
    assert(sum.pruneIds.join(',') === 'D1', rec + ' pruning ' + sum.pruneIds);
    assert(sum.otherGroups.length === 0, rec + ' other ' + JSON.stringify(others(sum)));
    assert(sum.removalIds.length === 0, rec + ' not tree removal');
    assert(api.remedialFormLabel(rec) === SP, rec + ' label ' + api.remedialFormLabel(rec));
  });
});

test('Remove broken branch / broken branch recommendation is pruning and not Other', () => {
  ['Remove broken branch', 'remove broken branch', 'Removal of broken branch', 'Removal of broken branches',
   'remove of broken branch', 'broken branch', 'Broken branches.', 'Remove the broken branch'].forEach(rec => {
    const sum = api.buildRecommendationSummary([ficus('B1', { rec })]);
    assert(sum.pruneIds.join(',') === 'B1', rec + ' pruning ' + sum.pruneIds);
    assert(sum.otherGroups.length === 0, rec + ' other ' + JSON.stringify(others(sum)));
    assert(sum.removalIds.length === 0, rec + ' not tree removal');
    assert(api.remedialFormLabel(rec) === SP, rec + ' label ' + JSON.stringify(api.remedialFormLabel(rec)));
    assert(api.remedialEnglish(rec) === 'Structural Pruning', rec + ' english ' + api.remedialEnglish(rec));
  });
  const combo = api.buildRecommendationSummary([ficus('EQ-011', { rec: 'Crown reduction, Remove broken branch' })]);
  assert(combo.pruneIds.join(',') === 'EQ-011', 'combo pruning');
  assert(combo.otherGroups.length === 0, 'combo other ' + JSON.stringify(others(combo)));
  // Combined with Crown reduction: keep the existing official Crown reduction label, not Others.
  assert(api.remedialFormLabel('Crown reduction, Remove broken branch') === 'Crown reduction 縮減樹冠',
    api.remedialFormLabel('Crown reduction, Remove broken branch'));
  // Combined with a non-pruning leftover stays Others and keeps the written text.
  assert(api.remedialFormLabel('Remove broken branch, Keep monitoring') === 'Others 其他: Remove broken branch, Keep monitoring',
    api.remedialFormLabel('Remove broken branch, Keep monitoring'));
});

test('Remarks "Broken branch" alone does not count as pruning', () => {
  const sum = api.buildRecommendationSummary([
    ficus('K1', { remarks: 'Broken branch', rec: 'N.A.' }),
    ficus('K2', { remarks: 'Broken branch, Broken branches', rec: '' }),
    ficus('K3', { remarks: 'Remove broken branch', rec: 'Re-inspection in 6 months' })
  ]);
  assert(sum.pruneIds.length === 0, 'remarks pruning ' + sum.pruneIds);
  assert(sum.otherGroups.length === 0, JSON.stringify(others(sum)));
  assert(sum.reinspectIds.join(',') === 'K3', 'reinspect ' + sum.reinspectIds);
});

test('Removal of objects from trunk base and Loosen the tightened guying stay Other', () => {
  const sum = api.buildRecommendationSummary([
    ficus('SQ-030', { rec: 'Removal of objects from trunk base' }),
    ficus('EQ-055', { rec: 'Loosen the tightened guying' }),
    ficus('I1', { rec: 'remove ivy' })
  ]);
  assert(sum.pruneIds.length === 0, 'prune ' + sum.pruneIds);
  assert(others(sum).join('; ') === 'Loosen the tightened guying (EQ-055); Removal of objects from trunk base (SQ-030); remove ivy (I1)', others(sum).join('; '));
  assert(api.remedialFormLabel('Removal of objects from trunk base') === 'Others 其他: Removal of objects from trunk base');
});

test('Tree removal stays removal', () => {
  ['Tree removal', 'Removal', 'fell'].forEach(rec => {
    const sum = api.buildRecommendationSummary([ficus('R1', { rec })]);
    assert(sum.pruneIds.length === 0 && sum.removalIds.join(',') === 'R1', rec);
    assert(api.remedialFormLabel(rec) === 'Removal 移除', rec + ' ' + api.remedialFormLabel(rec));
  });
});

test('Form 1 Part A choice is still present', () => {
  ['current', 'dead', 'triage'].forEach(v => {
    assert(new RegExp('name="form1a"[^>]*value="' + v + '"|value="' + v + '"[^>]*name="form1a"').test(html), 'radio ' + v);
  });
  assert(api.selectedForm1AChoice() === 'current', 'default ' + api.selectedForm1AChoice());
  assert(typeof api.splitFormABDeadOnly === 'function', 'dead-only split');
});

test('attached schedule: Section 6 pruning 21, Other without Remove broken branch, EQ-011 Crown reduction', () => {
  if (!fs.existsSync(ATTACHED) || !XLSX.read) { console.log('skip attached workbook'); return; }
  api.run({ _buf: fs.readFileSync(ATTACHED), name: 'attached.xlsx' });
  const rep = api.last;
  assert(rep && rep.mode === 'private', 'mode ' + (rep && rep.mode));
  const prune = rep.recSummary.find(r => r.label === 'Pruning (unique, no duplicate tree no.)');
  assert(prune.n === 21 && prune.nos.split(', ').includes('EQ-011'), 'prune ' + prune.n + ' ' + prune.nos);
  const removal = rep.recSummary.find(r => r.label === 'Tree removal');
  assert(removal.nos === 'TQ-004, EQ-030, EQ-076', 'removal ' + removal.nos);
  const named = ['Pruning (unique, no duplicate tree no.)', 'Tree removal', 'Re-inspection', 'Keep monitoring',
    'Pest control / mistletoe', 'Form 2 Assessment', 'Installation of supporting system'];
  const other = rep.recSummary.filter(r => !named.includes(r.label)).map(r => r.label + ' (' + r.nos + ')');
  assert(other.join('; ') === 'Loosen the tightened guying (EQ-055); Removal of objects from trunk base (SQ-030)', other.join('; '));
  assert(!/Remove broken branch/.test(rep.section6Intro), rep.section6Intro);
  const eq = (rep.formAView || []).find(t => t.no === 'EQ-011');
  assert(eq && eq.rec === 'Crown reduction 縮減樹冠', 'EQ-011 ' + JSON.stringify(eq && eq.rec));
  assert(rep.form1AChoice === 'current', 'form1AChoice ' + rep.form1AChoice);
});

console.log('passed ' + passed + ' tests');
