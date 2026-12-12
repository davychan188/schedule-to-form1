'use strict';

const fs = require('fs');
const path = require('path');
const os = require('os');
const vm = require('vm');
const { execFileSync } = require('child_process');

const ROOT = __dirname;
const HTML = path.join(ROOT, 'index.html');
const extractedPath = path.join(os.tmpdir(), 'schedule-to-form1-form1-private-script.js');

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
    id,
    value: '',
    classList: { add() {}, remove() {}, contains() { return false; } },
    style: {},
    files: [],
    innerHTML: '',
    onclick: null,
    addEventListener() {},
    click() {},
    querySelector() { return null; },
    querySelectorAll() { return [] }
  }, extras || {});
}

function loadApi() {
  const html = fs.readFileSync(HTML, 'utf8');
  const script = extractInlineScript(html);
  fs.writeFileSync(extractedPath, script);
  execFileSync(process.execPath, ['--check', extractedPath], { stdio: 'pipe' });

  const els = {
    drop: makeEl('drop'),
    file: makeEl('file'),
    photoPathsBox: makeEl('photoPathsBox'),
    photoPaths: makeEl('photoPaths'),
    photoRemarksOut: makeEl('photoRemarksOut'),
    similarDefectOut: makeEl('similarDefectOut'),
    out: makeEl('out'),
    project: makeEl('project'),
    extraGroups: makeEl('extraGroups')
  };
  const radios = [
    Object.assign(makeEl('deadU'), { name: 'dead', value: 'Unidentified', checked: true }),
    Object.assign(makeEl('deadD'), { name: 'dead', value: 'Dead tree', checked: false }),
    Object.assign(makeEl('modeC'), { name: 'mode', value: 'construction', checked: true }),
    Object.assign(makeEl('modeP'), { name: 'mode', value: 'private', checked: false })
  ];
  const document = {
    getElementById(id) { return els[id] || makeEl(id); },
    querySelectorAll(sel) {
      if (String(sel).includes('name=dead') || String(sel).includes('name=mode')) return radios;
      return [];
    },
    querySelector() { return radios[0]; }
  };
  const sandbox = {
    document, console, setTimeout, clearTimeout,
    Number, String, Array, Map, Set, Object, Math, JSON,
    parseInt, parseFloat, isNaN, Infinity, Date, RegExp, Error, Uint8Array, TextEncoder,
    Blob: function () {}, FileReader: function () {}, XLSX: {}
  };
  sandbox.window = sandbox;
  sandbox.globalThis = sandbox;
  sandbox.self = sandbox;
  vm.createContext(sandbox);
  vm.runInContext(script + `
    globalThis.__API = {
      isRemoved,
      isDeadSpecies,
      isNonSpeciesRow,
      isItalicSci,
      countIdentifiedSpecies,
      treeStatusLabel,
      overallCondition,
      conditionLabel,
      conditionEnglish,
      triageLabel,
      triageEnglish,
      triageColourToken,
      triageSeverity,
      isDeadTreeForTriage,
      meetsPrivateYellowSize,
      assignPrivateTriage,
      applyModeTriage,
      numVal,
      recommendationHasTreeRemoval,
      recItemIsTreeRemoval,
      buildRecommendationSummary,
      recommendationIsDefectivePartPruning,
      recItemIsDefectivePartPruning,
      splitFormABOfficial,
      splitFormABByTreeRemoval,
      excelForm1FromActive,
      reportActiveTrees,
      remedialEnglish,
      remedialFormLabel,
      formARows,
      formBGroups,
      formPasteSheets,
      formOfficialPasteSheets,
      officialPasteSheetPair,
      officialPasteABLayout,
      officialPasteABSheet,
      officialPasteNoteRows,
      FORM_OFFICIAL_PASTE_A_COLS,
      FORM_OFFICIAL_PASTE_B_COLS,
      FORM_OFFICIAL_PASTE_AB_NAME,
      FORM_OFFICIAL_AB_LEAD,
      formZoneReports,
      formZonesOf,
      zoneGroupKey,
      zoneDisplayLabel,
      compareZoneKeys,
      zoneShortCode,
      form1ZoneReviewSheetName,
      form1ZonePasteSheetName,
      form1TablesHtml,
      form1ZonesHtml,
      form1ReviewSheets,
      FORM1_BLANK_ZONE_LABEL,
      FORM1_ZONES_SECTION_TITLE,
      officialTableBSpecies,
      officialPasteARow,
      officialPasteBRow,
      officialMergesA,
      officialMergesB,
      formOptionalId,
      officialCondition,
      FORM_OFFICIAL_PASTE_A_NAME,
      FORM_OFFICIAL_PASTE_B_NAME,
      FORM_OFFICIAL_PASTE_NOTE_NAME,
      formSpeciesText,
      formDatePadded,
      form1TitleLine,
      form1TitleHtml,
      form1SubtotalA,
      form1SubtotalB,
      form1TotalAB,
      form1SpeciesRuns,
      FORM1_TABLE_A_TITLE,
      FORM1_TABLE_B_TITLE,
      FORM1_SUBTOTAL_A_LABEL,
      FORM1_SUBTOTAL_B_LABEL,
      FORM1_TOTAL_AB_LABEL,
      FORM1_TABLE_A_HEADERS,
      FORM1_TABLE_B_HEADERS,
      REMEDIAL_FORM_LABELS,
      buildPrivateDocx,
      buildPrivateXlsx,
      buildXlsx,
      sciSpan
    };
  `, sandbox);
  return { api: sandbox.__API, els };
}

function assert(cond, msg) {
  if (!cond) throw new Error(msg);
}

function tree(no, sci, chi, extra) {
  return Object.assign({
    no, sci, chi, remarks: '', rec: '', triage: '', zone: '', source: '',
    dbh: '', ht: '', spread: '', health: '', struct: '', complete: '', status: ''
  }, extra || {});
}

function splitFormAB(active) {
  const formA = active.filter(t => /yellow|orange|red|black/i.test(t.triage) || (t.rec && !/^(n\.?a\.?|-|no mitigation)/i.test(t.rec)));
  const formB = active.filter(t => !formA.includes(t));
  return { formA, formB };
}

function cellMap(xml) {
  const map = {};
  const re = /<c r="([A-Z]+)(\d+)"[^>]*>(?:<v>([^<]*)<\/v>|<is><t(?: xml:space="preserve")?>([^<]*)<\/t><\/is>)?<\/c>/g;
  let m;
  while ((m = re.exec(xml))) {
    map[m[1] + m[2]] = m[3] != null && m[3] !== undefined && m[0].includes('<v>') ? m[3] : (m[4] || '');
  }
  return map;
}

function sheetPathByName(xlsx, name) {
  const wb = unzipEntry(xlsx, 'xl/workbook.xml');
  const re = /<sheet name="([^"]+)"[^>]*r:id="rId(\d+)"/g;
  let m;
  while ((m = re.exec(wb))) {
    if (m[1] === name) return 'xl/worksheets/sheet' + m[2] + '.xml';
  }
  throw new Error('Sheet not found: ' + name + ' in ' + wb);
}
function unzipEntry(bytes, innerPath) {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'form1-xlsx-'));
  const file = path.join(dir, 'out.xlsx');
  fs.writeFileSync(file, Buffer.from(bytes));
  const out = execFileSync('python3', ['-c',
    'import sys,zipfile; z=zipfile.ZipFile(sys.argv[1]); sys.stdout.write(z.read(sys.argv[2]).decode("utf-8"))',
    file, innerPath
  ], { encoding: 'utf8' });
  fs.rmSync(dir, { recursive: true, force: true });
  return out;
}

const { api } = loadApi();
let passed = 0;
function test(name, fn) {
  fn();
  passed++;
  console.log('ok  ' + name);
}

const ficus = (no, extra) => tree(no, 'Ficus microcarpa', '細葉榕', extra);
const deadTree = (no, extra) => tree(no, 'Dead tree', '死樹', extra);
const unidentified = (no, extra) => tree(no, 'Unidentified', 'Unidentified', extra);

test('Table A includes triage, remedial, and Form 2 — not removal-only', () => {
  const active = [
    ficus('T1', { triage: 'Yellow', rec: 'N.A.', ht: '4', dbh: '200' }),
    ficus('T2', { triage: 'Orange', rec: '', ht: '5', dbh: '220' }),
    ficus('T3', { triage: 'Red', rec: 'Crown cleaning', ht: '6', dbh: '240' }),
    ficus('T4', { triage: 'Black', rec: 'Tree removal', ht: '3', dbh: '180' }),
    ficus('T5', { triage: 'N.A.', rec: 'Crown reduction', ht: '4', dbh: '160' }),
    ficus('T6', { triage: '', rec: 'Form 2 Assessment', ht: '5', dbh: '170' }),
    ficus('T7', { triage: 'N.A.', rec: 'Structural Pruning', ht: '4', dbh: '150' }),
    ficus('T8', { triage: '', rec: '', ht: '4', dbh: '140' }),
    ficus('T9', { triage: 'N.A.', rec: 'no mitigation', ht: '4', dbh: '140' })
  ];
  const { formA, formB } = splitFormAB(active);
  const nosA = formA.map(t => t.no).sort();
  assert(nosA.join(',') === 'T1,T2,T3,T4,T5,T6,T7', 'Table A nos ' + nosA.join(','));
  assert(formB.map(t => t.no).sort().join(',') === 'T8,T9', 'Table B should be the non-triage / no-action trees');
  assert(formA.length + formB.length === active.length, 'A+B must equal active');
  assert(formA.some(t => /Form 2/i.test(t.rec)), 'Form 2 must stay in Table A');
  assert(formA.some(t => /Crown reduction/i.test(t.rec)), 'pruning must stay in Table A');
  assert(formA.filter(t => /Yellow|Orange|Red|Black/i.test(t.triage)).length === 4, 'all triage colours in A');
});

test('Tree Status uses official size rule, not triage colour, and keeps OVT / Stonewall', () => {
  assert(api.treeStatusLabel(ficus('T061', { dbh: '140', ht: '9', triage: 'Yellow' })) === 'Large Tree 大樹', 'T061 height 9');
  assert(api.treeStatusLabel(ficus('T068', { dbh: '180', ht: '2', triage: 'N.A.' })) === 'Other Trees 其他樹木', 'T068');
  assert(api.treeStatusLabel(ficus('T115', { dbh: '280', ht: '7.5', triage: 'Yellow' })) === 'Other Trees 其他樹木', 'T115 must not become Large just because triage is Yellow');
  assert(api.treeStatusLabel(ficus('T500', { dbh: '500', ht: '8', triage: '' })) === 'Large Tree 大樹', 'DBH 500');
  assert(api.treeStatusLabel(ficus('T499', { dbh: '499', ht: '8.9' })) === 'Other Trees 其他樹木', 'just under both thresholds');
  assert(api.treeStatusLabel(ficus('TOVT', { dbh: '200', ht: '4', status: 'OVT', triage: 'Yellow' })) === 'OVT 古樹名木');
  assert(api.treeStatusLabel(ficus('TSW', { dbh: '200', ht: '4', remarks: 'Stonewall tree' })) === 'Stonewall Tree 石牆樹');
  assert(api.treeStatusLabel(ficus('T古', { dbh: '100', ht: '3', remarks: '古樹名木' })) === 'OVT 古樹名木');
  const row = api.formARows([ficus('T115', { dbh: '280', ht: '7.5', triage: 'Yellow', rec: 'N.A.' })])[0];
  assert(row.status === 'Other Trees 其他樹木', row.status);
  assert(row.triage === 'Yellow 黃', row.triage);
});

test('display labels are official bilingual (十分差 not 極差; Removal 移除)', () => {
  const rows = api.formARows([
    ficus('T1', { health: 'Very Poor', struct: 'Poor', triage: 'Yellow', rec: 'Tree removal', complete: '2025-6-30', dbh: '140', ht: '9' }),
    ficus('T2', { health: 'Fair', struct: 'Very Poor', triage: 'N.A.', rec: 'Crown cleaning', complete: '5/7/2025', dbh: '180', ht: '2' }),
    ficus('T3', { health: 'Dead', struct: 'Poor', triage: 'Black', rec: 'Form 2 Assessment', complete: '1/1/2026', dbh: '150', ht: '3' }),
    ficus('T4', { health: 'Normal', struct: 'Fair', triage: 'Orange', rec: 'Crown thinning 樹冠疎理', dbh: '200', ht: '4' }),
    ficus('T5', { health: 'Poor', struct: 'Fair', triage: 'Red', rec: 'Keep monitoring', dbh: '210', ht: '5' })
  ]);
  assert(rows[0].condition === 'Very Poor 十分差', rows[0].condition);
  assert(!/極差/.test(rows.map(r => r.condition).join(' ')), 'must not use the Python typo 極差');
  assert(rows[0].rec === 'Removal 移除', rows[0].rec);
  assert(rows[1].rec === 'Crown cleaning 清理樹冠', rows[1].rec);
  assert(rows[2].rec === 'Form 2 Assessment 表格2評估', rows[2].rec);
  assert(rows[2].condition === 'Dead Tree 死樹', rows[2].condition);
  assert(rows[3].rec === 'Crown thinning 樹冠疏理', rows[3].rec);
  assert(rows[4].rec === 'Others 其他: Keep monitoring', rows[4].rec);
  assert(rows[0].date === '30/06/2025', 'padded date ' + rows[0].date);
  assert(rows[1].date === '05/07/2025', rows[1].date);
  assert(rows[0].species === 'Ficus microcarpa細葉榕', rows[0].species);
  assert(api.conditionLabel('Very Poor') === 'Very Poor 十分差');
  assert(api.remedialFormLabel('Cabling, bracing or propping') === 'Cabling, bracing or propping 纜索拉纜或支柱');
  assert(api.remedialFormLabel('Pest/ disease control') === 'Pest/ disease control 病蟲害控制');
  assert(api.remedialFormLabel('Structural Pruning') === 'Structural Pruning 結構修剪 ', 'official List!X trailing space');
  assert(api.remedialFormLabel('Structural Pruning 結構修剪') === 'Structural Pruning 結構修剪 ');
  assert(api.remedialFormLabel('Crown cleaning, Crown reduction') === 'Others 其他: Crown cleaning, Crown reduction');
  assert(api.remedialFormLabel('Form 2 assessment, Tree removal') === 'Others 其他: Form 2 assessment, Tree removal');
  assert(api.remedialFormLabel('Re-inspection after 6 months') === 'Others 其他: Re-inspection after 6 months');
  assert(api.remedialFormLabel('Installation of cobra system') === 'Others 其他: Installation of cobra system');
  assert(api.remedialFormLabel('Pest control') === 'Pest/ disease control 病蟲害控制');
  assert(api.remedialFormLabel('-') === '' && api.remedialFormLabel('N.A.') === '' && api.remedialFormLabel('Others 其他:') === '');
  assert(api.remedialFormLabel('Tree removal') === 'Removal 移除');
  assert(api.triageLabel('N.A.') === 'No 無');
  assert(api.form1TitleLine(api.FORM1_TABLE_A_TITLE).includes('Triage Trees and Trees Require Remedial Actions or Form 2 Assessment'));
  assert(api.form1TitleLine(api.FORM1_TABLE_A_TITLE).includes('分流樹木及需要進行緩減措施 / 表格 2 評估的樹木'));
  assert(api.form1TitleLine(api.FORM1_TABLE_B_TITLE).includes('Non-Triage Trees - trees do not need further actions'));
  assert(api.form1TitleLine(api.FORM1_TABLE_B_TITLE).includes('其他樹木（非分流樹木 - 無需進一步行動的樹木）'));
  assert(api.form1SubtotalA(6) === 'Sub-total No. of Trees in Table (A): 6');
  assert(api.form1SubtotalB(119) === 'Sub-total No. of Trees in Table (B): 119');
  assert(api.form1TotalAB(125) === 'Total No. of Trees (A + B) : 125');
  assert(!/極差/.test(api.FORM1_TABLE_A_TITLE + api.form1TitleHtml(api.FORM1_TABLE_A_TITLE)));
});

test('Sheet1 stays headerless English paste with H = overall condition', () => {
  const formA = [
    ficus('T1', {
      chi: '細葉榕', dbh: '140', ht: '9', spread: '2.5',
      health: 'Fair', struct: 'Very Poor', triage: 'Yellow',
      rec: 'Tree removal', complete: '2025-6-30', remarks: 'Severely sparse foliage'
    })
  ];
  const formB = [
    ficus('T8', { ht: '6', health: 'Normal', struct: 'Normal', rec: '', triage: '' }),
    deadTree('T9', { ht: '4', health: 'Dead', struct: 'Poor', rec: '', triage: '' })
  ];
  const sheets = api.formPasteSheets({ formA, formB });
  assert(sheets[0].name === 'Sheet1' && sheets[1].name === 'Sheet2', sheets.map(s => s.name).join(','));
  const s1 = sheets[0].xml;
  const s2 = sheets[1].xml;
  assert(/<dimension ref="A1:M1"\/>/.test(s1), 'Sheet1 headerless A1, 13 cols, 1 data row: ' + s1.slice(0, 300));
  assert(/<dimension ref="A1:E2"\/>/.test(s2), 'Sheet2 headerless 2 groups: ' + s2.slice(0, 300));
  assert(!/Dept\. Tree ID|Tree Species|Scientific Name|Instruction|Form1_Copy_Sheet1/.test(s1 + s2), 'no headers or Python copy-sheet names');
  const c = cellMap(s1);
  assert(c.A1 === 'T1' && c.B1 === 'Ficus microcarpa' && c.C1 === '細葉榕', JSON.stringify(c));
  assert(c.D1 === '140' && c.E1 === '9' && c.F1 === '2.5', JSON.stringify(c));
  assert(c.G1 === 'Fair', 'G is Health English, got ' + c.G1);
  assert(c.H1 === 'Very Poor', 'H must be overall (worst of health/structure), got ' + c.H1);
  assert(c.H1 !== 'Poor' && c.H1 !== 'Fair', 'H must not be structure or health alone');
  assert(c.J1 === 'Yellow', c.J1);
  assert(c.K1 === 'Severely sparse foliage', c.K1);
  assert(c.L1 === 'Tree removal', 'Sheet1 L stays English official key, got ' + c.L1);
  assert(c.L1 !== 'Removal 移除', 'display bilingual label must not leak into paste L');
  assert(c.M1 === '30/06/2025', c.M1);
  const c2 = cellMap(s2);
  const conditions = [c2.E1, c2.E2];
  assert(conditions.includes('Normal') && conditions.includes('Dead'), 'Sheet2 E English: ' + conditions.join(','));
  assert(c2.A1 === 'Dead tree死樹' || c2.A2 === 'Dead tree死樹', JSON.stringify(c2));
});

test('A+B equals active total; Private excludes only exact Removed', () => {
  const trees = [
    ficus('T1', { triage: 'Yellow', rec: 'Crown cleaning', remarks: 'Removed main trunk' }),
    ficus('T2', { triage: '', rec: '', remarks: 'Removed' }),
    ficus('T3', { triage: '', rec: '', remarks: 'removed.' }),
    ficus('T4', { triage: '', rec: '', remarks: 'Duplicate, Removed' }),
    ficus('T5', { triage: '', rec: '', remarks: 'removed in 2026' }),
    ficus('T6', { triage: 'N.A.', rec: '-', remarks: 'Out of LOT' }),
    ficus('T7', { triage: '', rec: '', remarks: 'Construction area' })
  ];
  assert(api.isRemoved(trees[0].remarks) === false, 'Removed main trunk must stay counted');
  assert(api.isRemoved(trees[1].remarks) === true, 'exact Removed');
  assert(api.isRemoved(trees[2].remarks) === true, 'removed.');
  assert(api.isRemoved(trees[3].remarks) === true, 'Removed as a split item');
  assert(api.isRemoved(trees[4].remarks) === false, 'removed in 2026 is not exact Removed');
  assert(api.isRemoved(trees[5].remarks) === false, 'Out of LOT is not Removed');
  assert(api.isRemoved(trees[6].remarks) === false, 'Construction area is not Removed');
  const privateActive = trees.filter(t => !api.isRemoved(t.remarks));
  assert(privateActive.map(t => t.no).join(',') === 'T1,T5,T6,T7', privateActive.map(t => t.no).join(','));
  const { formA, formB } = splitFormAB(privateActive);
  assert(formA.length + formB.length === privateActive.length);
  assert(formA.map(t => t.no).join(',') === 'T1', 'only the triage/remedial tree in A among remaining');
});

test('Dead tree / Unidentified stay in Table B totals but are not a species', () => {
  const active = [
    ficus('T1', { triage: 'Yellow', rec: 'Crown cleaning', ht: '8' }),
    ficus('T2', { triage: '', rec: '', ht: '7' }),
    deadTree('T3', { triage: '', rec: '', ht: '5' }),
    unidentified('T4', { triage: '', rec: '', ht: '4' })
  ];
  const { formA, formB } = splitFormAB(active);
  assert(formA.length + formB.length === 4);
  assert(api.countIdentifiedSpecies(active) === 1);
  const groups = api.formBGroups(formB);
  const qty = groups.reduce((n, g) => n + g.n, 0);
  assert(qty === formB.length, 'B quantity ' + qty);
  assert(groups.filter(g => !g.nonSpecies).length === 1);
  assert(groups.filter(g => g.nonSpecies).length === 2);
  assert(groups.some(g => g.sci === 'Dead tree' && g.n === 1));
  assert(groups.some(g => g.sci === 'Unidentified' && g.n === 1));
  const runsLive = api.form1SpeciesRuns(groups.find(g => g.sci === 'Ficus microcarpa'));
  const runsDead = api.form1SpeciesRuns(groups.find(g => g.sci === 'Dead tree'));
  assert(Array.isArray(runsLive) && runsLive[0].i === true && runsLive[0].text === 'Ficus microcarpa', JSON.stringify(runsLive));
  assert(typeof runsDead === 'string' && runsDead === 'Dead tree死樹', runsDead);
  assert(api.isItalicSci('Ficus microcarpa', '細葉榕'));
  assert(!api.isItalicSci('Dead tree', '死樹'));
  assert(!api.isItalicSci('Unidentified', 'Unidentified'));
});

test('Private Word and Excel Form 1 sheets use the official titles and labels', () => {
  const formA = [ficus('T061', {
    dbh: '140', ht: '9', spread: '2.5', health: 'Very Poor', struct: 'Poor',
    triage: 'Yellow', rec: 'Tree removal', complete: '30/6/2025', zone: 'A'
  })];
  const formB = [
    ficus('T068', { dbh: '180', ht: '2', health: 'Fair', struct: 'Fair' }),
    deadTree('T107', { dbh: '140', ht: '2.5', health: 'Dead', struct: 'Poor' })
  ];
  const { formA: a, formB: b } = splitFormAB(formA.concat(formB));
  assert(a.length === 1 && b.length === 2, 'population');
  const formAView = api.formARows(formA);
  const formBView = api.formBGroups(formB);
  const rep = { mode: 'private', project: 'Test', monthYear: 'June 2025', section5Intro: '', section6Intro: '', species: [], total: 3, triageRows: [], recSummary: [], recTable1: [], recDetails: [], formA, formB, formAView, formBView };
  const xlsx = api.buildPrivateXlsx(rep);
  const wb = unzipEntry(xlsx, 'xl/workbook.xml');
  assert(/<sheet name="Form 1 A"/.test(wb) && /<sheet name="Form 1 B"/.test(wb), wb);
  assert(/<sheet name="Sheet1"/.test(wb) && /<sheet name="Sheet2"/.test(wb), wb);
  assert(!/Form1_Copy_Sheet1/.test(wb), wb);
  const xmlA = unzipEntry(xlsx, sheetPathByName(xlsx, 'Form 1 A'));
  const xmlB = unzipEntry(xlsx, sheetPathByName(xlsx, 'Form 1 B'));
  const xmlS1 = unzipEntry(xlsx, sheetPathByName(xlsx, 'Sheet1'));
  const xmlS2 = unzipEntry(xlsx, sheetPathByName(xlsx, 'Sheet2'));
  const titleA = api.form1TitleLine(api.FORM1_TABLE_A_TITLE);
  const titleB = api.form1TitleLine(api.FORM1_TABLE_B_TITLE);
  assert(xmlA.includes(titleA), xmlA.slice(0, 500));
  assert(xmlB.includes(titleB), xmlB.slice(0, 500));
  assert(xmlA.includes('Sub-total No. of Trees in Table (A): 1'), xmlA);
  assert(xmlB.includes('Sub-total No. of Trees in Table (B): 2'), xmlB);
  assert(xmlA.includes('Total No. of Trees (A + B) : 3'), xmlA);
  assert(xmlB.includes('Total No. of Trees (A + B) : 3'), xmlB);
  assert(xmlA.includes('Removal 移除') && xmlA.includes('Very Poor 十分差') && xmlA.includes('Large Tree 大樹'), xmlA);
  assert(!/極差/.test(xmlA), 'no typo 極差');
  assert(/<dimension ref="A1:M1"\/>/.test(xmlS1), xmlS1.slice(0, 200));
  const paste = cellMap(xmlS1);
  assert(paste.A1 === 'T061' && paste.H1 === 'Very Poor' && paste.L1 === 'Tree removal' && paste.M1 === '30/06/2025', JSON.stringify(paste));
  assert(!/Tree No|Dept\. Tree ID/.test(xmlS1 + xmlS2), 'paste sheets stay headerless');

  const docx = api.buildPrivateDocx(rep);
  const docDir = fs.mkdtempSync(path.join(os.tmpdir(), 'form1-docx-'));
  const docFile = path.join(docDir, 'out.docx');
  fs.writeFileSync(docFile, Buffer.from(docx));
  const docXml = execFileSync('python3', ['-c',
    'import sys,zipfile; z=zipfile.ZipFile(sys.argv[1]); sys.stdout.write(z.read("word/document.xml").decode("utf-8"))',
    docFile
  ], { encoding: 'utf8' });
  fs.rmSync(docDir, { recursive: true, force: true });
  assert(docXml.includes('Triage Trees and Trees Require Remedial Actions or Form 2 Assessment'), docXml.slice(0, 500));
  assert(docXml.includes('分流樹木及需要進行緩減措施 / 表格 2 評估的樹木'), 'missing official A Chinese title');
  assert(docXml.includes('Non-Triage Trees - trees do not need further actions'), 'missing official B title');
  assert(docXml.includes('其他樹木（非分流樹木 - 無需進一步行動的樹木）'), 'missing official B Chinese title');
  assert(docXml.includes('Sub-total No. of Trees in Table (A): 1'));
  assert(docXml.includes('Sub-total No. of Trees in Table (B): 2'));
  assert(docXml.includes('Total No. of Trees (A + B) : 3'));
  assert(docXml.includes('Removal 移除') && docXml.includes('Very Poor 十分差'));
  assert(!/極差/.test(docXml));
  const liveRun = docXml.match(/<w:r>(?:<w:rPr>[\s\S]*?<\/w:rPr>)?<w:t xml:space="preserve">Ficus microcarpa<\/w:t><\/w:r>/);
  assert(liveRun && /<w:i\/>/.test(liveRun[0]), liveRun && liveRun[0]);
  const deadRun = docXml.match(/<w:r>(?:<w:rPr>[\s\S]*?<\/w:rPr>)?<w:t xml:space="preserve">Dead tree死樹<\/w:t><\/w:r>/);
  assert(deadRun && !/<w:i\/>/.test(deadRun[0]), deadRun && deadRun[0]);
  assert(docXml.includes('Dead tree死樹'), 'Table B should concat Dead tree without a space');
});

test('Construction Excel still has headerless Sheet1/Sheet2 and no Private Form 1 body change hook', () => {
  const formA = [ficus('T1', { triage: 'Yellow', rec: 'Crown cleaning', health: 'Fair', struct: 'Fair', dbh: '200', ht: '10', complete: '1/2/2026' })];
  const formB = [ficus('T2', { ht: '6', health: 'Normal', struct: 'Normal' })];
  const sheets = api.formPasteSheets({ formA, formB });
  assert(sheets[0].name === 'Sheet1' && sheets[1].name === 'Sheet2');
  const c = cellMap(sheets[0].xml);
  assert(c.L1 === 'Crown cleaning' && c.H1 === 'Fair' && c.M1 === '01/02/2026', JSON.stringify(c));
});


test('Official Sep 2025 paste sheets align to Form!C42 / Form!C51 and stay data-only', () => {
  const formA = [ficus('T061', {
    dbh: '140', ht: '9', spread: '2.5', health: 'Very Poor', struct: 'Poor',
    triage: 'Yellow', rec: 'Tree removal', complete: '28/2/2027', zone: 'A',
    tmcp: '', x: '832000.125', y: '816000.5'
  })];
  const formB = [
    ficus('T068', { dbh: '180', ht: '2', health: 'Fair', struct: 'Fair' }),
    deadTree('T107', { dbh: '140', ht: '2.5', health: 'Dead', struct: 'Poor' }),
    tree('--1', '--', '', { ht: '', health: '', struct: '', rec: '', triage: '' }),
    tree('--2', '--', '--', { rec: '', triage: '' }),
    unidentified('T200', { ht: '3', health: 'Dead', struct: 'Poor' })
  ];
  const formAView = api.formARows(formA);
  const formBView = api.formBGroups(formB);
  const sheets = api.formOfficialPasteSheets({ formA, formB, formAView, formBView });
  assert(sheets[0].name === api.FORM_OFFICIAL_PASTE_NOTE_NAME, sheets.map(s => s.name).join(','));
  assert(sheets[1].name === api.FORM_OFFICIAL_PASTE_A_NAME);
  assert(sheets[2].name === api.FORM_OFFICIAL_PASTE_B_NAME);
  const xmlA = sheets[1].xml;
  const xmlB = sheets[2].xml;
  assert(/<dimension ref="A1:Y1"\/>/.test(xmlA), 'Table A paste is A-Y (25 cols) from row 1: ' + xmlA.slice(0, 300));
  assert(/<mergeCell ref="E1:G1"\/>/.test(xmlA) && /<mergeCell ref="J1:K1"\/>/.test(xmlA), xmlA);
  assert(/<mergeCell ref="N1:O1"\/>/.test(xmlA) && /<mergeCell ref="Q1:R1"\/>/.test(xmlA) && /<mergeCell ref="S1:U1"\/>/.test(xmlA), xmlA);
  assert(!/Dept\. Tree ID|Tree Species|Sub-total|Zone/.test(xmlA), 'copy range must be data-only');
  const a = cellMap(xmlA);
  assert(!a.A1 && !a.B1, 'A/B stay empty so paste can start at A42 or C42, got ' + JSON.stringify(a));
  assert(!a.C1, 'TMCP blank when schedule has no TMCP id, got ' + a.C1);
  assert(a.D1 === 'T061', 'Tree No must go in D (Dept. Tree ID), got ' + a.D1);
  assert(a.E1 === 'Ficus microcarpa細葉榕', a.E1);
  assert(!a.F1 && !a.G1 && !a.H1 && !a.K1 && !a.O1 && !a.R1, 'merge tails empty: ' + JSON.stringify(a));
  assert(!a.S1 && !a.T1 && !a.U1, 'S:U specify-others tails empty: ' + JSON.stringify(a));
  assert(a.I1 === '140' && a.J1 === '9' && a.L1 === '2.5', JSON.stringify(a));
  assert(a.M1 === 'Large Tree 大樹' && a.N1 === 'Very Poor 十分差' && a.P1 === 'Yellow 黃', JSON.stringify(a));
  assert(a.Q1 === 'Removal 移除', a.Q1);
  assert(a.V1 === '28/02/2027', 'padded date, got ' + a.V1);
  assert(a.W1 === '832000.125' && a.X1 === '816000.5', JSON.stringify(a));

  const b = cellMap(xmlB);
  assert(/<dimension ref="A1:Z\d+"\/>/.test(xmlB), xmlB.slice(0, 200));
  assert(/<mergeCell ref="C1:I1"\/>/.test(xmlB) && /<mergeCell ref="S1:X1"\/>/.test(xmlB), xmlB);
  assert(!/App\. Quantity|Sub-total|Tree Species/.test(xmlB), 'B copy range data-only');
  const species = [];
  for (let r = 1; r <= 20; r++) if (b['C' + r]) species.push({ c: b['C' + r], m: b['M' + r], n: b['N' + r], q: b['Q' + r], s: b['S' + r], d: b['D' + r] });
  assert(species.length >= 3, JSON.stringify(species));
  assert(species.every(row => row.c !== '--' && row.c !== '-'), 'must not paste -- into official Table B: ' + JSON.stringify(species));
  const deadQty = species.filter(row => /Dead tree|Unidentified/.test(row.c)).reduce((n, row) => n + Number(row.m), 0);
  assert(deadQty === 4, 'placeholder/dead/unidentified stay in Table B qty, got ' + deadQty + ' ' + JSON.stringify(species));
  const live = species.find(row => row.c === 'Ficus microcarpa細葉榕');
  assert(live && live.m === '1' && live.n === '2' && live.q === '2' && live.s === 'Fair 一般', JSON.stringify(live));
  assert(species.every(row => !row.d), 'B merge tails after C must be empty: ' + JSON.stringify(species));
  assert(species.every(row => !row.s || /正常|一般|差|死樹/.test(row.s)), 'B condition bilingual: ' + JSON.stringify(species));
  const dash = species.find(row => row.c.includes('--'));
  assert(!dash, 'no dash species: ' + JSON.stringify(species));
});

test('Official paste combined remedial becomes Others; review Excel and Sheet1 stay as specified', () => {
  const formA = [
    ficus('T1', { dbh: '200', ht: '10', triage: 'Yellow', rec: 'Crown cleaning, Crown reduction', complete: '28/2/2027', health: 'Fair', struct: 'Fair' }),
    ficus('T2', { dbh: '180', ht: '8', triage: 'N.A.', rec: 'Keep monitoring', complete: '1/3/2027', health: 'Fair', struct: 'Fair' }),
    ficus('T3', { dbh: '160', ht: '7', triage: 'Yellow', rec: '-', health: 'Fair', struct: 'Fair' })
  ];
  const rows = api.formARows(formA);
  assert(rows[0].rec === 'Others 其他: Crown cleaning, Crown reduction', rows[0].rec);
  assert(rows[1].rec === 'Others 其他: Keep monitoring', rows[1].rec);
  assert(rows[2].rec === '', 'empty / - remedial stays blank, got ' + JSON.stringify(rows[2].rec));
  assert(rows[0].date === '28/02/2027' && rows[1].date === '01/03/2027', rows.map(r => r.date).join(','));
  const official = api.formOfficialPasteSheets({ formA, formB: [] });
  const a = cellMap(official[1].xml);
  assert(a.Q1 === 'Others 其他: Crown cleaning, Crown reduction', a.Q1);
  assert(a.Q2 === 'Others 其他: Keep monitoring', a.Q2);
  assert(!a.Q3, 'Q3 blank, got ' + a.Q3);
  const old = api.formPasteSheets({ formA, formB: [] });
  assert(old[0].name === 'Sheet1' && old[1].name === 'Sheet2');
  const s1 = cellMap(old[0].xml);
  assert(s1.L1 === 'Crown cleaning', 'old Sheet1 still uses first English official key, got ' + s1.L1);
  assert(s1.J2 === 'N.A.', 'old Sheet1 triage still N.A., got ' + s1.J2);
  assert(s1.M1 === '28/02/2027', s1.M1);

  const xlsx = api.buildPrivateXlsx({
    mode: 'private', project: 'Test', monthYear: '', section5Intro: '', section6Intro: '',
    species: [], total: 3, triageRows: [], recSummary: [], recTable1: [], recDetails: [],
    formA, formB: [], formAView: rows, formBView: []
  });
  const wb = unzipEntry(xlsx, 'xl/workbook.xml');
  assert(wb.includes('Form 1 A 貼上') && wb.includes('Form 1 B 貼上') && wb.includes('貼上說明'), wb);
  assert(wb.includes('Sheet1') && wb.includes('Sheet2') && wb.includes('Form 1 A') && wb.includes('Form 1 B'), wb);
  const xmlReview = unzipEntry(xlsx, sheetPathByName(xlsx, 'Form 1 A'));
  assert(xmlReview.includes('Sub-total No. of Trees in Table (A): 0') && xmlReview.includes('Total No. of Trees (A + B) : 3'), xmlReview);
  assert(!xmlReview.includes('Crown cleaning, Crown reduction'), 'Excel Form 1 A is tree-removal only: ' + xmlReview.slice(0, 400));
  const xmlReviewB = unzipEntry(xlsx, sheetPathByName(xlsx, 'Form 1 B'));
  assert(xmlReviewB.includes('Ficus microcarpa細葉榕') && xmlReviewB.includes('Sub-total No. of Trees in Table (B): 3'), xmlReviewB);
  const xmlOfficial = unzipEntry(xlsx, sheetPathByName(xlsx, 'Form 1 A 貼上'));
  const paste = cellMap(xmlOfficial);
  assert(!paste.D1, 'Excel Form 1 A 貼上 has no non-removal trees, got ' + JSON.stringify(paste));
});

test('per-zone Form 1 A/B keeps combined totals, sorts numeric zones, and groups blank Zone', () => {
  const active = [
    ficus('T1', { zone: '2', triage: 'Yellow', rec: '-', ht: '4', dbh: '200' }),
    ficus('T2', { zone: '1', triage: 'N.A.', rec: 'Crown cleaning', ht: '5', dbh: '220' }),
    ficus('T3', { zone: '1', triage: '', rec: '-', ht: '4', dbh: '140' }),
    ficus('T4', { zone: '10', triage: 'Red', rec: 'Tree removal', ht: '9', dbh: '500' }),
    ficus('T5', { zone: 'A', triage: '', rec: '-', ht: '3', dbh: '160' }),
    ficus('T6', { zone: '', triage: 'N.A.', rec: '-', ht: '4', dbh: '150' }),
    ficus('T7', { zone: 'N.A.', triage: 'Orange', rec: '', ht: '6', dbh: '180' }),
    ficus('T8', { zone: '-', triage: '', rec: 'Keep monitoring', ht: '5', dbh: '170' })
  ];
  const { formA, formB } = splitFormAB(active);
  assert(formA.map(t => t.no).sort().join(',') === 'T1,T2,T4,T7,T8', 'A ' + formA.map(t => t.no).join(','));
  assert(formB.map(t => t.no).sort().join(',') === 'T3,T5,T6', 'B ' + formB.map(t => t.no).join(','));
  assert(formA.length + formB.length === active.length);
  const zones = api.formZoneReports(formA, formB);
  assert(zones.map(z => z.label).join(',') === 'Zone 1,Zone 2,Zone 10,Zone A,未填 Zone', zones.map(z => z.label).join(','));
  assert(api.FORM1_BLANK_ZONE_LABEL === '未填 Zone');
  const byLabel = Object.fromEntries(zones.map(z => [z.label, z]));
  assert(byLabel['Zone 1'].formA.map(t => t.no).join(',') === 'T2' && byLabel['Zone 1'].formB.map(t => t.no).join(',') === 'T3');
  assert(byLabel['Zone 2'].totalA === 1 && byLabel['Zone 2'].totalB === 0 && byLabel['Zone 2'].totalAB === 1);
  assert(byLabel['Zone 10'].formA.map(t => t.no).join(',') === 'T4');
  assert(byLabel['Zone A'].formB.map(t => t.no).join(',') === 'T5' && byLabel['Zone A'].totalA === 0);
  assert(byLabel['未填 Zone'].formA.map(t => t.no).sort().join(',') === 'T7,T8');
  assert(byLabel['未填 Zone'].formB.map(t => t.no).join(',') === 'T6');
  const zoneSum = zones.reduce((n, z) => n + z.totalAB, 0);
  assert(zoneSum === active.length && zoneSum === formA.length + formB.length);
  zones.forEach(z => {
    assert(z.totalA === z.formA.length && z.totalB === z.formB.length);
    assert(z.totalA + z.totalB === z.totalAB);
    assert(z.formA.every(t => !z.formB.includes(t)));
  });

  const paste = api.formOfficialPasteSheets({ formA, formB, formAView: api.formARows(formA), formBView: api.formBGroups(formB) });
  const names = paste.map(s => s.name);
  assert(names[0] === api.FORM_OFFICIAL_PASTE_NOTE_NAME && names[1] === api.FORM_OFFICIAL_PASTE_A_NAME && names[2] === api.FORM_OFFICIAL_PASTE_B_NAME, names.join(','));
  assert(names.includes('Form 1 A 貼上 Z1') && names.includes('Form 1 B 貼上 Z1'), names.join(','));
  assert(names.includes('Form 1 A 貼上 Z2') && names.includes('Form 1 A 貼上 Z10') && names.includes('Form 1 A 貼上 ZA'), names.join(','));
  assert(names.includes('Form 1 A 貼上 未填') && names.includes('Form 1 B 貼上 未填'), names.join(','));
  const noteXml = paste[0].xml;
  assert(noteXml.includes('每個 Zone 須貼到各自一份官方 Form 1') && noteXml.includes('Sheet1／Sheet2 是全部 Zone 合共'), noteXml);
  assert(noteXml.includes('複製區域與貼上區域的大小不同') && noteXml.includes('A:Y') && noteXml.includes('A:Z'), noteXml);
  const combinedA = cellMap(paste[1].xml);
  assert(combinedA.D1 === 'T1' && combinedA.D2 === 'T2' && combinedA.D3 === 'T4' && combinedA.D4 === 'T7' && combinedA.D5 === 'T8', JSON.stringify(combinedA));
  assert(!/Dept\. Tree ID|Tree Species|Sub-total|Zone/.test(paste.find(s => s.name === 'Form 1 A 貼上 Z1').xml), 'zone paste stays data-only');
  const z1 = cellMap(paste.find(s => s.name === 'Form 1 A 貼上 Z1').xml);
  assert(z1.D1 === 'T2' && !z1.D2, JSON.stringify(z1));
  const zBlankA = cellMap(paste.find(s => s.name === 'Form 1 A 貼上 未填').xml);
  assert(zBlankA.D1 === 'T7' && zBlankA.D2 === 'T8', JSON.stringify(zBlankA));
  const z1B = cellMap(paste.find(s => s.name === 'Form 1 B 貼上 Z1').xml);
  assert(z1B.C1 === 'Ficus microcarpa細葉榕' && z1B.M1 === '1', JSON.stringify(z1B));
  const z2B = paste.find(s => s.name === 'Form 1 B 貼上 Z2').xml;
  assert(!cellMap(z2B).C1, 'Zone 2 has no Table B trees');

  const xlsx = api.buildPrivateXlsx({
    mode: 'private', project: 'Test', monthYear: '', section5Intro: '', section6Intro: '',
    species: [], total: active.length, triageRows: [], recSummary: [], recTable1: [], recDetails: [],
    formA, formB, formAView: api.formARows(formA), formBView: api.formBGroups(formB), formZones: zones
  });
  const wb = unzipEntry(xlsx, 'xl/workbook.xml');
  ['Form 1 A', 'Form 1 B', 'Form 1 A Zone 1', 'Form 1 B Zone 1', 'Form 1 A Zone 2', 'Form 1 A Zone 10', 'Form 1 A Zone A', 'Form 1 A 未填 Zone', 'Form 1 B 未填 Zone', 'Form 1 A 貼上', 'Form 1 B 貼上', 'Form 1 AB 貼上', 'Form 1 A 貼上 Z1', 'Form 1 B 貼上 Z1', 'Form 1 AB 貼上 Z1', 'Form 1 A 貼上 未填', 'Form 1 AB 貼上 未填', '貼上說明', 'Sheet1', 'Sheet2'].forEach(name => {
    assert(wb.includes('name="' + name + '"'), 'missing sheet ' + name + ' in ' + wb);
  });
  const xmlReviewZ1 = unzipEntry(xlsx, sheetPathByName(xlsx, 'Form 1 A Zone 1'));
  assert(xmlReviewZ1.includes('Zone 1') && xmlReviewZ1.includes('Sub-total No. of Trees in Table (A): 0') && xmlReviewZ1.includes('Total No. of Trees (A + B) : 2'), xmlReviewZ1);
  const xmlCombined = unzipEntry(xlsx, sheetPathByName(xlsx, 'Form 1 A'));
  assert(xmlCombined.includes('Sub-total No. of Trees in Table (A): 1') && xmlCombined.includes('Total No. of Trees (A + B) : 8'), xmlCombined);
  assert(xmlCombined.includes('T4') && xmlCombined.includes('Removal 移除'), xmlCombined);
  const xmlZ10 = unzipEntry(xlsx, sheetPathByName(xlsx, 'Form 1 A Zone 10'));
  assert(xmlZ10.includes('T4') && xmlZ10.includes('Sub-total No. of Trees in Table (A): 1') && xmlZ10.includes('Total No. of Trees (A + B) : 1'), xmlZ10);
  const xmlSheet1 = unzipEntry(xlsx, sheetPathByName(xlsx, 'Sheet1'));
  assert(/<dimension ref="A1:M1"\/>/.test(xmlSheet1), 'Sheet1 is tree-removal only: ' + xmlSheet1.slice(0, 200));
  const s1 = cellMap(xmlSheet1);
  assert(s1.A1 === 'T4' && s1.L1 === 'Tree removal', JSON.stringify(s1));
  const pasteExcelA = cellMap(unzipEntry(xlsx, sheetPathByName(xlsx, 'Form 1 A 貼上')));
  assert(pasteExcelA.D1 === 'T4' && !pasteExcelA.D2, JSON.stringify(pasteExcelA));

  const docx = api.buildPrivateDocx({
    mode: 'private', project: 'Test', monthYear: '', section5Intro: '', section6Intro: '',
    species: [], total: active.length, triageRows: [], recSummary: [], recTable1: [], recDetails: [],
    formA, formB, formAView: api.formARows(formA), formBView: api.formBGroups(formB), formZones: zones
  });
  const docDir = fs.mkdtempSync(path.join(os.tmpdir(), 'form1-zone-docx-'));
  const docFile = path.join(docDir, 'out.docx');
  fs.writeFileSync(docFile, Buffer.from(docx));
  const docXml = execFileSync('python3', ['-c',
    'import sys,zipfile; z=zipfile.ZipFile(sys.argv[1]); sys.stdout.write(z.read("word/document.xml").decode("utf-8"))',
    docFile
  ], { encoding: 'utf8' });
  fs.rmSync(docDir, { recursive: true, force: true });
  assert(docXml.includes('分 Zone 的 Form 1') && docXml.includes('Zone 1') && docXml.includes('未填 Zone'), docXml.slice(0, 400));
  assert(docXml.includes('Total No. of Trees (A + B) : 8'));
  assert(docXml.includes('Total No. of Trees (A + B) : 2'), 'Zone 1 total');
});

test('Shatin Hospital fixture splits A/B per zone with reconciling totals', () => {
  const fixture = path.join(ROOT, 'test-fixtures', 'shatin-hospital-trees.json');
  const trees = JSON.parse(fs.readFileSync(fixture, 'utf8')).map(t => tree(t.no, t.sci, t.chi, {
    dbh: t.dbh, ht: t.ht, spread: t.spread, health: t.health, struct: t.struct,
    triage: t.triage, remarks: t.remarks, rec: t.rec, complete: t.complete, zone: t.zone
  }));
  assert(trees.length === 311, 'fixture rows ' + trees.length);
  assert(trees.every(t => t.zone && !/^(n\.?a\.?|-|\/)$/i.test(t.zone)), 'fixture zones all filled');
  const active = trees.filter(t => !api.isRemoved(t.remarks));
  const expectedActive = { '1': 45, '2': 46, '3': 46, '4': 19, '5': 43, '6': 49, '7': 42 };
  const activeByZone = {};
  active.forEach(t => { activeByZone[t.zone] = (activeByZone[t.zone] || 0) + 1; });
  assert(active.length === 290, 'active ' + active.length);
  assert(JSON.stringify(activeByZone) === JSON.stringify(expectedActive), JSON.stringify(activeByZone));
  const { formA, formB } = splitFormAB(active);
  assert(formA.length + formB.length === active.length, 'combined A+B ' + formA.length + '+' + formB.length);
  const zones = api.formZoneReports(formA, formB);
  assert(zones.map(z => z.key).join(',') === '1,2,3,4,5,6,7', zones.map(z => z.key + ':' + z.label).join(','));
  assert(zones.every(z => z.label === 'Zone ' + z.key));
  let sumA = 0, sumB = 0;
  zones.forEach(z => {
    assert(z.totalAB === expectedActive[z.key], z.label + ' active ' + z.totalAB);
    assert(z.totalA + z.totalB === z.totalAB);
    sumA += z.totalA;
    sumB += z.totalB;
  });
  assert(sumA === formA.length && sumB === formB.length, 'zone sums ' + sumA + '+' + sumB + ' vs ' + formA.length + '+' + formB.length);

  const formAView = api.formARows(formA);
  const sheets = api.formOfficialPasteSheets({ formA, formB, formAView, formBView: api.formBGroups(formB) });
  const names = sheets.map(s => s.name);
  assert(names[1] === 'Form 1 A 貼上' && names[2] === 'Form 1 B 貼上');
  assert(names[3] === api.FORM_OFFICIAL_PASTE_AB_NAME, names.join(','));
  for (let i = 1; i <= 7; i++) {
    assert(names.includes('Form 1 A 貼上 Z' + i) && names.includes('Form 1 B 貼上 Z' + i), 'missing paste Z' + i);
  }
  assert(!names.some(n => n.includes('未填')), names.join(','));
  const combinedNos = [];
  const combinedMap = cellMap(sheets[1].xml);
  for (let r = 1; r <= formA.length; r++) combinedNos.push(combinedMap['D' + r]);
  assert(combinedNos.filter(Boolean).length === formA.length, 'combined paste A rows');
  assert(combinedNos.join(',') === formA.map(t => t.no).join(','));
  const z4 = zones.find(z => z.key === '4');
  const z4A = cellMap(sheets.find(s => s.name === 'Form 1 A 貼上 Z4').xml);
  const z4Nos = [];
  for (let r = 1; r <= z4.totalA; r++) z4Nos.push(z4A['D' + r]);
  assert(z4Nos.join(',') === z4.formA.map(t => t.no).join(','), z4Nos.join(','));
  assert(!z4A['D' + (z4.totalA + 1)]);
  assert(z4A.V1 == null || z4A.V1 === '' || /^\d{2}\/\d{2}\/\d{4}$/.test(z4A.V1), 'padded or blank date ' + z4A.V1);
  const html = api.form1TablesHtml(formA, formB, formAView, api.formBGroups(formB)) + api.form1ZonesHtml(zones);
  assert(html.includes('分 Zone 的 Form 1') && html.includes('Zone 4') && html.includes(api.form1TotalAB(290)));
  assert(html.includes(api.form1TotalAB(19)), 'Zone 4 total on screen');
});


test('Private triage: height >= 9 or DBH >= 500 is Yellow; below both stays unchanged', () => {
  assert(api.assignPrivateTriage(ficus('H9', { ht: '9', dbh: '200', triage: '' })) === 'Yellow', 'height 9');
  assert(api.assignPrivateTriage(ficus('H90', { ht: '9.0', dbh: '199', triage: 'N.A.' })) === 'Yellow', 'height 9.0');
  assert(api.assignPrivateTriage(ficus('D500', { ht: '8', dbh: '500', triage: '' })) === 'Yellow', 'DBH 500');
  assert(api.assignPrivateTriage(ficus('BOTH', { ht: '12', dbh: '600', triage: '' })) === 'Yellow', 'both thresholds');
  assert(api.assignPrivateTriage(ficus('TEXT', { ht: '10 m', dbh: '500', triage: '' })) === 'Yellow', 'numVal parseFloat of 10 m / 500');
  assert(api.assignPrivateTriage(ficus('UNDER', { ht: '8.9', dbh: '499', triage: '' })) === '', 'below both stays empty');
  assert(api.assignPrivateTriage(ficus('NA', { ht: 'N.A.', dbh: '-', triage: 'N.A.' })) === 'N.A.', 'blank measures keep source');
  assert(api.assignPrivateTriage(ficus('BLANK', { ht: '', dbh: '', triage: '' })) === '', 'blank stays blank');
  assert(api.treeStatusLabel(ficus('H9', { ht: '9', dbh: '200' })) === 'Large Tree 大樹');
  assert(api.treeStatusLabel(ficus('UNDER', { ht: '8.9', dbh: '499' })) === 'Other Trees 其他樹木');
});

test('Private triage: dead tree is Black, including a dead large tree; Unidentified counts as dead', () => {
  assert(api.assignPrivateTriage(deadTree('D1', { ht: '5', dbh: '200', triage: '' })) === 'Black');
  assert(api.assignPrivateTriage(deadTree('D2', { ht: '12', dbh: '600', triage: 'Yellow' })) === 'Black', 'dead large tree is Black not Yellow');
  assert(api.assignPrivateTriage(unidentified('U1', { ht: '4', dbh: '150', triage: '' })) === 'Black', 'Unidentified');
  assert(api.assignPrivateTriage(ficus('R1', { ht: '6', dbh: '200', remarks: 'Dead tree', triage: '' })) === 'Black', 'remarks Dead tree');
  assert(api.assignPrivateTriage(ficus('C1', { ht: '6', dbh: '200', health: 'Dead', struct: 'Poor', triage: '' })) === 'Black', 'condition Dead');
  assert(api.assignPrivateTriage(ficus('C2', { ht: '15', dbh: '700', health: 'Dead', triage: 'Orange' })) === 'Black', 'dead overrides source Orange and size Yellow');
});

test('Private triage does not downgrade source Orange/Red/Black to Yellow', () => {
  assert(api.assignPrivateTriage(ficus('O', { ht: '10', dbh: '200', triage: 'Orange' })) === 'Orange');
  assert(api.assignPrivateTriage(ficus('O2', { ht: '9', dbh: '500', triage: 'Orange 橙' })) === 'Orange');
  assert(api.assignPrivateTriage(ficus('R', { ht: '10', dbh: '600', triage: 'Red' })) === 'Red');
  assert(api.assignPrivateTriage(ficus('B', { ht: '11', dbh: '520', triage: 'Black' })) === 'Black');
  assert(api.assignPrivateTriage(ficus('Y', { ht: '10', dbh: '200', triage: 'Yellow 黃' })) === 'Yellow');
});

test('Private auto-colouring sends size-Yellow and dead-Black trees to Form 1 A; Construction left unchanged', () => {
  const privateTrees = [
    ficus('P1', { ht: '9', dbh: '200', triage: '', rec: '' }),
    ficus('P2', { ht: '8', dbh: '500', triage: '', rec: '' }),
    ficus('P3', { ht: '8', dbh: '400', triage: '', rec: '' }),
    deadTree('P4', { ht: '12', dbh: '600', triage: '', rec: '' }),
    ficus('P5', { ht: '4', dbh: '140', triage: '', rec: '' }),
    ficus('P6', { remarks: 'Removed', ht: '10', dbh: '600', triage: '', rec: '' })
  ];
  const kept = privateTrees.filter(t => !api.isRemoved(t.remarks));
  const assigned = kept.map(t => Object.assign({}, t, { triage: api.assignPrivateTriage(t) }));
  const { formA, formB } = splitFormAB(assigned);
  assert(formA.length + formB.length === kept.length);
  assert(formA.map(t => t.no).sort().join(',') === 'P1,P2,P4', 'Yellow and Black go to A: ' + formA.map(t => t.no).join(','));
  assert(formB.map(t => t.no).sort().join(',') === 'P3,P5', formB.map(t => t.no).join(','));
  assert(assigned.find(t => t.no === 'P1').triage === 'Yellow');
  assert(assigned.find(t => t.no === 'P4').triage === 'Black');
  const rows = api.formARows(formA);
  assert(rows.find(r => r.no === 'P1').triage === 'Yellow 黃');
  assert(rows.find(r => r.no === 'P4').triage === 'Black 黑');
  assert(rows.find(r => r.no === 'P4').status === 'Large Tree 大樹', 'Tree Status stays Large Tree even when triage is Black');
  assert(api.isRemoved(privateTrees[5].remarks) === true);

  const cons = [
    ficus('C1', { ht: '12', dbh: '600', triage: '', rec: '' }),
    deadTree('C2', { ht: '5', dbh: '200', triage: 'N.A.', rec: '' })
  ];
  const before = cons.map(t => t.triage);
  api.applyModeTriage(cons, 'construction');
  assert(cons.map(t => t.triage).join('|') === before.join('|'), 'Construction triage must stay as source');
  api.applyModeTriage(cons, 'private');
  assert(cons[0].triage === 'Yellow' && cons[1].triage === 'Black');
});

test('removal, fell, and tree removal recommendations map to Tree removal; other mitigations stay distinct', () => {
  const formRemoval = 'Removal 移除';
  const cases = ['removal', 'Removal', 'REMOVAL', 'fell', 'Fell', 'FELL', 'felling', 'Felled', 'tree removal', 'Tree removal', 'Tree Removal', 'tree removal.', 'remove tree', 'fell tree', 'felling tree', 'tree felling', 'felled tree', 'remove trees', '移除', '砍伐', '移除樹木', '砍伐樹'];
  cases.forEach(rec => {
    assert(api.recommendationHasTreeRemoval(rec), 'has tree removal: ' + rec);
    assert(api.remedialFormLabel(rec) === formRemoval, 'form label for ' + rec + ' got ' + api.remedialFormLabel(rec));
    assert(api.remedialEnglish(rec) === 'Tree removal', 'english for ' + rec + ' got ' + api.remedialEnglish(rec));
  });
  assert(api.remedialFormLabel('Crown cleaning') === 'Crown cleaning 清理樹冠');
  assert(api.remedialEnglish('Crown cleaning') === 'Crown cleaning');
  assert(api.remedialFormLabel('Keep monitoring') === 'Others 其他: Keep monitoring');
  assert(api.remedialEnglish('Keep monitoring') === 'Keep monitoring');
  assert(api.recommendationHasTreeRemoval('remove ivy') === false, 'remove ivy');
  assert(api.recommendationHasTreeRemoval('remove sucker') === false, 'remove sucker');
  assert(api.recommendationHasTreeRemoval('Removal of defective branch') === false, 'removal of defective branch');
  assert(api.recommendationHasTreeRemoval('Removal of dead branch') === false, 'removal of dead branch');
  assert(api.remedialFormLabel('remove ivy') === 'Others 其他: remove ivy');
  assert(api.remedialEnglish('remove ivy') === 'remove ivy');
  assert(api.remedialFormLabel('Removal of defective branch') === 'Structural Pruning 結構修剪 ');
  assert(api.remedialEnglish('Removal of defective branch') === 'Structural Pruning');
  assert(api.remedialFormLabel('Form 2 assessment, Tree removal') === 'Others 其他: Form 2 assessment, Tree removal');
  assert(api.recommendationHasTreeRemoval('Crown cleaning, tree removal') === true);
  const rows = api.formARows([
    ficus('T1', { rec: 'fell', triage: 'Yellow', ht: '4', dbh: '140' }),
    ficus('T2', { rec: 'removal', triage: 'Yellow', ht: '4', dbh: '140' }),
    ficus('T3', { rec: 'Crown thinning', triage: 'Yellow', ht: '4', dbh: '140' })
  ]);
  assert(rows[0].rec === formRemoval && rows[1].rec === formRemoval, rows.map(r => r.rec).join(','));
  assert(rows[2].rec === 'Crown thinning 樹冠疏理', rows[2].rec);
  const paste = api.formPasteSheets({ formA: [
    ficus('T1', { rec: 'fell', triage: 'Yellow', health: 'Poor', struct: 'Poor' }),
    ficus('T2', { rec: 'removal', triage: 'Yellow', health: 'Poor', struct: 'Poor' })
  ], formB: [] });
  const c = cellMap(paste[0].xml);
  assert(c.L1 === 'Tree removal' && c.L2 === 'Tree removal', JSON.stringify({L1: c.L1, L2: c.L2}));
  const official = api.formOfficialPasteSheets({
    formA: [ficus('T1', { rec: 'fell', triage: 'Yellow', ht: '4', dbh: '140' })],
    formB: [],
    formAView: api.formARows([ficus('T1', { rec: 'fell', triage: 'Yellow', ht: '4', dbh: '140' })]),
    formBView: []
  });
  const a = cellMap(official.find(s => s.name === api.FORM_OFFICIAL_PASTE_A_NAME).xml);
  assert(a.Q1 === formRemoval, 'official paste Q ' + a.Q1);
  // Remarks exact Removed stays an exclusion rule, not a recommendation mapping
  assert(api.isRemoved('Removed') === true);
  assert(api.isRemoved('Tree removal') === false);
  assert(api.recommendationHasTreeRemoval('Removed') === false);
  assert(api.isRemoved('fell') === false);
});


test('Removal/remove of defective or dead branch/trunk is Structural Pruning, not Tree removal or Others', () => {
  const formPrune = 'Structural Pruning 結構修剪 ';
  const cases = [
    'Removal of defective branch',
    'remove of defective branch',
    'removal of defective branch',
    'Removal of defective trunk',
    'remove of defective trunk',
    'Removal of dead branch',
    'remove of dead branch',
    'Removal of dead trunk',
    'remove of dead trunk',
    'REMOVAL OF DEFECTIVE BRANCH',
    'Removal of defective branch.',
    'Removal of defective branches',
    'Removal of a defective branch',
    'Removal of the dead trunk'
  ];
  cases.forEach(rec => {
    assert(api.recommendationIsDefectivePartPruning(rec), 'is pruning: ' + rec);
    assert(api.recommendationHasTreeRemoval(rec) === false, 'not tree removal: ' + rec);
    assert(api.remedialFormLabel(rec) === formPrune, 'form label for ' + rec + ' got ' + JSON.stringify(api.remedialFormLabel(rec)));
    assert(api.remedialEnglish(rec) === 'Structural Pruning', 'english for ' + rec + ' got ' + api.remedialEnglish(rec));
  });
  // Standalone tree-removal wordings must not become pruning
  ['removal', 'fell', 'tree removal', 'remove tree'].forEach(rec => {
    assert(api.recommendationIsDefectivePartPruning(rec) === false, 'not pruning: ' + rec);
    assert(api.remedialFormLabel(rec) === 'Removal 移除', rec);
    assert(api.remedialEnglish(rec) === 'Tree removal', rec);
  });
  assert(api.remedialFormLabel('remove ivy') === 'Others 其他: remove ivy');
  assert(api.remedialFormLabel('remove sucker') === 'Others 其他: remove sucker');
  assert(api.recommendationIsDefectivePartPruning('remove ivy') === false);
  assert(api.remedialFormLabel('Structural Pruning') === formPrune);
  const rows = api.formARows([
    ficus('T1', { rec: 'Removal of defective branch', triage: 'Yellow', ht: '4', dbh: '140' }),
    ficus('T2', { rec: 'remove of defective trunk', triage: 'Yellow', ht: '4', dbh: '140' }),
    ficus('T3', { rec: 'tree removal', triage: 'Yellow', ht: '4', dbh: '140' })
  ]);
  assert(rows[0].rec === formPrune && rows[1].rec === formPrune, rows.map(r => r.rec).join(','));
  assert(rows[2].rec === 'Removal 移除', rows[2].rec);
  const paste = api.formPasteSheets({ formA: [
    ficus('T1', { rec: 'Removal of defective branch', triage: 'Yellow', health: 'Poor', struct: 'Poor' }),
    ficus('T2', { rec: 'Removal of dead trunk', triage: 'Yellow', health: 'Poor', struct: 'Poor' })
  ], formB: [] });
  const c = cellMap(paste[0].xml);
  assert(c.L1 === 'Structural Pruning' && c.L2 === 'Structural Pruning', JSON.stringify({L1: c.L1, L2: c.L2}));
  const official = api.formOfficialPasteSheets({
    formA: [ficus('T1', { rec: 'remove of defective branch', triage: 'Yellow', ht: '4', dbh: '140' })],
    formB: [],
    formAView: api.formARows([ficus('T1', { rec: 'remove of defective branch', triage: 'Yellow', ht: '4', dbh: '140' })]),
    formBView: []
  });
  const a = cellMap(official.find(s => s.name === api.FORM_OFFICIAL_PASTE_A_NAME).xml);
  // officialPasteSet runs values through s(), which trims the official List!X trailing space in paste XML
  assert(a.Q1 === formPrune || a.Q1 === formPrune.trimEnd(), 'official paste Q ' + JSON.stringify(a.Q1));
  assert(api.isRemoved('Removed') === true);
  assert(api.isRemoved('Removal of defective branch') === false);
  assert(api.assignPrivateTriage(ficus('Y', { ht: '9', dbh: '200', triage: '' })) === 'Yellow');
  assert(api.assignPrivateTriage(deadTree('B', { ht: '12', dbh: '600', triage: 'Yellow' })) === 'Black');
});


test('Excel Form 1 A is tree-removal only and B is all other trees; on-screen and Word keep the official split', () => {
  const active = [
    ficus('R1', { zone: '1', triage: 'Yellow', rec: 'Tree removal', ht: '10', dbh: '600', health: 'Poor', struct: 'Poor' }),
    ficus('R2', { zone: '1', triage: '', rec: 'fell', ht: '6', dbh: '200', health: 'Fair', struct: 'Fair' }),
    ficus('R3', { zone: '2', triage: 'N.A.', rec: 'removal', ht: '5', dbh: '180', health: 'Fair', struct: 'Fair' }),
    ficus('Y1', { zone: '1', triage: 'Yellow', rec: 'Crown cleaning', ht: '9', dbh: '500', health: 'Fair', struct: 'Fair' }),
    ficus('P1', { zone: '2', triage: '', rec: 'Removal of defective branch', ht: '8', dbh: '400', health: 'Fair', struct: 'Fair' }),
    ficus('P2', { zone: '2', triage: 'Orange', rec: 'Removal of dead trunk', ht: '7', dbh: '350', health: 'Poor', struct: 'Poor' }),
    deadTree('D1', { zone: '1', triage: 'Black', rec: '', ht: '12', dbh: '700', health: 'Dead', struct: 'Poor' }),
    ficus('N1', { zone: '3', triage: '', rec: '', ht: '4', dbh: '140', health: 'Fair', struct: 'Fair' }),
    ficus('X1', { zone: '1', triage: 'Yellow', rec: 'tree removal', remarks: 'Removed', ht: '8', dbh: '300' })
  ];
  assert(api.isRemoved(active[8].remarks) === true);
  const kept = active.filter(t => !api.isRemoved(t.remarks));
  const official = api.splitFormABOfficial(kept);
  const excel = api.splitFormABByTreeRemoval(kept);
  assert(official.formA.map(t => t.no).sort().join(',') === 'D1,P1,P2,R1,R2,R3,Y1', official.formA.map(t => t.no).join(','));
  assert(excel.formA.map(t => t.no).sort().join(',') === 'R1,R2,R3', 'Excel A ' + excel.formA.map(t => t.no).join(','));
  assert(excel.formB.map(t => t.no).sort().join(',') === 'D1,N1,P1,P2,Y1', 'Excel B ' + excel.formB.map(t => t.no).join(','));
  assert(excel.formA.length + excel.formB.length === kept.length);
  assert(excel.formA.every(t => api.recommendationHasTreeRemoval(t.rec)));
  assert(excel.formB.every(t => !api.recommendationHasTreeRemoval(t.rec)));
  const pack = api.excelForm1FromActive(kept);
  assert(pack.formZones.find(z => z.key === '1').formA.map(t => t.no).sort().join(',') === 'R1,R2');
  assert(pack.formZones.find(z => z.key === '1').formB.map(t => t.no).sort().join(',') === 'D1,Y1');
  assert(pack.formZones.find(z => z.key === '1').totalAB === 4);
  assert(pack.formZones.find(z => z.key === '2').formA.map(t => t.no).join(',') === 'R3');
  assert(pack.formZones.find(z => z.key === '2').formB.map(t => t.no).sort().join(',') === 'P1,P2');
  assert(pack.formZones.find(z => z.key === '3').formA.length === 0 && pack.formZones.find(z => z.key === '3').formB.map(t => t.no).join(',') === 'N1');

  const html = api.form1TablesHtml(official.formA, official.formB, api.formARows(official.formA), api.formBGroups(official.formB));
  assert(html.includes('Y1') && html.includes('Crown cleaning 清理樹冠'), 'on-screen official A still has Yellow / crown cleaning');
  assert(html.includes('D1'), 'on-screen official A still has Black dead tree');

  const officialView = { formA: official.formA, formB: official.formB, formAView: api.formARows(official.formA), formBView: api.formBGroups(official.formB), formZones: api.formZoneReports(official.formA, official.formB) };
  const rep = {
    mode: 'private', project: 'Test', monthYear: '', section5Intro: '', section6Intro: '',
    species: [], total: kept.length, triageRows: [], recSummary: [], recTable1: [], recDetails: [],
    ...officialView
  };
  const xlsx = api.buildPrivateXlsx(rep);
  const xmlA = unzipEntry(xlsx, sheetPathByName(xlsx, 'Form 1 A'));
  const xmlB = unzipEntry(xlsx, sheetPathByName(xlsx, 'Form 1 B'));
  assert(xmlA.includes('Sub-total No. of Trees in Table (A): 3') && xmlA.includes('Total No. of Trees (A + B) : 8'), xmlA);
  assert(xmlA.includes('R1') && xmlA.includes('R2') && xmlA.includes('R3') && xmlA.includes('Removal 移除'), xmlA);
  assert(!xmlA.includes('Y1') && !xmlA.includes('P1') && !xmlA.includes('D1') && !xmlA.includes('N1'), 'non-removal must not be in Excel A');
  assert(xmlB.includes('Sub-total No. of Trees in Table (B): 5') && xmlB.includes('Total No. of Trees (A + B) : 8'), xmlB);
  const pasteA = cellMap(unzipEntry(xlsx, sheetPathByName(xlsx, 'Form 1 A 貼上')));
  assert([pasteA.D1, pasteA.D2, pasteA.D3].sort().join(',') === 'R1,R2,R3' && !pasteA.D4, JSON.stringify(pasteA));
  const z1A = cellMap(unzipEntry(xlsx, sheetPathByName(xlsx, 'Form 1 A 貼上 Z1')));
  assert([z1A.D1, z1A.D2].sort().join(',') === 'R1,R2' && !z1A.D3, JSON.stringify(z1A));
  const z2A = cellMap(unzipEntry(xlsx, sheetPathByName(xlsx, 'Form 1 A 貼上 Z2')));
  assert(z2A.D1 === 'R3' && !z2A.D2, JSON.stringify(z2A));
  const xmlReviewZ1 = unzipEntry(xlsx, sheetPathByName(xlsx, 'Form 1 A Zone 1'));
  assert(xmlReviewZ1.includes('Sub-total No. of Trees in Table (A): 2') && xmlReviewZ1.includes('Total No. of Trees (A + B) : 4'), xmlReviewZ1);
  const s1 = cellMap(unzipEntry(xlsx, sheetPathByName(xlsx, 'Sheet1')));
  assert([s1.A1, s1.A2, s1.A3].sort().join(',') === 'R1,R2,R3' && !s1.A4, JSON.stringify({A1:s1.A1,A2:s1.A2,A3:s1.A3,L1:s1.L1,L2:s1.L2,L3:s1.L3}));
  assert([s1.L1, s1.L2, s1.L3].every(v => v === 'Tree removal'), JSON.stringify(s1));

  const docx = api.buildPrivateDocx(rep);
  const docDir = fs.mkdtempSync(path.join(os.tmpdir(), 'form1-excel-split-docx-'));
  const docFile = path.join(docDir, 'out.docx');
  fs.writeFileSync(docFile, Buffer.from(docx));
  const docXml = execFileSync('python3', ['-c',
    'import sys,zipfile; z=zipfile.ZipFile(sys.argv[1]); sys.stdout.write(z.read("word/document.xml").decode("utf-8"))',
    docFile
  ], { encoding: 'utf8' });
  fs.rmSync(docDir, { recursive: true, force: true });
  assert(docXml.includes('Y1') && docXml.includes('Crown cleaning 清理樹冠'), 'Word keeps official A');
  assert(docXml.includes('Sub-total No. of Trees in Table (A): 7'), docXml);
  assert(docXml.includes('Total No. of Trees (A + B) : 8'));

  const cons = api.buildXlsx({
    mode: 'construction', groupIntro: '', section4Body: 'body', species: [], total: 2, groupBlocks: [],
    formA: official.formA, formB: official.formB, table1Origin: {}
  });
  const consWb = unzipEntry(cons, 'xl/workbook.xml');
  assert(/<sheet name="Sheet1"/.test(consWb) && /<sheet name="Sheet2"/.test(consWb), consWb);
  assert(!/Form 1 A 貼上/.test(consWb), 'Construction Excel must not gain official paste sheets');
  const consS1 = cellMap(unzipEntry(cons, sheetPathByName(cons, 'Sheet1')));
  const consNos = [consS1.A1, consS1.A2, consS1.A3, consS1.A4, consS1.A5, consS1.A6, consS1.A7].filter(Boolean);
  assert(consNos.sort().join(',') === official.formA.map(t => t.no).sort().join(','), 'Construction Sheet1 stays official A: ' + consNos.join(','));
  assert(consNos.includes('Y1') && consNos.includes('P1'), consNos.join(','));
});


test('Official paste A is 25 cols A:Y, B is 26 cols A:Z, and AB layout matches the official 8-row gap', () => {
  assert(api.FORM_OFFICIAL_PASTE_A_COLS === 25);
  assert(api.FORM_OFFICIAL_PASTE_B_COLS === 26);
  assert(api.FORM_OFFICIAL_AB_LEAD === 8);
  const formA = [
    ficus('T1', { rec: 'Tree removal', triage: 'Yellow', ht: '10', dbh: '600', health: 'Poor', struct: 'Poor', complete: '28/2/2027', zone: '1' }),
    ficus('T2', { rec: 'fell', triage: '', ht: '8', dbh: '400', health: 'Fair', struct: 'Fair', zone: '1' })
  ];
  const formB = [
    ficus('T3', { rec: 'Crown cleaning', triage: 'Yellow', ht: '7', dbh: '300', health: 'Fair', struct: 'Fair', zone: '1' }),
    tree('T4', 'Aleurites moluccana', '石栗', { rec: '', triage: '', ht: '4', dbh: '140', health: 'Fair', struct: 'Fair', zone: '2' }),
    ficus('T5', { rec: 'Removal of defective branch', triage: '', ht: '6', dbh: '200', health: 'Fair', struct: 'Fair', zone: '2' })
  ];
  const formAView = api.formARows(formA);
  const sheets = api.formOfficialPasteSheets({ formA, formB, formAView, formBView: api.formBGroups(formB) });
  const names = sheets.map(s => s.name);
  assert(names[0] === '貼上說明' && names[1] === 'Form 1 A 貼上' && names[2] === 'Form 1 B 貼上' && names[3] === 'Form 1 AB 貼上', names.join(','));
  assert(names.includes('Form 1 AB 貼上 Z1') && names.includes('Form 1 AB 貼上 Z2'), names.join(','));
  const xmlA = sheets[1].xml;
  const xmlB = sheets[2].xml;
  const xmlAB = sheets[3].xml;
  assert(/<dimension ref="A1:Y2"\/>/.test(xmlA), 'A used range is exactly 2 rows x Y: ' + xmlA.slice(0, 250));
  assert(/<dimension ref="A1:Z2"\/>/.test(xmlB), 'B used range is exactly 2 species rows x Z: ' + xmlB.slice(0, 250));
  // AB = 2 A rows + 8 official lead rows + 2 B rows = 12
  assert(/<dimension ref="A1:Z12"\/>/.test(xmlAB), 'AB combined shape A1:Z12: ' + xmlAB.slice(0, 300));
  const a = cellMap(xmlA);
  assert(a.D1 === 'T1' && a.D2 === 'T2' && !a.D3, JSON.stringify(a));
  assert(!a.A1 && !a.B1 && !a.Y1, 'A/B/Y stay empty: ' + JSON.stringify({A1:a.A1,B1:a.B1,Y1:a.Y1}));
  const b = cellMap(xmlB);
  assert(b.C1 && b.M1 && !b.Z1, JSON.stringify({C1:b.C1,M1:b.M1,Z1:b.Z1}));
  const ab = cellMap(xmlAB);
  assert(ab.D1 === 'T1' && ab.D2 === 'T2', JSON.stringify(ab));
  assert(!ab.C3 && !ab.C4 && !ab.C5 && !ab.C6 && !ab.C7, '5-row official gap stays empty');
  assert(/Other Trees \(Non-Triage Trees/.test(ab.C8 || ''), 'B title at row 8: ' + ab.C8);
  assert(/Tree Species/.test(ab.C9 || '') && /From \(m\)/.test(ab.N10 || ''), 'B headers at rows 9-10: ' + ab.C9 + ' / ' + ab.N10);
  assert(/Aleurites moluccana/.test(ab.C11 || '') && /Ficus microcarpa/.test(ab.C12 || ''), 'B data starts at row 11: ' + ab.C11 + ' / ' + ab.C12);
  assert(!ab.C13, 'no trailing AB row');
  const layout = api.officialPasteABLayout(formA, formB, formAView);
  assert(layout.nA === 2 && layout.nB === 2 && layout.bStart === 11 && layout.titleRow === 8, JSON.stringify({nA:layout.nA,nB:layout.nB,bStart:layout.bStart,titleRow:layout.titleRow}));
  assert(layout.rows.length === 12);
  const note = sheets[0].xml;
  assert(note.includes('Table A 有 2 列') && note.includes('Table B 有 2 列'), note);
  assert(note.includes('複製區域與貼上區域的大小不同') && note.includes('不能在受保護的官方 Form 一次貼上'));
  const z1AB = cellMap(sheets.find(s => s.name === 'Form 1 AB 貼上 Z1').xml);
  // Zone 1: T1,T2 in A; T3 in B → 2 + 8 + 1 = 11 rows
  assert(z1AB.D1 === 'T1' && z1AB.D2 === 'T2' && /Ficus microcarpa/.test(z1AB.C11 || '') && !z1AB.C12, JSON.stringify(z1AB));
});


test('Section 6 recommendation categories are additive; a tree can appear in more than one', () => {
  const active = [
    ficus('T069', { rec: 'Installation of supporting system' }),
    ficus('T074', { rec: 'Installation of supporting system' }),
    ficus('T079', { rec: 'Installation of supporting system' }),
    ficus('T068', { rec: 'Form 2 assessment, Installation of supporting system,' }),
    ficus('T025', { rec: 'Form 2 assessment, Crown cleaning,Crown reduction, Installation of supporting system' }),
    ficus('T066', { rec: 'Crown reduction, Re-inspection after 6 months, Installation of supporting system' }),
    ficus('T070', { rec: 'Crown cleaning, Installation of supporting system, Re-inspection after 6 months' }),
    ficus('T071', { rec: 'Crown reduction, Installation of supporting system, Re-inspection after 6 months' }),
    ficus('T077', { rec: 'Crown cleaning, Installation of supporting system, Re-inspection after 6 months' }),
    ficus('T067', { rec: 'Re-inspection after 6 months, Installation of supporting system' }),
    ficus('T075', { rec: 'Installation of supporting system, Re-inspection after 6 months' }),
    ficus('T076', { rec: 'Pest control, Installation of supporting system' }),
    ficus('T015', { rec: 'Crown cleaning' }),
    ficus('T016', { rec: 'Re-inspection after 6 months' }),
    ficus('T209', { rec: 'Re-inspection after 6 months' }),
    ficus('T275', { rec: 'Pest control' }),
    ficus('T001', { rec: 'N.A.' })
  ];
  const sum = api.buildRecommendationSummary(active);
  const nos = (label) => {
    const row = sum.recSummary.find(r => r.label === label);
    assert(row, 'missing row ' + label);
    return row.nos === '/' ? [] : row.nos.split(', ');
  };
  const install = nos('Installation of supporting system');
  assert(install.length === 12, 'install ' + install.length + ' ' + install.join(','));
  ['T025','T066','T067','T068','T069','T070','T071','T074','T075','T076','T077','T079'].forEach(n => {
    assert(install.includes(n), 'install missing ' + n);
  });
  const prune = nos('Pruning (unique, no duplicate tree no.)');
  assert(prune.includes('T025') && prune.includes('T015') && prune.includes('T066') && prune.includes('T070'), 'prune ' + prune.join(','));
  assert(prune.includes('T076') === false, 'pest-only-install must not be prune');
  const form2 = nos('Form 2 Assessment');
  assert(form2.length === 2 && form2.includes('T025') && form2.includes('T068'), 'form2 ' + form2.join(','));
  const pest = nos('Pest control / mistletoe');
  assert(pest.includes('T076') && pest.includes('T275') && pest.length === 2, 'pest ' + pest.join(','));
  const rein = nos('Re-inspection');
  ['T016','T066','T067','T070','T071','T075','T077','T209'].forEach(n => assert(rein.includes(n), 'rein missing ' + n));
  assert(rein.includes('T025') === false, 'T025 has no re-inspection');
  // leftover exclusive otherGroups must not swallow Installation / Form 2
  assert(sum.otherGroups.every(g => !/installation of support|form\s*2/i.test(g.label)), JSON.stringify(sum.otherGroups));
  assert(sum.section6Intro.includes('12 for Installation of supporting system'), sum.section6Intro);
  assert(sum.section6Intro.includes('A tree may be listed under more than one recommendation'), sum.section6Intro);
  // Table 1 also lists Installation / Form 2 / Re-inspection as named rows
  assert(sum.recTable1.some(r => r.label === 'Installation of supporting system' && r.n === 12));
  assert(sum.recTable1.some(r => r.label === 'Form 2 Assessment' && r.n === 2));
  assert(sum.recTable1.some(r => r.label === 'Re-inspection' && r.n === rein.length));
  // Cabling / bracing counts as the same Installation category
  const cabling = api.buildRecommendationSummary([ficus('T9', { rec: 'Cabling, bracing or propping' })]);
  assert(cabling.installationIds[0] === 'T9');
  // True leftover measure stays in other, and a multi-rec tree still also lands in named categories
  const mixed = api.buildRecommendationSummary([
    ficus('T8', { rec: 'Crown cleaning, Repair planter' })
  ]);
  assert(mixed.pruneIds.includes('T8'));
  assert(mixed.otherGroups.some(g => g.label === 'Repair planter' && g.nos === 'T8'), JSON.stringify(mixed.otherGroups));
});

test('Section 6 counts regular crown size control and defective branch/trunk removal as pruning', () => {
  const crown = [
    'regular crown size control',
    'Regular crown size control',
    'Regular Crown Size Control.',
    'regular  crown  size control',
    'crown size control',
    'Crown size control'
  ];
  crown.forEach((rec, i) => {
    const sum = api.buildRecommendationSummary([ficus('C' + i, { rec })]);
    assert(sum.pruneIds.length === 1, rec + ' should be pruning: ' + JSON.stringify(sum.pruneIds));
    assert(sum.otherGroups.length === 0, rec + ' should not stay Other: ' + JSON.stringify(sum.otherGroups));
    assert(sum.recTable1.some(r => r.label === 'Tree pruning' && r.n === 1), rec);
  });
  const defective = [
    'remove/removal of defective branch/trunk',
    'Removal/remove of defective branch/trunk',
    'Removal of defective branch',
    'remove of defective trunk',
    'Removal of dead branch',
    'remove/removal of defective branches/trunks'
  ];
  defective.forEach((rec, i) => {
    const sum = api.buildRecommendationSummary([ficus('D' + i, { rec })]);
    assert(sum.pruneIds.length === 1, rec + ' should be pruning: ' + JSON.stringify(sum.pruneIds));
    assert(sum.removalIds.length === 0, rec + ' is not tree removal');
    assert(sum.otherGroups.length === 0, rec + ' should not stay Other: ' + JSON.stringify(sum.otherGroups));
  });
  ['Removal', 'Tree removal', 'fell'].forEach((rec, i) => {
    const sum = api.buildRecommendationSummary([ficus('R' + i, { rec })]);
    assert(sum.pruneIds.length === 0 && sum.removalIds.length === 1, rec + ' stays tree removal');
  });
  const small = api.buildRecommendationSummary([ficus('S1', { rec: 'Small crown size' })]);
  assert(small.pruneIds.length === 0, 'Small crown size is not crown size control');
  // Additive: a crown-size-control tree also stays in its other matching category,
  // and the crown-size-control item is no longer listed as a leftover Other measure.
  const both = api.buildRecommendationSummary([
    ficus('A', { rec: 'Regular crown size control, Re-inspection after 6 months' }),
    ficus('B', { rec: 'remove/removal of defective branch/trunk, Installation of supporting system' }),
    ficus('E', { rec: 'Regular crown size control, Removal' })
  ]);
  assert(both.pruneIds.join(',') === 'A,B,E', 'prune ' + both.pruneIds.join(','));
  assert(both.reinspectIds.includes('A'), 'A re-inspection');
  assert(both.installationIds.includes('B'), 'B installation');
  assert(both.removalIds.join(',') === 'E', 'E removal ' + both.removalIds.join(','));
  assert(both.otherGroups.length === 0, JSON.stringify(both.otherGroups));
  assert(both.section6Intro.includes('3 trees were recommended for pruning'), both.section6Intro);
});

console.log('passed ' + passed + ' tests');
