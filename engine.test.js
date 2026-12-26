// Run with: npm test   (needs Node 18 or newer, nothing to install)
const test = require('node:test');
const assert = require('node:assert');
const fs = require('node:fs');
const path = require('node:path');
const XLSX = require('./xlsx.full.min.js');
const S = require('./engine.js');

// Builds a real .xlsx in memory. Strings starting with "=" become formulas.
function book(sheets, tweak) {
  const wb = XLSX.utils.book_new();
  for (const [name, rows] of Object.entries(sheets)) {
    const ws = XLSX.utils.aoa_to_sheet(rows.map((r) => r.map((v) => (typeof v === 'string' && v[0] === '=' ? { t: 'n', f: v.slice(1) } : v))));
    XLSX.utils.book_append_sheet(wb, ws, name);
  }
  if (tweak) tweak(wb);
  return new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx' }));
}
const run = (sheets, tweak) => S.analyze(book(sheets, tweak), 'test.xlsx');
const brief = (t) => t.findings.map((f) => f.kind + ' ' + f.cells.map((k) => t.ref(k)).join('+'));
const sample = (n) => S.analyze(fs.readFileSync(path.join(__dirname, n)), n);

test('festival sample: finds all four planted mistakes and proves each fix', () => {
  const t = sample('tech-fest-budget.xlsx');
  assert.deepEqual(brief(t), ['range C19+C20+D19+D20', 'typed C9+D9', 'text B9', 'category C12+D12']);
  assert.ok(t.findings.every((f) => f.fix));
  assert.equal(t.headline.before, 24250);
  assert.equal(t.headline.after, -7250);
  assert.equal(t.matched, t.formulas.length);
});

test('research sample: average that stops five rows early', () => {
  const t = sample('research-average.xlsx');
  assert.equal(t.findings.length, 1);
  assert.equal(t.findings[0].cells.length, 5);
  assert.equal(t.findings[0].fix[0].f, 'AVERAGE(C5:C24)');
});

test('healthy sample: no false alarms, store IDs are not reported', () => {
  assert.deepEqual(brief(sample('store-sales-healthy.xlsx')), []);
});

test('total that misses its first row', () => {
  assert.deepEqual(brief(run({ A: [['Item', 'Cost'], ['a', 5], ['b', 6], ['c', 7], ['d', 8], ['Total', '=SUM(B3:B5)']] })), ['range B2']);
});

test('row totals that miss December, but not January next to an ID column', () => {
  const t = run({ A: [['Shop', 'Code', 'Oct', 'Nov', 'Dec', 'Total'], ['x', 71, 5, 6, 7, '=SUM(C2:D2)'], ['y', 93, 8, 9, 10, '=SUM(C3:D3)']] });
  assert.deepEqual(brief(t), ['range E2', 'range E3']);
});

test('year headings above numbers are not reported', () => {
  assert.deepEqual(brief(run({ A: [['Item', 2024, 2025, 2026], ['a', 5, 6, 7], ['b', 6, 7, 8], ['c', 7, 8, 9], ['Total', '=SUM(B2:B4)', '=SUM(C2:C4)', '=SUM(D2:D4)']] })), []);
});

test('subtotals and grand total are fine', () => {
  assert.deepEqual(brief(run({ A: [['a', 1], ['b', 2], ['c', 3], ['Sub', '=SUM(B1:B3)'], ['d', 4], ['e', 5], ['f', 6], ['Sub', '=SUM(B5:B7)'], ['All', '=B4+B8']] })), []);
});

test('category totals without a grand total are fine', () => {
  assert.deepEqual(brief(run({ A: [['T', 5], ['T', 6], ['T', 7], ['F', 8], ['F', 9], [], ['T', '=SUMIF(A1:A5,A7,B1:B5)'], ['F', '=SUMIF(A1:A5,A8,B1:B5)']] })), []);
});

test('A1+A2+A3 total that leaves one out', () => {
  const t = run({ A: [['a', 1], ['b', 2], ['c', 3], ['d', 4], ['Total', '=B1+B2+B3']] });
  assert.deepEqual(brief(t), ['range B4']);
  assert.equal(t.findings[0].after, 10);
});

test('MAX, MIN, IF and ROUND do not hide numbers that count', () => {
  assert.deepEqual(brief(run({ A: [['a', 10], ['b', 20], ['c', 30], ['d', 4], ['Max', '=MAX(B1:B4)'], ['Min', '=MIN(B1:B4)'], ['Bonus', '=IF(SUM(B1:B4)>1000,1,0)'], ['Rounded', '=ROUND(SUM(B1:B4),-3)']] })), []);
});

test('formulas that cannot be recalculated never cause a finding', () => {
  const t = run({ A: [['a', 1], ['b', 2], ['c', 3], ['d', 4], ['Odd', '=MADEUP(B4)'], ['Total', '=SUM(B1:B3)']] });
  assert.equal(t.unsure.length, 1);
  assert.ok(!t.findings.some((f) => f.cells.includes('0:3:1')));
});

test('works across sheets with awkward names', () => {
  const t = run({ "Bob's 2026": [['a', 1], ['b', 2], ['c', 3], ['d', 4]], '2025': [['Total', "='Bob''s 2026'!B1"], ['Sum', "=SUM('Bob''s 2026'!B1:B3)"]] });
  assert.deepEqual(brief(t), ["range Bob's 2026!B4".replace("Bob's 2026!", '')]);
  assert.equal(t.findings[0].fix[0].f, "SUM('Bob''s 2026'!B1:B4)");
});

test('named ranges are understood', () => {
  const t = run({ A: [['a', 1], ['b', 2], ['c', 3], ['Total', '=SUM(costs)']] }, (wb) => { wb.Workbook = { Names: [{ Name: 'costs', Ref: 'A!$B$1:$B$3' }] }; });
  assert.deepEqual(brief(t), []);
  assert.equal(t.value('0:3:1'), 6);
});

test('a workbook full of RAND and TODAY does not crash or raise alarms', () => {
  assert.deepEqual(brief(run({ A: [['a', 1], ['b', 2], ['c', 3], ['Total', '=SUM(B1:B3)*RAND()'], ['Now', '=TODAY()']] })), []);
});

test('text that looks like a number', () => {
  assert.equal(S.textToNumber('40,000'), 40000);
  assert.equal(S.textToNumber('₹ 1,20,000.50'), 120000.5);
  assert.equal(S.textToNumber('18%'), 0.18);
  assert.equal(S.textToNumber('0071'), null);
  assert.equal(S.textToNumber('9876543210'), null);
  assert.equal(S.textToNumber('Room 4'), null);
});

test('copying a formula shifts it the way Excel does', () => {
  assert.equal(S.shiftFormula('C8*$D$2+LOG10(E8)&"A1"', 1, 0), 'C9*$D$2+LOG10(E9)&"A1"');
  assert.equal(S.shiftFormula("SUM('My Tab'!A1:$B2)", 2, 1), "SUM('My Tab'!B3:$B4)");
});

test('Excel table references become normal ranges', () => {
  const tables = { costs: { sheet: 'A', c1: 0, c2: 2, r1: 1, r2: 9, top: 0, bottom: 9, cols: ['item', 'qty', 'unit price'] } };
  assert.equal(S.expandTables('SUM(Costs[Unit Price])', tables, 'B', 0, 0), "SUM('A'!$C$2:$C$10)");
  assert.equal(S.expandTables('[@Qty]*[@[Unit Price]]', tables, 'A', 3, 1), '$B$4*$C$4');
  assert.equal(S.expandTables('Costs[[#This Row],[Qty]]*2', tables, 'A', 3, 1), '$B$4*2');
});

test('clear messages for files it cannot use', () => {
  assert.throws(() => S.analyze(new TextEncoder().encode('a,b\n1,2')), /needs an \.xlsx file/);
  assert.throws(() => S.analyze(new Uint8Array([0xd0, 0xcf, 0x11, 0xe0])), /old \.xls/);
  assert.throws(() => S.analyze(new Uint8Array([0x50, 0x4b, 3, 4, 0, 0])), /could not be read/);
  assert.throws(() => run({ A: [[1, 2]] }), /no formulas/);
});

test('a weights row in a gradebook is a setting, not a missed student', () => {
  const rows = [['Student', 'Test', 'Exam', 'Final'], ['Weight', 0.4, 0.6]];
  for (let i = 3; i < 13; i++) rows.push(['S' + i, 50 + i, 60 + i, '=SUMPRODUCT(B' + i + ':C' + i + ',$B$2:$C$2)']);
  rows.push(['Average', '=AVERAGE(B3:B12)', '=AVERAGE(C3:C12)', '=AVERAGE(D3:D12)']);
  assert.deepEqual(brief(run({ A: rows })), []);
});

test('an unused note among forecast settings is not reported', () => {
  assert.deepEqual(brief(run({ A: [['Price', 100], ['Units', 500], ['Cost', 60], ['Founded', 2019], [], ['Sales', '=B1*B2', '=B6*1.1', '=C6*1.1'], ['Costs', '=B2*B3', '=B7*1.1', '=C7*1.1'], ['Profit', '=B6-B7', '=C6-C7', '=D6-D7'], ['All', '=SUM(B8:D8)']] })), []);
});

test('an item added below the total is reported without a risky automatic fix', () => {
  const t = run({ A: [['a', 2, 5, '=B1*C1'], ['b', 3, 5, '=B2*C2'], ['c', 4, 5, '=B3*C3'], ['Total', null, null, '=SUM(D1:D3)'], ['late', 6, 5, '=B5*C5']] });
  assert.deepEqual(brief(t), ['range B5+C5']);
  assert.ok(!t.findings[0].fix);
});

test('a misspelled category is fixed even when it is the only item in it', () => {
  const t = run({ A: [['Venue', 5], ['Venue', 6], ['Venue', 7], ['Travel', 8], ['Travel', 9], ['Fod', 4], [], ['Venue', '=SUMIF(A1:A6,A8,B1:B6)'], ['Travel', '=SUMIF(A1:A6,A9,B1:B6)'], ['Food', '=SUMIF(A1:A6,A10,B1:B6)'], ['All', '=SUM(B8:B10)']] });
  assert.deepEqual(brief(t), ['category B6']);
  assert.equal(t.findings[0].fix[0].v, 'Food');
  assert.equal(t.findings[0].after, 39);
});

test('category typo is found when there is no grand total', () => {
  const t = run({ A: [['Venue', 5], ['Food', 6], ['Travel', 7], ['Venue', 8], ['Food', 9], ['Travel ', 4], ['Venue', 3], ['Travel', 2], [], ['Venue', '=SUMIF(A1:A8,A10,B1:B8)'], ['Food', '=SUMIF(A1:A8,A11,B1:B8)'], ['Travel', '=SUMIF(A1:A8,A12,B1:B8)']] });
  assert.deepEqual(brief(t), ['category B6']);
  assert.equal(t.findings[0].after, 13);
});

test('a label that fits no category is reported without guessing a fix', () => {
  const t = run({ A: [['Venue', 5], ['Food', 6], ['Venue', 7], ['Food', 8], ['Food', 9], ['Insurance', 4], [], ['Venue', '=SUMIF(A1:A6,A8,B1:B6)'], ['Food', '=SUMIF(A1:A6,A9,B1:B6)'], ['All', '=SUM(B8:B9)']] });
  assert.deepEqual(brief(t), ['category B6']);
  assert.ok(!t.findings[0].fix);
});
