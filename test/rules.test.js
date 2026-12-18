const test = require('node:test');
const assert = require('node:assert');
const R = require('../src/Rules.js');

const today = new Date(2026, 11, 18);
const rows = [
  ['Item', 'Owner', 'Stock', 'Due', 'Status'],
  ['Blue mug', 'Ann', 3, new Date(2026, 11, 20), 'open'],
  ['Red mug', 'Bob', '12', new Date(2026, 11, 30), 'Done'],
  ['', '', '', '', ''],
  ['Green mug', '', '1.250,50', new Date(2026, 11, 10), 'open'],
];

test('colIndex converts letters and rejects junk', () => {
  assert.strictEqual(R.colIndex('A'), 0);
  assert.strictEqual(R.colIndex('c'), 2);
  assert.strictEqual(R.colIndex('AB'), 27);
  assert.throws(() => R.colIndex('1'));
});

test('numbers in EU and US formats are parsed', () => {
  assert.strictEqual(R.toNumber('1.250,50'), 1250.5);
  assert.strictEqual(R.toNumber('1,250.50'), 1250.5);
  assert.strictEqual(R.toNumber('€ 12'), 12);
});

test('evaluate: lt, contains, empty, due_within, skips blank rows, returns sheet row numbers', () => {
  assert.deepStrictEqual(R.evaluate({ column: 'C', op: 'lt', value: 5 }, rows, today).map(m => m.row), [2]);
  assert.deepStrictEqual(R.evaluate({ column: 'C', op: 'gt', value: 100 }, rows, today).map(m => m.row), [5]);
  assert.deepStrictEqual(R.evaluate({ column: 'E', op: 'eq', value: 'done' }, rows, today).map(m => m.row), [3]);
  assert.deepStrictEqual(R.evaluate({ column: 'B', op: 'empty' }, rows, today).map(m => m.row), [5]);
  // due within 3 days includes overdue (row 5) and the 20th (row 2), not the 30th
  assert.deepStrictEqual(R.evaluate({ column: 'D', op: 'due_within', value: 3 }, rows, today).map(m => m.row), [2, 5]);
  assert.strictEqual(R.evaluate({ column: 'C', op: 'lt', value: 5 }, rows, today)[0].label, 'Blue mug');
});

test('newMatches alerts once, forgets rows that stop matching, then alerts again', () => {
  let state = {};
  const a = [{ row: 2, label: 'Blue mug', value: 3 }];
  let r = R.newMatches('r1', a, state); state = r.state;
  assert.strictEqual(r.fresh.length, 1);
  r = R.newMatches('r1', a, state); state = r.state;
  assert.strictEqual(r.fresh.length, 0, 'no repeat while still matching');
  r = R.newMatches('r1', [], state); state = r.state;
  r = R.newMatches('r1', a, state);
  assert.strictEqual(r.fresh.length, 1, 'alerts again after recovering');
});

test('validateRule enforces plan limits and required values', () => {
  const ok = { sheet: 'S', column: 'C', op: 'lt', value: '5' };
  assert.deepStrictEqual(R.validateRule(ok, 'free', 0), []);
  assert.match(R.validateRule(ok, 'free', 1).join(), /allows 1 rule/);
  assert.match(R.validateRule({ ...ok, mode: 'digest' }, 'free', 0).join(), /Pro/);
  assert.match(R.validateRule({ ...ok, channel: 'telegram' }, 'free', 0).join(), /Pro/);
  assert.deepStrictEqual(R.validateRule({ ...ok, mode: 'digest', channel: 'telegram' }, 'pro', 10), []);
  assert.match(R.validateRule({ ...ok, value: '' }, 'pro', 0).join(), /needs a value/);
  assert.match(R.validateRule({ ...ok, value: 'abc' }, 'pro', 0).join(), /number/);
  assert.match(R.validateRule({ ...ok, column: '7' }, 'pro', 0).join(), /Column/);
});

test('buildMessage: null when nothing, caps rows at 20', () => {
  assert.strictEqual(R.buildMessage('F', 'u', [{ rule: { sheet: 'S', column: 'C', op: 'lt', value: 5 }, matches: [] }], 'alert'), null);
  const many = Array.from({ length: 25 }, (_, i) => ({ row: i + 2, label: 'x' + i, value: i }));
  const m = R.buildMessage('Stock', 'https://docs.google.com/x', [{ rule: { sheet: 'S', column: 'C', op: 'lt', value: 5 }, matches: many }], 'digest');
  assert.match(m.subject, /^Daily digest: 25 row\(s\) in "Stock"/);
  assert.match(m.text, /and 5 more/);
  assert.match(m.text, /https:\/\/docs.google.com\/x/);
});

test('demo page uses the same rules engine as the add-on', () => {
  const fs = require('node:fs');
  const path = require('node:path');
  const a = fs.readFileSync(path.join(__dirname, '..', 'src', 'Rules.js'), 'utf8');
  const b = fs.readFileSync(path.join(__dirname, '..', 'docs', 'rules.js'), 'utf8');
  assert.strictEqual(a, b, 'run: cp src/Rules.js docs/rules.js');
});
