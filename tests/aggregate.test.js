// Code.gs の純粋な関数(サンプル作成・集計)を Node.js で確かめる。実行: node --test tests/
const test = require('node:test');
const assert = require('node:assert');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

const ctx = {};
vm.createContext(ctx);
vm.runInContext(fs.readFileSync(path.join(__dirname, '..', 'src', 'Code.gs'), 'utf8') +
  '\nthis.buildSampleRows_ = buildSampleRows_; this.aggregate_ = aggregate_; this.latestMonth_ = latestMonth_; this.CONFIG = CONFIG;', ctx);
const { buildSampleRows_, aggregate_, latestMonth_ } = ctx;

test('サンプルデータは行数どおりで、同じ種なら同じ内容', () => {
  const a = buildSampleRows_(500, '2026-11', 12);
  const b = buildSampleRows_(500, '2026-11', 12);
  assert.strictEqual(a.length, 500);
  assert.deepStrictEqual(a.map(String), b.map(String));
  for (const r of a) {
    assert.strictEqual(r[0].getMonth(), 10);
    assert.strictEqual(r[5], r[3] * r[4]);
  }
});

test('担当者別・商品別の合計が明細の合計と一致する', () => {
  const rows = buildSampleRows_(5000, '2026-11', 12);
  const sum = rows.reduce((s, r) => s + r[5], 0);
  const agg = aggregate_(rows, '2026-11');
  assert.strictEqual(agg.rows, 5000);
  assert.strictEqual(agg.total, sum);
  assert.strictEqual(agg.staffTotals.reduce((a, b) => a + b, 0), sum);
  assert.strictEqual(agg.productTotals.reduce((a, b) => a + b, 0), sum);
  const cells = agg.matrix.flat().reduce((a, b) => a + b, 0);
  assert.strictEqual(cells, sum);
});

test('小さな例で表の中身が正しい・売上の多い順に並ぶ', () => {
  const d = new Date(2026, 10, 3);
  const agg = aggregate_([
    [d, 'A', 'X', 1, 100, 100],
    [d, 'B', 'X', 2, 100, 200],
    [d, 'B', 'Y', 1, 50, 50],
  ], '2026-11');
  assert.deepStrictEqual([...agg.staff], ['B', 'A']);
  assert.deepStrictEqual([...agg.products], ['X', 'Y']);
  assert.deepStrictEqual(JSON.parse(JSON.stringify(agg.matrix)), [[200, 50], [100, 0]]);
  assert.strictEqual(agg.total, 350);
});

test('対象月以外は数えず、壊れた行は読み飛ばす', () => {
  const agg = aggregate_([
    [new Date(2026, 10, 1), 'A', 'X', 1, 100, 100],
    [new Date(2026, 9, 30), 'A', 'X', 1, 100, 999],
    ['日付ではない', 'A', 'X', 1, 100, 100],
    [new Date(2026, 10, 2), '', 'X', 1, 100, 100],
  ], '2026-11');
  assert.strictEqual(agg.rows, 1);
  assert.strictEqual(agg.total, 100);
  assert.strictEqual(agg.skipped, 2);
});

test('いちばん新しい月を選ぶ', () => {
  assert.strictEqual(latestMonth_([[new Date(2026, 9, 5)], [new Date(2026, 10, 1)], ['x']]), '2026-11');
});
