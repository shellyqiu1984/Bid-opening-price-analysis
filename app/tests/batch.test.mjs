import assert from 'node:assert/strict';
import { createRequire } from 'node:module';

const require = createRequire(import.meta.url);
const E = require('../batch-engine.js');

let passed = 0;
const failures = [];

function test(name, fn) {
  try {
    fn();
    passed += 1;
    console.log(`  ✓ ${name}`);
  } catch (err) {
    failures.push({ name, err });
    console.log(`  ✗ ${name}\n    ${err.message}`);
  }
}

function approx(actual, expected, tol = 1e-6, msg = '') {
  assert.ok(Math.abs(actual - expected) <= tol, `${msg} 期望 ${expected}，实际 ${actual}`);
}

const baseParams = {
  w1: -15, w2: 10, n1: 2, n2: 0.1,
  cRate: 0, floatDir: 'minus', cap: 0, weight: 40, round2: true
};

function rows(prices) {
  return prices.map((v, i) => ({ bidder: 'B' + i, price: v, section: 'S', packageName: 'P' }));
}

function calc(prices, extra) {
  return E.computePackage(rows(prices), { ...baseParams, ...(extra || {}) });
}

console.log('\n[基准价与区间]');

test('≤5 家：不剔除，区间外报价不进入 A2', () => {
  const r = calc([100, 105, 120, 130]);
  assert.equal(r.validCount, 4);
  assert.equal(r.cutHigh, 0);
  assert.equal(r.cutLow, 0);
  assert.equal(r.poolCount, 4);
  approx(r.a1, 113.75);
  assert.equal(r.effectiveCount, 3);
  approx(r.a2, 108.333333, 1e-5);
  approx(r.base, 108.333333, 1e-5);
});

test('6–10 家：去最高、最低各 1 家', () => {
  const r = calc([100, 101, 102, 103, 104, 200]);
  assert.equal(r.cutHigh, 1);
  assert.equal(r.cutLow, 1);
  assert.equal(r.poolCount, 4);
  approx(r.a1, 102.5);
  assert.equal(r.effectiveCount, 4);
  approx(r.a2, 102.5);
  approx(r.base, 102.5);
});

test('W1 为负值：区间下限按 A1 下浮', () => {
  const r = calc([100, 105, 120, 130], { w1: -15, w2: 10 });
  approx(r.range.lo, 113.75 * 0.85);
  approx(r.range.hi, 113.75 * 1.10);
});

test('区间内 0 家时取剩余全部', () => {
  const r = calc([100, 1000], { w1: -15, w2: 10 });
  assert.equal(r.fallback, true);
  assert.equal(r.effectiveCount, 2);
  approx(r.a2, 550);
  approx(r.base, 550);
});

test('有效投标人标记：被剔除的极值与区间外为 false', () => {
  const r1 = calc([100, 101, 102, 103, 104, 200]);
  const by1 = Object.fromEntries(r1.rows.map(x => [x.price, x]));
  assert.equal(by1[100].effective, false);
  assert.equal(by1[200].effective, false);
  assert.equal(by1[101].effective, true);

  const r2 = calc([100, 105, 120, 130]);
  const by2 = Object.fromEntries(r2.rows.map(x => [x.price, x]));
  assert.equal(by2[130].effective, false);
  assert.equal(by2[120].effective, true);
});

test('基准价 = A2 × (1 − C)', () => {
  const r = calc([100, 110, 120], { cRate: 2, floatDir: 'minus' });
  approx(r.a2, 110);
  approx(r.base, 107.8);
  approx(r.factor, 0.98);
});

test('基准价 = A2 × (1 + C) 与带符号 C 等价', () => {
  const a = calc([100, 110, 120], { cRate: 2, floatDir: 'plus' });
  const b = calc([100, 110, 120], { cRate: -2, floatDir: 'plus' });
  approx(a.base, 110 * 1.02);
  approx(b.base, 110 * 0.98);
  approx(b.base, calc([100, 110, 120], { cRate: 2, floatDir: 'minus' }).base);
});

console.log('\n[废标与异常报价]');

test('超过最高投标价：废标且不参与人数与均值', () => {
  const r = calc([900, 1100, 950, 1200], { cap: 1000 });
  assert.equal(r.count, 4);
  assert.equal(r.validCount, 2);
  assert.equal(r.capInvalid, 2);
  assert.equal(r.rows.filter(x => x.reason === '超最高投标价').length, 2);
  approx(r.a1, 925);
});

test('异常低价：比其余均价低 1000 倍以上', () => {
  const r = calc([1000, 1005, 1010, 0.5]);
  assert.equal(r.abnormalCount, 1);
  assert.equal(r.rows.find(x => x.price === 0.5).reason, '异常报价');
  assert.equal(r.validCount, 3);
});

test('异常高价：比其余均价高 1000 倍以上', () => {
  const r = calc([1000, 1005, 1010, 2000000]);
  assert.equal(r.abnormalCount, 1);
  assert.equal(r.rows.find(x => x.price === 2000000).reason, '异常报价');
});

test('两家报价互相极端时，只剔除更异常的一家', () => {
  const r = calc([0.1, 300], { cRate: 0.75 });
  assert.equal(r.abnormalCount, 1);
  assert.equal(r.rows.find(x => x.price === 0.1).reason, '异常报价');
  assert.equal(r.validCount, 1);
  approx(r.base, 300 * 0.9925);
});

test('全部超限价时无有效投标人', () => {
  const r = calc([1100, 1200], { cap: 1000 });
  assert.equal(r.validCount, 0);
  assert.equal(r.baseOk, false);
  assert.ok(r.rows.every(x => x.rank === null));
  assert.ok(r.warnings.some(w => w.level === 'error'));
});

console.log('\n[区间平均价浮动法 · 折扣率]');

const rateParams = {
  method: 'interval_rate', w1: -15, w2: 10, n1: 15, n2: 3,
  cRate: 0, floatDir: 'minus', rateCap: 100, weight: 40, round2: true
};

function calcRate(values, extra) {
  return E.computePackage(rows(values), { ...rateParams, ...(extra || {}) });
}

test('折扣率：≤5 家不去极值，按区间取有效均值', () => {
  const r = calcRate([0.70, 0.72, 0.74, 0.80]);
  assert.equal(r.unit, '%');
  assert.equal(r.limitLabel, '最高折扣率');
  approx(r.a1, 0.74, 1e-9);
  approx(r.a2, 0.74, 1e-9);
  assert.equal(r.effectiveCount, 4);
  approx(r.base, 0.74, 1e-9);
});

test('折扣率：6–10 家去最高、最低各 1 家', () => {
  const r = calcRate([0.60, 0.62, 0.64, 0.66, 0.68, 2.0]);
  assert.equal(r.cutHigh, 1);
  assert.equal(r.cutLow, 1);
  approx(r.a1, 0.65, 1e-9);
  assert.equal(r.effectiveCount, 4);
  approx(r.base, 0.65, 1e-9);
});

test('折扣率：区间内 0 家时用去极值后的均值', () => {
  const r = calcRate([0.5, 0.6, 1.0, 1.2]);
  assert.equal(r.fallback, true);
  assert.equal(r.effectiveCount, 4);
  approx(r.a1, 0.825, 1e-9);
  approx(r.base, 0.825, 1e-9);
});

test('折扣率：超过最高折扣率废标', () => {
  const r = calcRate([0.8, 0.9, 101]);
  assert.equal(r.capInvalid, 1);
  assert.equal(r.rows.find(x => x.price === 101).reason, '超最高折扣率');
  assert.equal(r.validCount, 2);
  approx(r.base, 0.85, 1e-9);
});

test('折扣率：异常报价按 100 倍判断', () => {
  const r = calcRate([0.5, 0.505, 0.51, 60]);
  assert.equal(r.abnormalCount, 1);
  assert.equal(r.rows.find(x => x.price === 60).reason, '异常报价');
  assert.equal(r.validCount, 3);
});

test('折扣率：n1/n2 扣分与价格权重', () => {
  const r = calcRate([0.99, 1.01]);
  const by = Object.fromEntries(r.rows.map(x => [x.price, x]));
  approx(r.base, 1.0, 1e-9);
  approx(by[0.99].priceScore, 97, 1e-9);
  approx(by[0.99].finalScore, 38.8, 1e-9);
  approx(by[1.01].priceScore, 85, 1e-9);
  approx(by[1.01].finalScore, 34, 1e-9);
});

test('折扣率：基准价同样按 1−C 浮动', () => {
  const r = calcRate([0.99, 1.01], { cRate: 0.75 });
  approx(r.base, 0.9925, 1e-9);
});

console.log('\n[价格得分]');

test('n1 / n2 分段扣分与价格权重', () => {
  const r = calc([100, 110, 90], { w2: 20, weight: 40, n1: 2, n2: 0.1 });
  const by = Object.fromEntries(r.rows.map(x => [x.price, x]));
  approx(by[110].priceScore, 80, 1e-9);
  approx(by[110].finalScore, 32, 1e-9);
  approx(by[90].priceScore, 99, 1e-9);
  approx(by[90].finalScore, 39.6, 1e-9);
});

test('价格分最低按 0 分计', () => {
  const r = calc([100, 200], { w1: -40, w2: 30, n1: 2, n2: 0.1 });
  const by = Object.fromEntries(r.rows.map(x => [x.price, x]));
  assert.equal(by[200].priceScore, 0);
  assert.equal(by[200].finalScore, 0);
});

test('得分保留 2 位小数', () => {
  const r = calc([88.766, 111.234], { w2: 20, round2: true });
  const p = r.rows.find(x => x.price === 111.234);
  assert.equal(p.priceScore, 77.53);
  assert.equal(p.finalScore, 31.01);
});

test('取消保留两位小数时保留更高精度', () => {
  const r = calc([88.766, 111.234], { w2: 20, round2: false });
  const p = r.rows.find(x => x.price === 111.234);
  approx(p.priceScore, 77.532, 1e-6);
  approx(p.finalScore, 31.0128, 1e-6);
});

console.log('\n[排名]');

test('同分并列名次：两家同分并列第 1', () => {
  const r = calc([90, 110], { w2: 20, n1: 1, n2: 1, cRate: 0 });
  approx(r.base, 100);
  assert.equal(r.rows[0].finalScore, 36);
  assert.equal(r.rows[1].finalScore, 36);
  assert.equal(r.rows[0].price, 90);
  assert.deepEqual(r.rows.map(x => x.rank), [1, 1]);
});

test('并列名次不跳号：1、1、2、2、3', () => {
  const r = calc([100, 100, 101, 101, 102], { w1: -50, w2: 50, cRate: 0 });
  assert.deepEqual(r.rows.map(x => x.rank), [1, 1, 2, 2, 3]);
});

test('三档同分：3 家第 1、2 家第 2、1 家第 3', () => {
  const r = calc([100, 100, 100, 101, 101, 102], { w1: -50, w2: 50, cRate: 0 });
  assert.deepEqual(r.rows.map(x => x.rank), [1, 1, 1, 2, 2, 3]);
});

test('废标排最后且不参与排名', () => {
  const r = calc([900, 1100, 950], { cap: 1000 });
  assert.equal(r.rows[0].valid, true);
  assert.equal(r.rows[2].valid, false);
  assert.equal(r.rows[2].rank, null);
});

console.log('\n[分组]');

test('按分标 + 分包分组，互不影响', () => {
  const data = [
    { section: '分标A', packageName: '包1', bidder: '甲', price: 100 },
    { section: '分标A', packageName: '包1', bidder: '乙', price: 110 },
    { section: '分标A', packageName: '包2', bidder: '丙', price: 200 },
    { section: '分标B', packageName: '包1', bidder: '丁', price: 300 }
  ];
  const out = E.analyzeAll(data, baseParams);
  assert.equal(out.packages.length, 3);
  assert.equal(out.totals.bidders, 4);
  const p1 = out.packages.find(x => x.section === '分标A' && x.packageName === '包1');
  approx(p1.a1, 105);
  const p2 = out.packages.find(x => x.section === '分标A' && x.packageName === '包2');
  approx(p2.a1, 200);
});

test('缺分标/分包时归入未分标/未分包', () => {
  const out = E.analyzeAll([{ bidder: '甲', price: 100 }, { bidder: '乙', price: 110 }], baseParams);
  assert.equal(out.packages.length, 1);
  assert.equal(out.packages[0].section, '未分标');
  assert.equal(out.packages[0].packageName, '未分包');
});

console.log('\n[分包排序]');

test('分包按包号自然排序（包1 < 包2 < 包10）', () => {
  const data = [
    { section: 'S', packageName: '包10', bidder: 'a', price: 100 },
    { section: 'S', packageName: '包2', bidder: 'b', price: 101 },
    { section: 'S', packageName: '包1', bidder: 'c', price: 102 },
    { section: 'S', packageName: '未分包', bidder: 'd', price: 103 }
  ];
  const out = E.analyzeAll(data, baseParams);
  assert.deepEqual(out.packages.map(p => p.packageName), ['包1', '包2', '包10', '未分包']);
});

test('分包排序无视导入顺序', () => {
  const data = [
    { section: 'S', packageName: '包6', bidder: 'a', price: 100 },
    { section: 'S', packageName: '包1', bidder: 'b', price: 101 },
    { section: 'S', packageName: '包12', bidder: 'c', price: 102 },
    { section: 'S', packageName: '包3', bidder: 'd', price: 103 }
  ];
  const out = E.analyzeAll(data, baseParams);
  assert.deepEqual(out.packages.map(p => p.packageName), ['包1', '包3', '包6', '包12']);
});

console.log('\n[参数]');

test('默认参数与浮动描述', () => {
  const p = E.normalizeParams({});
  assert.equal(p.floatDir, 'minus');
  assert.equal(p.w1, -15);
  assert.equal(p.round2, true);
  assert.equal(E.describeC(p), '下浮 0.75%');
  assert.equal(E.describeC(E.normalizeParams({ cRate: 0 })), '不下浮');
  assert.equal(E.describeC(E.normalizeParams({ cRate: -1 })), '上浮 1.00%');
});

test('参数越界被收敛', () => {
  const p = E.normalizeParams({ w1: -200, w2: 200, n1: -1, weight: 200, floatDir: 'x', abnormalFactor: 0 });
  assert.equal(p.w1, -100);
  assert.equal(p.w2, 100);
  assert.equal(p.n1, 0);
  assert.equal(p.weight, 100);
  assert.equal(p.floatDir, 'minus');
  assert.equal(p.abnormalFactor, 1);
});

console.log(`\n结果：${passed} 通过，${failures.length} 失败\n`);
if (failures.length) process.exit(1);
