import assert from 'node:assert/strict';
import { createRequire } from 'node:module';

const require = createRequire(import.meta.url);
const P = require('../parse-common.js');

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

function approx(actual, expected, tol = 1e-9) {
  assert.ok(Math.abs(actual - expected) <= tol, `期望 ${expected}，实际 ${actual}`);
}

test('表头单位识别', () => {
  assert.equal(P.headerUnit('投标价格（万元）'), 'wan');
  assert.equal(P.headerUnit('投标价格(元)'), 'yuan');
  assert.equal(P.headerUnit('折扣率(%)'), 'pct');
  assert.equal(P.headerUnit('投标价格'), '');
});

test('金额：元 / 万元 / 万 自动换算', () => {
  approx(P.parsePrice('1,234.56万元', {}), 1234.56);
  approx(P.parsePrice('1234.56万', {}), 1234.56);
  approx(P.parsePrice('12345600元', {}), 1234.56);
  approx(P.parsePrice('￥1,234.56', {}), 1234.56);
  approx(P.parsePrice(12345600, { unit: 'yuan' }), 1234.56);
  approx(P.parsePrice(1234.56, { unit: 'wan' }), 1234.56);
});

test('内蒙古（元）：万元自动放大、元保持', () => {
  approx(P.parsePrice('1.2万元', { isYuan: true }), 12000);
  approx(P.parsePrice('12000元', { isYuan: true }), 12000);
  approx(P.parsePrice(1.2, { isYuan: true, unit: 'wan' }), 12000);
  approx(P.parsePrice(12000, { isYuan: true, unit: 'yuan' }), 12000);
});

test('折扣率：百分比单元格小数自动还原，带 % 文本不二次放大', () => {
  approx(P.parsePrice(0.85, { isDiscount: true, percent: true }), 85);
  approx(P.parsePrice(0.85, { isDiscount: true }), 85);
  approx(P.parsePrice('98.5%', { isDiscount: true }), 98.5);
  approx(P.parsePrice('0.75', { isDiscount: true }), 0.75);
});

test('无效文字/占位符返回 NaN', () => {
  assert.ok(Number.isNaN(P.parsePrice('不开标', {})));
  assert.ok(Number.isNaN(P.parsePrice('(', {})));
  assert.ok(Number.isNaN(P.parsePrice('', {})));
  assert.ok(Number.isNaN(P.parsePrice(0, {})));
});

test('表头行可在标题行之后', () => {
  const rows = [
    ['某项目开标记录'],
    ['开标日期', '2026-12-15'],
    [],
    ['分标名称', '分包名称', '投标人名称', '投标价格（万元）', '折扣率'],
    ['分标A', '包1', '甲公司', '100', '95%']
  ];
  const h = P.findHeader(rows, 20);
  assert.equal(h.index, 3);
  assert.equal(h.map.section, 0);
  assert.equal(h.map.packageName, 1);
  assert.equal(h.map.bidder, 2);
  assert.equal(h.map.price, 3);
  assert.equal(h.map.rate, 4);
});

test('无表头列推断同时提供 packageName 与 pkg', () => {
  const g = P.guessColumns([
    ['分标X', '包1', '甲电缆有限公司', 100, 95],
    ['分标X', '包2', '乙电缆有限公司', 200, 94]
  ]);
  assert.equal(g.index, 0);
  assert.equal(g.map.bidder, 2);
  assert.equal(g.map.price, 3);
  assert.equal(g.map.pkg, 1);
  assert.equal(g.map.packageName, 1);
});

test('排名文字归一', () => {
  assert.equal(P.rankNumber('第一'), 1);
  assert.equal(P.rankNumber('第二名'), 2);
  assert.equal(P.rankNumber('2'), 2);
  assert.equal(P.rankNumber(''), 0);
});

test('基准价表头汇总：同值显示、不追加 %、多值提示看下表', () => {
  assert.equal(P.summarizeBasePrices([
    { base: 96.287787, baseOk: true, rate: true },
    { base: 96.287787, baseOk: true, rate: true }
  ]), '96.287787');
  assert.equal(P.summarizeBasePrices([
    { base: 100.73875, baseOk: true, rate: false },
    { base: 100.73875, baseOk: true, rate: false }
  ]), '100.73875');
  assert.equal(P.summarizeBasePrices([
    { base: 96.287787, baseOk: true, rate: true },
    { base: 97.1, baseOk: true, rate: true }
  ]), '见下表');
  assert.equal(P.summarizeBasePrices([
    { base: 96.287787, baseOk: true, rate: true },
    { base: 96.287787, baseOk: true, rate: false }
  ]), '见下表');
  assert.equal(P.summarizeBasePrices([]), '');
});

console.log(`\n结果：${passed} 通过，${failures.length} 失败\n`);
if (failures.length) process.exit(1);
