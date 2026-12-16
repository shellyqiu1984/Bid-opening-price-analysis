import assert from 'node:assert/strict';
import fs from 'node:fs';
import { createRequire } from 'node:module';

const require = createRequire(import.meta.url);
const XLSX = require('../xlsx-lite.js');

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

async function testAsync(name, fn) {
  try {
    await fn();
    passed += 1;
    console.log(`  ✓ ${name}`);
  } catch (err) {
    failures.push({ name, err });
    console.log(`  ✗ ${name}\n    ${err.message}`);
  }
}

test('parseDelimited：Tab / 逗号 / 引号 / 引号内换行', () => {
  assert.deepEqual(XLSX.parseDelimited('a\tb\n1\t2'), [['a', 'b'], ['1', '2']]);
  assert.deepEqual(XLSX.parseDelimited('"甲,公司",100\n"乙""公司",200'), [['甲,公司', '100'], ['乙"公司', '200']]);
  assert.deepEqual(XLSX.parseDelimited('"a\nb",1'), [['a\nb', '1']]);
});

test('写入的 xlsx 以 PK 开头', () => {
  const bytes = XLSX.writeWorkbook([{ name: '测试', rows: [['a', 1]] }]);
  assert.equal(bytes[0], 0x50);
  assert.equal(bytes[1], 0x4b);
  assert.ok(bytes.length > 500);
});

await testAsync('读取真实 xlsx（sharedStrings + 多工作表）', async () => {
  const bytes = fs.readFileSync(new URL('./fixtures/sample.xlsx', import.meta.url));
  const wb = await XLSX.readWorkbook(bytes);
  assert.equal(wb.sheets.length, 2);
  assert.equal(wb.sheets[0].name, '开标记录');
  assert.equal(wb.sheets[1].name, '说明');
  assert.deepEqual(wb.sheets[0].rows[0], ['分标名称', '分包名称', '投标人名称', '投标价格(万元)']);
  assert.deepEqual(wb.sheets[0].rows[1], ['分标A', '包1', '华能电气', 1080]);
  assert.equal(wb.sheets[0].rows[2][3], 1125.5);
  assert.equal(wb.sheets[0].rows[5][2], '异常报价');
  assert.equal(wb.sheets[0].rows[5][3], 0.5);
  assert.equal(wb.sheets[1].rows[0][0], '测试工作表');
});

await testAsync('写出后重新读入，值一致', async () => {
  const bytes = XLSX.writeWorkbook([
    {
      name: '评标结果',
      rows: [
        ['排名', '投标人', '最终得分'],
        [1, '甲', 39.94],
        [2, '乙', 0],
        ['合计', '', 39.94]
      ]
    },
    {
      name: '汇总',
      rows: [['标包数', 2], ['总投标人', 3]]
    }
  ]);
  const wb = await XLSX.readWorkbook(bytes);
  assert.equal(wb.sheets.length, 2);
  assert.equal(wb.sheets[0].name, '评标结果');
  assert.equal(wb.sheets[1].name, '汇总');
  assert.deepEqual(wb.sheets[0].rows[0], ['排名', '投标人', '最终得分']);
  assert.deepEqual(wb.sheets[0].rows[1], [1, '甲', 39.94]);
  assert.equal(wb.sheets[0].rows[2][2], 0);
  assert.equal(wb.sheets[1].rows[1][1], 3);
});

await testAsync('工作表名称非法字符被替换', async () => {
  const bytes = XLSX.writeWorkbook([{ name: '包1/2:测试*?', rows: [['a']] }]);
  const wb = await XLSX.readWorkbook(bytes);
  assert.equal(wb.sheets[0].name, '包1_2_测试__');
});

await testAsync('空工作表可写可读', async () => {
  const bytes = XLSX.writeWorkbook([{ name: '空表', rows: [] }]);
  const wb = await XLSX.readWorkbook(bytes);
  assert.equal(wb.sheets[0].name, '空表');
  assert.equal(wb.sheets[0].rows.length, 0);
});

await testAsync('读取百分比格式并保留 pct 标记', async () => {
  const Book = require('../vendor/xlsx.full.min.js');
  const book = Book.utils.book_new();
  const sheet = Book.utils.aoa_to_sheet([
    ['分标名称', '分包名称', '投标人名称', '折扣率'],
    ['分标A', '包1', '甲公司', 0.85],
    ['', '', '乙公司', '85%'],
    ['', '', '丙公司', 0.9]
  ]);
  sheet['D2'].z = '0.00%';
  sheet['D4'].z = '0.00%';
  Book.utils.book_append_sheet(book, sheet, '开标记录');
  const bytes = Book.write(book, { type: 'buffer', bookType: 'xlsx' });
  const wb = await XLSX.readWorkbook(bytes);
  const sh = wb.sheets[0];
  assert.equal(sh.rows[1][3], 0.85);       // Excel 百分比单元格底层值
  assert.equal(sh.pct[1][3], true);        // 0.00% 格式
  assert.equal(sh.pct[2][3], false);       // 文本 85% 不带百分比格式
  assert.equal(sh.pct[3][3], true);
});

await testAsync('读取旧版 .xls（按需 SheetJS）', async () => {
  const Book = require('../vendor/xlsx.full.min.js');
  const wb = Book.utils.book_new();
  const ws = Book.utils.aoa_to_sheet([['投标人名称', '投标价格'], ['甲公司', 100], ['乙公司', 200]]);
  Book.utils.book_append_sheet(wb, ws, '开标记录');
  const bytes = Book.write(wb, { type: 'buffer', bookType: 'biff8' });
  const read = await XLSX.readXlsWorkbook(new Uint8Array(bytes));
  assert.equal(read.sheets.length, 1);
  assert.equal(read.sheets[0].name, '开标记录');
  assert.deepEqual(read.sheets[0].rows[0], ['投标人名称', '投标价格']);
  assert.equal(read.sheets[0].rows[1][1], 100);
});

console.log(`\n结果：${passed} 通过，${failures.length} 失败\n`);
if (failures.length) process.exit(1);
