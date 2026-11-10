// Проверка разбора диктовки и формирования Excel: node tests/run.js (нужен exceljs@4.4.0)
const assert = require('assert');
const fs = require('fs');
const path = require('path');
const ExcelJS = require('exceljs');
const P = require('../app/parser.js');
const F = require('../app/filler.js');

const sample = 'Замена колодок четыре тысячи, колодки передние семь тысяч, замена масла полторы, масло 5W30 три тысячи';
const rows = P.parse(sample);
assert.deepStrictEqual(rows, [
  { work_name: 'Замена колодок', work_price: 4000, part_name: 'Колодки передние', part_price: 7000, part_qty: 1 },
  { work_name: 'Замена масла', work_price: 1500, part_name: 'Масло 5W30', part_price: 3000, part_qty: 1 },
]);
assert.strictEqual(P.totals(rows, 1).total, 15500);
assert.strictEqual(P.totals(rows, 1.2).total, 18600);

const more = P.parse('замена фары пять тысяч сама фара пятнадцать тысяч');
assert.deepStrictEqual(more[0], { work_name: 'Замена фары', work_price: 5000, part_name: 'Фара', part_price: 15000, part_qty: 1 });
const qty = P.parse('Замена свечей 3 000 рублей, свечи NGK 4 шт по 1200');
assert.strictEqual(qty[0].part_qty, 4); assert.strictEqual(qty[0].part_price, 1200);

(async () => {
  const tpl = fs.readFileSync(path.join(__dirname, '../app/template.xlsx'));
  const res = await F.fill(ExcelJS, tpl, { org_name: 'СТО', date: '10.11.2026' }, rows);
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(res.buffer);
  assert.deepStrictEqual(wb.worksheets.map((w) => w.name), ['База', '+12%', '+20%', '+32%']);
  const expect = { 'База': 15500, '+12%': 17360, '+20%': 18600, '+32%': 20460 };
  for (const ws of wb.worksheets) {
    const n = ws.getCell('N11').value;
    assert.strictEqual(n.formula, 'SUM(N9:N10)');
    assert.strictEqual(n.result, expect[ws.name], ws.name);
  }
  console.log('OK: разбор и Excel проверены');
})().catch((e) => { console.error(e); process.exit(1); });
