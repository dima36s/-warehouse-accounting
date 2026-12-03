// Проверка выгрузки в Excel: книга собирается, в ней есть нужные части, формулы и итоги.
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const JSZip = require('../vendor/jszip.min.js');
const calc = require('../js/calc.js');
const xlsx = require('../js/xlsx.js');
const report = require('../js/report.js');
const sample = require('../js/sample.js');

let n = 0;
const data = sample.buildSample(() => 'id' + n++, 'ООО Ромашка');
const client = data.clients[0];

async function unzip(book) {
  const buf = await xlsx.pack(JSZip, book.sheets, { title: book.title }, 'nodebuffer');
  if (process.env.XLSX_OUT) {
    fs.writeFileSync(path.join(process.env.XLSX_OUT, book.fileName), buf);
  }
  return JSZip.loadAsync(buf);
}

test('месячный отчёт: части книги, формулы и итоги', async () => {
  const r = calc.computeMonth(client, data.operations, '2026-11');
  const book = report.monthWorkbook(client, r);
  assert.equal(book.fileName, 'Склад Ноябрь 2026 ООО Ромашка.xlsx');

  const zip = await unzip(book);
  for (const p of ['[Content_Types].xml', '_rels/.rels', 'xl/workbook.xml', 'xl/styles.xml',
    'xl/_rels/workbook.xml.rels', 'xl/worksheets/sheet1.xml']) {
    assert.ok(zip.file(p), 'нет части ' + p);
  }
  const sheet = await zip.file('xl/worksheets/sheet1.xml').async('string');
  // первая строка хранения: 01.11–03.11, формулы дней и суммы
  assert.match(sheet, /<c r="C6" s="\d+"><f>B6-A6<\/f><v>2<\/v><\/c>/);
  assert.match(sheet, /<c r="F6" s="\d+"><f>C6\*D6\*E6<\/f><v>2340<\/v><\/c>/);
  // итог хранения, услуг и общий
  assert.match(sheet, /<f>SUM\(F6:F18\)<\/f><v>70250<\/v>/);
  assert.match(sheet, /<f>SUM\(I\d+:L\d+\)<\/f><v>28050<\/v>/);
  assert.match(sheet, /<v>98300<\/v>/);
  // остаток пересчитывается формулой от предыдущей строки
  assert.match(sheet, /<c r="M7" s="\d+"><f>M6\+K7-J7<\/f><v>42<\/v><\/c>/);
  const wb = await zip.file('xl/workbook.xml').async('string');
  assert.match(wb, /<sheet name="Ноябрь 2026"/);
});

test('все клиенты: сводка + лист на каждого клиента', async () => {
  const other = calc.newClient('c2', 'ИП Иванов: склад/2');
  other.openingBalances['2026-11'] = 10;
  const book = report.allClientsWorkbook([client, other], data.operations, '2026-11');
  const zip = await unzip(book);
  const wb = await zip.file('xl/workbook.xml').async('string');
  assert.match(wb, /<sheet name="Сводка"/);
  assert.match(wb, /<sheet name="ООО Ромашка"/);
  assert.match(wb, /<sheet name="ИП Иванов  склад 2"/); // запрещённые символы заменены
  const s1 = await zip.file('xl/worksheets/sheet1.xml').async('string');
  assert.match(s1, /<v>98300<\/v>/);
});

test('доходы за год', async () => {
  const book = report.yearWorkbook([client], data.operations, 2026);
  const zip = await unzip(book);
  const s = await zip.file('xl/worksheets/sheet1.xml').async('string');
  assert.match(s, /Ноябрь/);
  // ноябрь 98 300 + декабрь: 87 паллет переходят и лежат весь месяц (31 × 87 × 60)
  assert.match(s, new RegExp('<f>SUM\\(D4:D15\\)</f><v>' + (98300 + 31 * 87 * 60) + '</v>'));
});

test('имена листов: длина и уникальность', () => {
  const used = new Set();
  assert.equal(xlsx.sanitizeSheetName('a'.repeat(40), used).length, 31);
  assert.equal(xlsx.sanitizeSheetName('Склад', used), 'Склад');
  assert.equal(xlsx.sanitizeSheetName('склад', used), 'склад (2)');
});

test('XML экранируется', async () => {
  const ws = new xlsx.Sheet('Тест');
  ws.set(1, 1, 'A & B <c> "d"', 'text');
  const files = xlsx.buildFiles([ws]);
  assert.match(files['xl/worksheets/sheet1.xml'], /A &amp; B &lt;c&gt; &quot;d&quot;/);
  assert.ok(os.tmpdir());
});
