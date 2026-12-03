// Проверка расчёта на реальном листе за ноябрь 2026 (фото бумажного отчёта).
const test = require('node:test');
const assert = require('node:assert/strict');
const calc = require('../js/calc.js');
const sample = require('../js/sample.js');

function novemberData() {
  return sample.buildSample(() => 'id-' + Math.random().toString(36).slice(2));
}

test('ноябрь 2026: хранение 70 250, услуги 28 050, всего 98 300', () => {
  const data = novemberData();
  const client = data.clients[0];
  const r = calc.computeMonth(client, data.operations, '2026-11');

  assert.equal(r.opening.value, 18);
  assert.equal(r.storage.days, 30);
  assert.equal(r.storage.sum, 70250);
  assert.equal(r.services.orders.qty, 17);
  assert.equal(r.services.load.qty, 33);
  assert.equal(r.services.unload.qty, 102);
  assert.equal(r.services.repal.qty, 1);
  assert.equal(r.services.sum, 28050);
  assert.equal(r.total, 98300);
  assert.equal(r.closingBalance, 87);
  assert.deepEqual(r.warnings, []);
});

test('ноябрь 2026: периоды совпадают с бумажным листом построчно', () => {
  const data = novemberData();
  const r = calc.computeMonth(data.clients[0], data.operations, '2026-11');
  const rows = r.periods.map(p => [p.start, p.end, p.days, p.pallets, p.price, p.sum]);
  assert.deepEqual(rows, [
    ['2026-11-01', '2026-11-03', 2, 18, 65, 2340],
    ['2026-11-03', '2026-11-06', 3, 42, 60, 7560],
    ['2026-11-06', '2026-11-10', 4, 33, 65, 8580],
    ['2026-11-10', '2026-11-12', 2, 34, 65, 4420],
    ['2026-11-12', '2026-11-13', 1, 25, 65, 1625],
    ['2026-11-13', '2026-11-15', 2, 21, 65, 2730],
    ['2026-11-15', '2026-11-20', 5, 32, 65, 10400],
    ['2026-11-20', '2026-11-23', 3, 29, 65, 5655],
    ['2026-11-23', '2026-11-24', 1, 39, 60, 2340],
    ['2026-11-24', '2026-11-25', 1, 46, 60, 2760],
    ['2026-11-25', '2026-11-26', 1, 40, 60, 2400],
    ['2026-11-26', '2026-11-29', 3, 50, 60, 9000],
    ['2026-11-29', '2026-12-01', 2, 87, 60, 10440],
  ]);
});

test('остаток переносится на следующий месяц', () => {
  const data = novemberData();
  const client = data.clients[0];
  const dec = calc.computeMonth(client, data.operations, '2026-12');
  assert.equal(dec.opening.value, 87);
  assert.equal(dec.opening.source, 'carried');
  // 31 день × 87 паллет × 60 ₽
  assert.equal(dec.storage.sum, 31 * 87 * 60);
  assert.equal(dec.services.sum, 0);
});

test('ручной остаток на начало месяца важнее перенесённого', () => {
  const data = novemberData();
  const client = data.clients[0];
  client.openingBalances['2026-12'] = 10;
  const dec = calc.computeMonth(client, data.operations, '2026-12');
  assert.equal(dec.opening.value, 10);
  assert.equal(dec.opening.source, 'manual');
  assert.equal(dec.storage.sum, 31 * 10 * 65);
});

test('порог тарифа: ровно 35 паллет — уже 60 ₽', () => {
  const client = calc.newClient('c1', 'Тест');
  client.openingBalances['2026-02'] = 35;
  const r = calc.computeMonth(client, [], '2026-02');
  assert.equal(r.periods.length, 1);
  assert.equal(r.periods[0].price, 60);
  assert.equal(r.storage.sum, 28 * 35 * 60);
});

test('тарифы месяца действуют и на следующие месяцы', () => {
  const client = calc.newClient('c1', 'Тест');
  client.openingBalances['2026-01'] = 10;
  client.tariffsByMonth['2026-03'] = Object.assign({}, calc.DEFAULT_TARIFFS, { priceLow: 70 });
  assert.equal(calc.effectiveTariffs(client, '2026-02').priceLow, 65);
  assert.equal(calc.effectiveTariffs(client, '2026-03').priceLow, 70);
  assert.equal(calc.effectiveTariffs(client, '2026-05').priceLow, 70);
  const may = calc.computeMonth(client, [], '2026-05');
  assert.equal(may.storage.sum, 31 * 10 * 70);
});

test('несколько операций в один день складываются', () => {
  const client = calc.newClient('c1', 'Тест');
  client.openingBalances['2026-11'] = 0;
  const ops = [
    { id: 'a', clientId: 'c1', date: '2026-11-10', orders: 1, out: 0, in: 20, repal: 0 },
    { id: 'b', clientId: 'c1', date: '2026-11-10', orders: 1, out: 5, in: 0, repal: 0 },
  ];
  const r = calc.computeMonth(client, ops, '2026-11');
  assert.equal(r.dailyRows.length, 1);
  assert.deepEqual(
    [r.dailyRows[0].orders, r.dailyRows[0].out, r.dailyRows[0].in, r.dailyRows[0].balance],
    [2, 5, 20, 15]
  );
  // 1–9 ноября пусто (0 паллет) — строки нет; с 10 по 30 — 21 день × 15 × 65
  assert.equal(r.periods.length, 1);
  assert.equal(r.storage.sum, 21 * 15 * 65);
});

test('отрицательный остаток даёт предупреждение и не считается в хранение', () => {
  const client = calc.newClient('c1', 'Тест');
  client.openingBalances['2026-11'] = 5;
  const ops = [{ id: 'a', clientId: 'c1', date: '2026-11-20', orders: 1, out: 8, in: 0, repal: 0 }];
  const r = calc.computeMonth(client, ops, '2026-11');
  assert.equal(r.warnings.length, 1);
  assert.equal(r.closingBalance, -3);
  assert.equal(r.storage.sum, 19 * 5 * 65);
});

test('операции других клиентов не учитываются', () => {
  const data = novemberData();
  const other = calc.newClient('other', 'Другой');
  data.operations.push({ id: 'x', clientId: 'other', date: '2026-11-05', orders: 3, out: 0, in: 100, repal: 0 });
  const r = calc.computeMonth(data.clients[0], data.operations, '2026-11');
  assert.equal(r.total, 98300);
  const r2 = calc.computeMonth(other, data.operations, '2026-11');
  assert.equal(r2.services.orders.qty, 3);
});

test('служебные функции месяца', () => {
  assert.equal(calc.daysInMonth(2026, 2), 28);
  assert.equal(calc.daysInMonth(2028, 2), 29);
  assert.equal(calc.addMonths('2026-12', 1), '2027-01');
  assert.equal(calc.addMonths('2026-01', -1), '2025-12');
  assert.equal(calc.formatDate('2026-11-03'), '03.11.2026');
  assert.equal(calc.monthTitle('2026-11'), 'Ноябрь 2026');
});
