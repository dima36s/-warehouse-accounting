/*
 * Раскладка отчётов в Excel. Месячный лист повторяет бумажный формат:
 * слева «Хранение паллет» (периоды), справа операции (заказы, погрузка, разгрузка,
 * перепалечивание, остаток), внизу итоги. Суммы — формулами, чтобы правки в Excel пересчитывались.
 */
(function (root, factory) {
  const isNode = typeof module === 'object' && module.exports;
  const deps = isNode
    ? { calc: require('./calc.js'), xlsx: require('./xlsx.js') }
    : { calc: root.WA.calc, xlsx: root.WA.xlsx };
  const api = factory(deps.calc, deps.xlsx);
  if (isNode) module.exports = api;
  else { root.WA.report = api; }
})(typeof self !== 'undefined' ? self : this, function (calc, xlsx) {
  'use strict';

  const { Sheet } = xlsx;
  const isInt = v => Math.round(v) === v;
  const numStyle = v => (isInt(v) ? 'int' : 'dec');
  const totalStyle = v => (isInt(v) ? 'totalInt' : 'totalDec');
  const grandStyle = v => (isInt(v) ? 'grandInt' : 'grandDec');
  const nz = v => (v ? v : null); // нули оставляем пустыми, как на бумаге

  function tariffNote(t) {
    return 'Тарифы: хранение — ' + t.priceLow + ' ₽ за паллету в сутки, если паллет меньше ' + t.threshold +
      '; от ' + t.threshold + ' паллет — ' + t.priceHigh + ' ₽. Заказ — ' + t.orderPrice +
      ' ₽, погрузка — ' + t.loadPrice + ' ₽/паллета, разгрузка — ' + t.unloadPrice +
      ' ₽/паллета, перепалечивание — ' + t.repalPrice + ' ₽/паллета.';
  }

  function fill(ws, r, c1, c2, style) {
    for (let c = c1; c <= c2; c++) ws.set(r, c, null, style);
  }

  function monthSheet(client, r, sheetName) {
    const ws = new Sheet(sheetName || client.name);
    ws.landscape = true;
    const hasNotes = r.dailyRows.some(d => d.notes.length);
    const lastCol = hasNotes ? 14 : 13;
    ws.cols([12, 12, 9, 10, 9, 13, 3, 18, 9, 12, 12, 17, 10].concat(hasNotes ? [32] : []));

    ws.set(1, 1, 'Хранение паллет — ' + r.title, 'title').merge(1, 1, 1, lastCol).height(1, 22);
    ws.set(2, 1, 'Клиент: ' + client.name, 'subtitle').merge(2, 1, 2, lastCol);

    ws.set(4, 1, 'Хранение паллет', 'bold').merge(4, 1, 4, 6);
    ws.set(4, 8, 'Заказы, погрузка, разгрузка', 'bold').merge(4, 8, 4, lastCol);
    const headL = ['С', 'По', 'Кол-во дней', 'Кол-во паллет', 'Цена, ₽', 'Сумма, ₽'];
    const headR = ['Дата', 'Заказы', 'Погрузка (отдал)', 'Разгрузка (принял)', 'Перепалечивание', 'Всего паллет']
      .concat(hasNotes ? ['Примечание'] : []);
    headL.forEach((h, i) => ws.set(5, 1 + i, h, 'header'));
    headR.forEach((h, i) => ws.set(5, 8 + i, h, 'header'));
    ws.height(5, 32);

    // ---- Левая таблица: периоды хранения
    let row = 6;
    const firstL = row;
    for (const p of r.periods) {
      ws.set(row, 1, { date: p.start }, 'date');
      ws.set(row, 2, { date: p.end }, 'date');
      ws.set(row, 3, p.days, 'int', 'B' + row + '-A' + row);
      ws.set(row, 4, p.pallets, 'int');
      ws.set(row, 5, p.price, numStyle(p.price));
      ws.set(row, 6, p.sum, numStyle(p.sum), 'C' + row + '*D' + row + '*E' + row);
      row++;
    }
    const lastL = row - 1;
    if (!r.periods.length) {
      ws.set(row, 1, 'Паллет на хранении не было', 'text');
      fill(ws, row, 2, 6, 'text');
      ws.merge(row, 1, row, 6);
      row++;
    }
    const hasP = r.periods.length > 0;
    ws.set(row, 1, 'Итого хранение', 'totalLabel');
    ws.set(row, 2, null, 'totalLabel');
    ws.merge(row, 1, row, 2);
    ws.set(row, 3, r.storage.days, 'totalInt', hasP ? 'SUM(C' + firstL + ':C' + lastL + ')' : null);
    ws.set(row, 4, null, 'totalLabel');
    ws.set(row, 5, null, 'totalLabel');
    ws.set(row, 6, r.storage.sum, totalStyle(r.storage.sum), hasP ? 'SUM(F' + firstL + ':F' + lastL + ')' : null);
    const storageRef = 'F' + row;
    const leftEnd = row;

    // ---- Правая таблица: операции по датам
    let rr = 6;
    const noteCell = (r0, text, style) => { if (hasNotes) ws.set(r0, 14, text || null, style || 'text'); };
    ws.set(rr, 8, r.opening.source === 'manual' ? 'Остаток на начало' : 'Пред. остаток', 'text');
    fill(ws, rr, 9, 12, 'text');
    ws.set(rr, 13, r.opening.value, 'int');
    noteCell(rr);
    const openRow = rr++;
    const firstR = rr;
    let prev = openRow;
    for (const d of r.dailyRows) {
      ws.set(rr, 8, { date: d.date }, 'date');
      ws.set(rr, 9, nz(d.orders), 'int');
      ws.set(rr, 10, nz(d.out), 'int');
      ws.set(rr, 11, nz(d.in), 'int');
      ws.set(rr, 12, nz(d.repal), 'int');
      ws.set(rr, 13, d.balance, 'int', 'M' + prev + '+K' + rr + '-J' + rr);
      noteCell(rr, d.notes.join('; '));
      prev = rr++;
    }
    const lastR = rr - 1;
    const hasD = r.dailyRows.length > 0;
    const S = r.services;
    const sumF = col => (hasD ? 'SUM(' + col + firstR + ':' + col + lastR + ')' : null);
    ws.set(rr, 8, 'Итого', 'totalLabel');
    ws.set(rr, 9, S.orders.qty, 'totalInt', sumF('I'));
    ws.set(rr, 10, S.load.qty, 'totalInt', sumF('J'));
    ws.set(rr, 11, S.unload.qty, 'totalInt', sumF('K'));
    ws.set(rr, 12, S.repal.qty, 'totalInt', sumF('L'));
    ws.set(rr, 13, r.closingBalance, 'totalInt', 'M' + prev);
    noteCell(rr, null, 'totalLabel');
    const totRow = rr++;

    ws.set(rr, 8, 'Цена, ₽', 'text');
    ws.set(rr, 9, S.orders.price, numStyle(S.orders.price));
    ws.set(rr, 10, S.load.price, numStyle(S.load.price));
    ws.set(rr, 11, S.unload.price, numStyle(S.unload.price));
    ws.set(rr, 12, S.repal.price, numStyle(S.repal.price));
    ws.set(rr, 13, null, 'text');
    noteCell(rr);
    const priceRow = rr++;

    ws.set(rr, 8, 'Сумма, ₽', 'totalLabel');
    ['I', 'J', 'K', 'L'].forEach((col, i) => {
      const v = [S.orders.sum, S.load.sum, S.unload.sum, S.repal.sum][i];
      ws.set(rr, 9 + i, v, totalStyle(v), col + totRow + '*' + col + priceRow);
    });
    ws.set(rr, 13, S.sum, totalStyle(S.sum), 'SUM(I' + rr + ':L' + rr + ')');
    noteCell(rr, null, 'totalLabel');
    const servicesRef = 'M' + rr;
    const rightEnd = rr;

    // ---- Итог
    let s = Math.max(leftEnd, rightEnd) + 2;
    const sumLine = (label, value, formula, labelStyle, valueStyle) => {
      ws.set(s, 1, label, labelStyle);
      fill(ws, s, 2, 5, labelStyle);
      ws.merge(s, 1, s, 5);
      ws.set(s, 6, value, valueStyle, formula);
      s++;
    };
    const first = s;
    sumLine('Хранение паллет', r.storage.sum, storageRef, 'text', numStyle(r.storage.sum));
    sumLine('Услуги: заказы, погрузка, разгрузка, перепалечивание', S.sum, servicesRef, 'text', numStyle(S.sum));
    sumLine('ВСЕГО к оплате, ₽', r.total, 'F' + first + '+F' + (first + 1), 'grandLabel', grandStyle(r.total));
    ws.height(s - 1, 20);

    s++;
    ws.set(s, 1, tariffNote(r.tariffs), 'note').merge(s, 1, s, lastCol).height(s, 30);
    s++;
    for (const w of r.warnings) {
      ws.set(s, 1, '⚠ ' + w.message, 'warn').merge(s, 1, s, lastCol);
      s++;
    }
    return ws;
  }

  function safeFileName(s) {
    return String(s).replace(/[\\/:*?"<>|]+/g, ' ').replace(/\s+/g, ' ').trim();
  }

  function monthWorkbook(client, result) {
    return {
      sheets: [monthSheet(client, result, result.title)],
      title: 'Хранение паллет — ' + client.name + ' — ' + result.title,
      fileName: safeFileName('Склад ' + result.title + ' ' + client.name) + '.xlsx',
    };
  }

  function allClientsWorkbook(clients, operations, key) {
    const results = clients.map(c => ({ client: c, r: calc.computeMonth(c, operations, key) }));
    const title = calc.monthTitle(key);
    const sum = new Sheet('Сводка');
    sum.cols([34, 14, 14, 14, 14, 16]);
    sum.set(1, 1, 'Сводка по клиентам — ' + title, 'title').merge(1, 1, 1, 6).height(1, 22);
    ['Клиент', 'Остаток на начало', 'Остаток на конец', 'Хранение, ₽', 'Услуги, ₽', 'Всего, ₽']
      .forEach((h, i) => sum.set(3, 1 + i, h, 'header'));
    sum.height(3, 32);
    let row = 4;
    for (const { client, r } of results) {
      sum.set(row, 1, client.name, 'text');
      sum.set(row, 2, r.opening.value, 'int');
      sum.set(row, 3, r.closingBalance, 'int');
      sum.set(row, 4, r.storage.sum, numStyle(r.storage.sum));
      sum.set(row, 5, r.services.sum, numStyle(r.services.sum));
      sum.set(row, 6, r.total, numStyle(r.total), 'D' + row + '+E' + row);
      row++;
    }
    const st = results.reduce((a, x) => a + x.r.storage.sum, 0);
    const sv = results.reduce((a, x) => a + x.r.services.sum, 0);
    const has = results.length > 0;
    sum.set(row, 1, 'Итого', 'totalLabel');
    sum.set(row, 2, null, 'totalLabel');
    sum.set(row, 3, null, 'totalLabel');
    sum.set(row, 4, st, totalStyle(st), has ? 'SUM(D4:D' + (row - 1) + ')' : null);
    sum.set(row, 5, sv, totalStyle(sv), has ? 'SUM(E4:E' + (row - 1) + ')' : null);
    sum.set(row, 6, st + sv, grandStyle(st + sv), has ? 'SUM(F4:F' + (row - 1) + ')' : null);

    const sheets = [sum].concat(results.map(({ client, r }) => monthSheet(client, r, client.name)));
    return {
      sheets,
      title: 'Склад — все клиенты — ' + title,
      fileName: safeFileName('Склад ' + title + ' все клиенты') + '.xlsx',
    };
  }

  /** todayKey — текущий месяц 'YYYY-MM': он и следующие помечаются как прогноз по текущему остатку. */
  function yearWorkbook(clients, operations, year, todayKey) {
    const all = calc.yearSummary(clients, operations, year);
    const ws = new Sheet('Доходы ' + year);
    ws.cols([30, 15, 15, 16, 26]);
    ws.set(1, 1, 'Доходы от хранения за ' + year + ' год', 'title').merge(1, 1, 1, 5).height(1, 22);
    const head = r0 => ['Месяц', 'Хранение, ₽', 'Услуги, ₽', 'Всего, ₽', 'Примечание'].forEach((h, i) => ws.set(r0, 1 + i, h, 'header'));
    head(3);
    let row = 4;
    for (const m of all.months) {
      ws.set(row, 1, m.title, 'text');
      ws.set(row, 2, m.storage, numStyle(m.storage));
      ws.set(row, 3, m.services, numStyle(m.services));
      ws.set(row, 4, m.total, numStyle(m.total), 'B' + row + '+C' + row);
      const note = !todayKey || !m.active ? '' : m.key === todayKey ? 'месяц идёт — прогноз до конца' : m.key > todayKey ? 'прогноз по текущему остатку' : '';
      ws.set(row, 5, note, 'text');
      row++;
    }
    ws.set(row, 1, 'Итого за год', 'grandLabel');
    ws.set(row, 2, all.storage, grandStyle(all.storage), 'SUM(B4:B' + (row - 1) + ')');
    ws.set(row, 3, all.services, grandStyle(all.services), 'SUM(C4:C' + (row - 1) + ')');
    ws.set(row, 4, all.total, grandStyle(all.total), 'SUM(D4:D' + (row - 1) + ')');
    ws.set(row, 5, null, 'grandLabel');

    row += 2;
    ws.set(row, 1, 'По клиентам', 'bold');
    row++;
    ['Клиент', 'Хранение, ₽', 'Услуги, ₽', 'Всего, ₽'].forEach((h, i) => ws.set(row, 1 + i, h, 'header'));
    row++;
    const first = row;
    for (const c of clients) {
      const y = calc.yearSummary([c], operations, year);
      ws.set(row, 1, c.name, 'text');
      ws.set(row, 2, y.storage, numStyle(y.storage));
      ws.set(row, 3, y.services, numStyle(y.services));
      ws.set(row, 4, y.total, numStyle(y.total), 'B' + row + '+C' + row);
      row++;
    }
    if (clients.length) {
      ws.set(row, 1, 'Итого', 'totalLabel');
      ws.set(row, 2, all.storage, totalStyle(all.storage), 'SUM(B' + first + ':B' + (row - 1) + ')');
      ws.set(row, 3, all.services, totalStyle(all.services), 'SUM(C' + first + ':C' + (row - 1) + ')');
      ws.set(row, 4, all.total, totalStyle(all.total), 'SUM(D' + first + ':D' + (row - 1) + ')');
    }
    return {
      sheets: [ws],
      title: 'Доходы за ' + year + ' год',
      fileName: 'Склад доходы ' + year + '.xlsx',
    };
  }

  return { monthSheet, monthWorkbook, allClientsWorkbook, yearWorkbook, tariffNote, safeFileName };
});
