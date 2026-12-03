/*
 * Расчёт месяца: хранение паллет по дням + услуги (заказы, погрузка, разгрузка, перепалечивание).
 * Чистые функции без DOM — работают и в браузере (window.WA.calc), и в Node (require) для тестов.
 *
 * Правило хранения (как в бумажном отчёте):
 *   месяц делится на периоды по датам операций; в день операции уже действует новый остаток;
 *   сумма периода = дни × паллеты × цена; цена зависит от числа паллет в периоде:
 *   меньше порога (35) — priceLow (65 ₽), порог и больше — priceHigh (60 ₽).
 */
(function (root, factory) {
  const api = factory();
  if (typeof module === 'object' && module.exports) module.exports = api;
  else { root.WA = root.WA || {}; root.WA.calc = api; }
})(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  const DEFAULT_TARIFFS = Object.freeze({
    threshold: 35,   // порог числа паллет
    priceLow: 65,    // ₽ за паллету в сутки, если паллет меньше порога
    priceHigh: 60,   // ₽ за паллету в сутки, если паллет не меньше порога
    orderPrice: 50,  // ₽ за заказ
    loadPrice: 200,  // ₽ за паллету погрузки (отдал)
    unloadPrice: 200, // ₽ за паллету разгрузки (принял)
    repalPrice: 200, // ₽ за паллету перепалечивания
  });

  const MONTHS = ['Январь', 'Февраль', 'Март', 'Апрель', 'Май', 'Июнь', 'Июль',
    'Август', 'Сентябрь', 'Октябрь', 'Ноябрь', 'Декабрь'];
  const MONTHS_GEN = ['января', 'февраля', 'марта', 'апреля', 'мая', 'июня', 'июля',
    'августа', 'сентября', 'октября', 'ноября', 'декабря'];

  const pad = n => String(n).padStart(2, '0');
  const round2 = x => Math.round(x * 100) / 100;
  const num = v => {
    const n = typeof v === 'number' ? v : parseFloat(String(v == null ? '' : v).replace(',', '.'));
    return Number.isFinite(n) ? n : 0;
  };

  function monthKey(year, month) { return year + '-' + pad(month); }
  function parseMonthKey(key) {
    const [y, m] = key.split('-').map(Number);
    return { year: y, month: m };
  }
  function daysInMonth(year, month) { return new Date(Date.UTC(year, month, 0)).getUTCDate(); }
  function addMonths(key, n) {
    const { year, month } = parseMonthKey(key);
    const d = new Date(Date.UTC(year, month - 1 + n, 1));
    return monthKey(d.getUTCFullYear(), d.getUTCMonth() + 1);
  }
  function monthOf(date) { return date.slice(0, 7); }
  function isoDate(year, month, day) {
    const d = new Date(Date.UTC(year, month - 1, day));
    return d.getUTCFullYear() + '-' + pad(d.getUTCMonth() + 1) + '-' + pad(d.getUTCDate());
  }
  function formatDate(iso) {
    const [y, m, d] = iso.split('-');
    return d + '.' + m + '.' + y;
  }
  function monthTitle(key) {
    const { year, month } = parseMonthKey(key);
    return MONTHS[month - 1] + ' ' + year;
  }

  function newClient(id, name) {
    return { id, name, openingBalances: {}, tariffsByMonth: {} };
  }

  function normalizeTariffs(t) {
    const out = {};
    for (const k of Object.keys(DEFAULT_TARIFFS)) {
      out[k] = t && t[k] !== undefined && t[k] !== '' ? num(t[k]) : DEFAULT_TARIFFS[k];
    }
    return out;
  }

  /** Тарифы, действующие в месяце: заданные для этого месяца или ближайшего предыдущего. */
  function effectiveTariffs(client, key) {
    const map = (client && client.tariffsByMonth) || {};
    const keys = Object.keys(map).filter(k => k <= key).sort();
    return normalizeTariffs(keys.length ? map[keys[keys.length - 1]] : null);
  }

  /** Месяц, с которого действуют текущие тарифы (или null, если это тарифы по умолчанию). */
  function tariffsSince(client, key) {
    const map = (client && client.tariffsByMonth) || {};
    const keys = Object.keys(map).filter(k => k <= key).sort();
    return keys.length ? keys[keys.length - 1] : null;
  }

  function clientOps(operations, clientId) {
    return operations.filter(o => o.clientId === clientId && /^\d{4}-\d{2}-\d{2}$/.test(o.date || ''));
  }

  /**
   * Остаток на начало месяца.
   * Ручной остаток месяца имеет приоритет; иначе берётся последний ручной остаток раньше
   * и к нему прибавляются все операции между ними.
   */
  function openingBalance(client, operations, key) {
    const manual = (client && client.openingBalances) || {};
    if (manual[key] !== undefined && manual[key] !== null && manual[key] !== '') {
      return { value: num(manual[key]), source: 'manual', fromMonth: key };
    }
    const earlier = Object.keys(manual)
      .filter(k => k < key && manual[k] !== '' && manual[k] !== null && manual[k] !== undefined)
      .sort();
    const base = earlier.length ? earlier[earlier.length - 1] : null;
    let value = base ? num(manual[base]) : 0;
    let touched = !!base;
    for (const op of clientOps(operations, client.id)) {
      const m = monthOf(op.date);
      if (m < key && (!base || m >= base)) {
        value += num(op.in) - num(op.out);
        touched = true;
      }
    }
    return { value, source: touched ? 'carried' : 'none', fromMonth: base };
  }

  function computeMonth(client, operations, key) {
    const { year, month } = parseMonthKey(key);
    const dim = daysInMonth(year, month);
    const tariffs = effectiveTariffs(client, key);
    const opening = openingBalance(client, operations, key);

    // Операции месяца, сгруппированные по дате
    const byDate = new Map();
    for (const op of clientOps(operations, client.id)) {
      if (monthOf(op.date) !== key) continue;
      const row = byDate.get(op.date) || { date: op.date, orders: 0, out: 0, in: 0, repal: 0, notes: [] };
      row.orders += num(op.orders);
      row.out += num(op.out);
      row.in += num(op.in);
      row.repal += num(op.repal);
      if (op.note) row.notes.push(op.note);
      byDate.set(op.date, row);
    }
    const dailyRows = [...byDate.values()].sort((a, b) => (a.date < b.date ? -1 : 1));

    const warnings = [];
    let balance = opening.value;
    for (const row of dailyRows) {
      balance += row.in - row.out;
      row.balance = balance;
      if (balance < 0) {
        warnings.push({ date: row.date, message: 'На ' + formatDate(row.date) + ' остаток отрицательный (' + balance + '). Проверьте отгрузки.' });
      }
    }
    const closingBalance = balance;

    // Периоды хранения: с 1-го числа и с каждой даты операции до следующей
    const breaks = [1, ...dailyRows.map(r => Number(r.date.slice(8)))]
      .filter((d, i, a) => a.indexOf(d) === i)
      .sort((a, b) => a - b);
    const periods = [];
    let current = opening.value;
    for (let i = 0; i < breaks.length; i++) {
      const startDay = breaks[i];
      const endDay = i + 1 < breaks.length ? breaks[i + 1] : dim + 1;
      const start = isoDate(year, month, startDay);
      const dayRow = byDate.get(start);
      if (dayRow) current = dayRow.balance;
      const pallets = Math.max(0, current);
      if (pallets <= 0) continue;
      const days = endDay - startDay;
      const price = pallets >= tariffs.threshold ? tariffs.priceHigh : tariffs.priceLow;
      periods.push({
        start,
        end: isoDate(year, month, endDay),
        days,
        pallets,
        price,
        sum: round2(days * pallets * price),
      });
    }

    const storage = {
      days: periods.reduce((s, p) => s + p.days, 0),
      palletDays: periods.reduce((s, p) => s + p.days * p.pallets, 0),
      sum: round2(periods.reduce((s, p) => s + p.sum, 0)),
    };

    const qty = field => dailyRows.reduce((s, r) => s + r[field], 0);
    const line = (q, price) => ({ qty: q, price, sum: round2(q * price) });
    const services = {
      orders: line(qty('orders'), tariffs.orderPrice),
      load: line(qty('out'), tariffs.loadPrice),
      unload: line(qty('in'), tariffs.unloadPrice),
      repal: line(qty('repal'), tariffs.repalPrice),
    };
    services.sum = round2(services.orders.sum + services.load.sum + services.unload.sum + services.repal.sum);

    return {
      key,
      year,
      month,
      daysInMonth: dim,
      title: monthTitle(key),
      tariffs,
      opening,
      dailyRows,
      periods,
      storage,
      services,
      total: round2(storage.sum + services.sum),
      closingBalance,
      warnings,
    };
  }

  /** Доходы по месяцам года для списка клиентов. */
  function yearSummary(clients, operations, year) {
    const months = [];
    for (let m = 1; m <= 12; m++) {
      const key = monthKey(year, m);
      const row = { key, title: MONTHS[m - 1], storage: 0, services: 0, total: 0, active: false };
      for (const c of clients) {
        const r = computeMonth(c, operations, key);
        row.storage = round2(row.storage + r.storage.sum);
        row.services = round2(row.services + r.services.sum);
        row.total = round2(row.total + r.total);
        if (r.total > 0) row.active = true;
      }
      months.push(row);
    }
    const sum = f => round2(months.reduce((s, r) => s + r[f], 0));
    return { year, months, storage: sum('storage'), services: sum('services'), total: sum('total') };
  }

  return {
    DEFAULT_TARIFFS,
    MONTHS,
    MONTHS_GEN,
    monthKey,
    parseMonthKey,
    daysInMonth,
    addMonths,
    isoDate,
    formatDate,
    monthTitle,
    newClient,
    normalizeTariffs,
    effectiveTariffs,
    tariffsSince,
    openingBalance,
    computeMonth,
    yearSummary,
    num,
  };
});
