/* Пример: данные с бумажного листа за ноябрь 2026 (остаток на начало — 18 паллет). */
(function (root, factory) {
  const api = factory();
  if (typeof module === 'object' && module.exports) module.exports = api;
  else { root.WA = root.WA || {}; root.WA.sample = api; }
})(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  // [дата, заказы, погрузка (отдал), разгрузка (принял), перепалечивание]
  const NOVEMBER_2026 = [
    ['2026-11-03', 1, 0, 24, 0],
    ['2026-11-06', 1, 9, 0, 0],
    ['2026-11-10', 2, 2, 3, 0],
    ['2026-11-12', 2, 9, 0, 0],
    ['2026-11-13', 1, 4, 0, 1],
    ['2026-11-15', 1, 0, 11, 0],
    ['2026-11-20', 1, 3, 0, 0],
    ['2026-11-23', 1, 0, 10, 0],
    ['2026-11-24', 1, 0, 7, 0],
    ['2026-11-25', 2, 6, 0, 0],
    ['2026-11-26', 2, 0, 10, 0],
    ['2026-11-29', 2, 0, 37, 0],
  ];

  function buildSample(makeId, name) {
    const clientId = makeId();
    const client = {
      id: clientId,
      name: name || 'Пример — ноябрь 2026',
      openingBalances: { '2026-11': 18 },
      tariffsByMonth: {},
    };
    const operations = NOVEMBER_2026.map(([date, orders, out, inn, repal]) => ({
      id: makeId(), clientId, date, orders, out, in: inn, repal, note: '',
    }));
    return { clients: [client], operations };
  }

  return { buildSample, NOVEMBER_2026 };
});
