/* Хранение данных в браузере (localStorage) и резервные копии в JSON. */
(function (root, factory) {
  const api = factory();
  if (typeof module === 'object' && module.exports) module.exports = api;
  else { root.WA = root.WA || {}; root.WA.store = api; }
})(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  const KEY = 'warehouse-accounting.v1';
  const VERSION = 1;

  function uid() {
    if (typeof crypto !== 'undefined' && crypto.randomUUID) return crypto.randomUUID();
    return 'id-' + Date.now().toString(36) + '-' + Math.random().toString(36).slice(2, 10);
  }

  function empty() {
    return { version: VERSION, clients: [], operations: [], ui: { clientId: null, month: null } };
  }

  const toNum = v => {
    const n = Number(v);
    return Number.isFinite(n) && n >= 0 ? n : 0;
  };

  /** Приводит любые входные данные к ожидаемой форме; лишнее отбрасывает. */
  function normalize(raw) {
    if (!raw || typeof raw !== 'object' || !Array.isArray(raw.clients) || !Array.isArray(raw.operations)) {
      throw new Error('Это не файл резервной копии учёта склада');
    }
    const state = empty();
    const ids = new Set();
    for (const c of raw.clients) {
      if (!c || typeof c !== 'object' || !c.id) continue;
      ids.add(String(c.id));
      state.clients.push({
        id: String(c.id),
        name: String(c.name || 'Без названия').slice(0, 120),
        openingBalances: c.openingBalances && typeof c.openingBalances === 'object' ? { ...c.openingBalances } : {},
        tariffsByMonth: c.tariffsByMonth && typeof c.tariffsByMonth === 'object' ? { ...c.tariffsByMonth } : {},
      });
    }
    for (const o of raw.operations) {
      if (!o || typeof o !== 'object' || !ids.has(String(o.clientId))) continue;
      if (!/^\d{4}-\d{2}-\d{2}$/.test(String(o.date || ''))) continue;
      state.operations.push({
        id: String(o.id || uid()),
        clientId: String(o.clientId),
        date: String(o.date),
        orders: toNum(o.orders),
        out: toNum(o.out),
        in: toNum(o.in),
        repal: toNum(o.repal),
        note: String(o.note || '').slice(0, 300),
      });
    }
    if (raw.ui && typeof raw.ui === 'object') {
      state.ui.clientId = ids.has(String(raw.ui.clientId)) ? String(raw.ui.clientId) : null;
      state.ui.month = /^\d{4}-\d{2}$/.test(String(raw.ui.month || '')) ? String(raw.ui.month) : null;
    }
    return state;
  }

  function load(storage) {
    try {
      const text = storage.getItem(KEY);
      return text ? normalize(JSON.parse(text)) : empty();
    } catch (e) {
      return empty();
    }
  }

  /** Возвращает null при успехе или текст ошибки. */
  function save(storage, state) {
    try {
      storage.setItem(KEY, JSON.stringify(state));
      return null;
    } catch (e) {
      return e && e.message ? e.message : String(e);
    }
  }

  function exportJson(state) {
    return JSON.stringify({ app: 'warehouse-accounting', exportedAt: new Date().toISOString(), ...state }, null, 2);
  }

  function importJson(text) {
    let raw;
    try { raw = JSON.parse(text); } catch (e) { throw new Error('Файл повреждён или это не JSON'); }
    return normalize(raw);
  }

  return { KEY, uid, empty, normalize, load, save, exportJson, importJson };
});
