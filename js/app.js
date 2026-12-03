/* Интерфейс: клиенты, месяц, журнал операций, расчёт, тарифы, доходы за год, выгрузка. */
(function () {
  'use strict';

  const { calc, xlsx, report, store, sample } = window.WA;
  const $ = id => document.getElementById(id);
  const nf = new Intl.NumberFormat('ru-RU', { maximumFractionDigits: 2 });
  const fmt = v => nf.format(v);
  const money = v => nf.format(v) + ' ₽';
  const shortDate = iso => iso.slice(8, 10) + '.' + iso.slice(5, 7);
  const esc = s => String(s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const genMonth = key => {
    const { year, month } = calc.parseMonthKey(key);
    return calc.MONTHS_GEN[month - 1] + ' ' + year;
  };

  const now = new Date();
  const todayIso = calc.isoDate(now.getFullYear(), now.getMonth() + 1, now.getDate());
  const todayKey = todayIso.slice(0, 7);

  // ---------- Хранилище ----------
  const storage = (() => {
    try {
      localStorage.setItem('__wa_test', '1');
      localStorage.removeItem('__wa_test');
      return localStorage;
    } catch (e) {
      const mem = {};
      return {
        broken: true,
        getItem: k => (k in mem ? mem[k] : null),
        setItem: (k, v) => { mem[k] = String(v); },
        removeItem: k => { delete mem[k]; },
      };
    }
  })();

  let state = store.load(storage);
  if (!state.ui.month) state.ui.month = todayKey;

  function persist() {
    const err = store.save(storage, state);
    if (err) toast('Не удалось сохранить данные в браузере: ' + err + '. Сохраните резервную копию.');
  }

  const client = () => state.clients.find(c => c.id === state.ui.clientId) || state.clients[0] || null;
  const key = () => state.ui.month;

  /** Операции клиента за месяц в порядке расчёта: по дате, внутри дня — в порядке ввода. */
  function monthOps() {
    const c = client();
    if (!c) return [];
    const k = key();
    return state.operations
      .map((o, i) => ({ o, i }))
      .filter(x => x.o.clientId === c.id && x.o.date.slice(0, 7) === k)
      .sort((a, b) => (a.o.date < b.o.date ? -1 : a.o.date > b.o.date ? 1 : a.i - b.i))
      .map(x => x.o);
  }

  // ---------- Общая отрисовка ----------
  function render() {
    const has = state.clients.length > 0;
    $('welcome').hidden = has;
    $('workspace').hidden = !has;
    $('clientBar').hidden = !has;
    $('monthNav').hidden = !has;
    $('exportBar').hidden = !has;
    if (!has) return;
    if (!client() || state.ui.clientId !== client().id) state.ui.clientId = client().id;
    renderHeader();
    renderOpening();
    renderOps();
    renderTariffs();
    renderComputed();
  }

  function renderHeader() {
    const sel = $('clientSelect');
    sel.innerHTML = state.clients
      .map(c => '<option value="' + esc(c.id) + '">' + esc(c.name) + '</option>')
      .join('');
    sel.value = client().id;

    const { year, month } = calc.parseMonthKey(key());
    $('monthSelect').innerHTML = calc.MONTHS.map((m, i) => '<option value="' + (i + 1) + '">' + m + '</option>').join('');
    $('monthSelect').value = String(month);

    const years = state.operations.map(o => Number(o.date.slice(0, 4)));
    const minY = Math.min(year, now.getFullYear() - 1, ...years);
    const maxY = Math.max(year, now.getFullYear() + 1, ...years);
    let opts = '';
    for (let y = minY; y <= maxY; y++) opts += '<option value="' + y + '">' + y + '</option>';
    $('yearSelect').innerHTML = opts;
    $('yearSelect').value = String(year);
  }

  function setMonth(k) {
    state.ui.month = k;
    persist();
    render();
  }

  // ---------- Остаток на начало месяца ----------
  function carriedOpening(c, k) {
    const copy = { ...c, openingBalances: { ...c.openingBalances } };
    delete copy.openingBalances[k];
    return calc.openingBalance(copy, state.operations, k);
  }

  function renderOpening() {
    const c = client();
    const k = key();
    const ob = calc.openingBalance(c, state.operations, k);
    $('opening').innerHTML =
      '<label for="openingInput">Остаток на начало месяца, паллет</label>' +
      '<input id="openingInput" class="input num" type="number" min="0" step="1" inputmode="numeric" value="' + ob.value + '">' +
      '<p class="muted" id="openingHint"></p>';
    renderOpeningHint();
  }

  function renderOpeningHint() {
    const c = client();
    const k = key();
    const ob = calc.openingBalance(c, state.operations, k);
    const prev = genMonth(calc.addMonths(k, -1));
    let html;
    if (ob.source === 'manual') {
      const carried = carriedOpening(c, k);
      html = 'Задан вручную. ' + (carried.source !== 'none'
        ? '<button type="button" class="link" data-action="opening-auto">Взять остаток с конца ' + prev + ' (' + fmt(carried.value) + ')</button>'
        : '');
    } else if (ob.source === 'carried') {
      html = 'Перенесён с конца ' + prev + '. Если на складе было другое количество, введите его.';
    } else {
      html = 'Если на начало месяца у клиента уже лежали паллеты, введите их количество.';
    }
    $('openingHint').innerHTML = html;
  }

  // ---------- Журнал операций ----------
  // [поле, полное название, короткое — для телефона]
  const NUM_FIELDS = [
    ['orders', 'Заказы', 'Заказы'],
    ['out', 'Погрузка, отдал', 'Отдал'],
    ['in', 'Разгрузка, принял', 'Принял'],
    ['repal', 'Перепалечивание', 'Перепал.'],
  ];

  function opRowHtml(op, min, max) {
    const nums = NUM_FIELDS.map(([f, label, short]) =>
      '<label class="cell cell-' + f + '"><span class="cell-label"><span class="lbl-full">' + label +
      '</span><span class="lbl-short" aria-hidden="true">' + short + '</span></span>' +
      '<input class="input num" type="number" min="0" step="1" inputmode="numeric" data-field="' + f + '" value="' + (op[f] ? op[f] : '') + '" placeholder="0"></label>'
    ).join('');
    return '<div class="op-row" data-id="' + esc(op.id) + '">' +
      '<label class="cell cell-date"><span class="cell-label">Дата</span>' +
      '<input class="input" type="date" data-field="date" value="' + esc(op.date) + '" min="' + min + '" max="' + max + '" required></label>' +
      nums +
      '<div class="cell cell-balance"><span class="cell-label">Остаток</span><output data-balance></output></div>' +
      '<label class="cell cell-note"><span class="cell-label">Примечание</span>' +
      '<input class="input" type="text" data-field="note" maxlength="300" value="' + esc(op.note || '') + '"></label>' +
      '<div class="cell cell-del"><button type="button" class="btn btn-icon btn-del" data-action="op-delete" aria-label="Удалить операцию от ' + calc.formatDate(op.date) + '">' +
      '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M6 6l12 12M18 6L6 18" stroke="currentColor" stroke-width="2" fill="none"/></svg></button></div>' +
      '</div>';
  }

  function renderOps() {
    const k = key();
    const { year, month } = calc.parseMonthKey(k);
    const min = k + '-01';
    const max = calc.isoDate(year, month, calc.daysInMonth(year, month));
    const ops = monthOps();
    $('opsBody').innerHTML = ops.map(op => opRowHtml(op, min, max)).join('');
    $('opsEmpty').hidden = ops.length > 0;
    document.querySelector('.op-head').hidden = ops.length === 0;
    updateBalances();
  }

  function updateBalances() {
    const c = client();
    let bal = calc.openingBalance(c, state.operations, key()).value;
    for (const op of monthOps()) {
      bal += calc.num(op.in) - calc.num(op.out);
      const out = $('opsBody').querySelector('.op-row[data-id="' + CSS.escape(op.id) + '"] [data-balance]');
      if (out) {
        out.textContent = fmt(bal);
        out.classList.toggle('negative', bal < 0);
      }
    }
  }

  function findOp(id) { return state.operations.find(o => o.id === id); }

  function defaultDateForNewOp() {
    const k = key();
    if (todayKey === k) return todayIso;
    const ops = monthOps();
    return ops.length ? ops[ops.length - 1].date : k + '-01';
  }

  function addOp() {
    const op = { id: store.uid(), clientId: client().id, date: defaultDateForNewOp(), orders: 1, out: 0, in: 0, repal: 0, note: '' };
    state.operations.push(op);
    persist();
    renderOps();
    renderComputed();
    const row = $('opsBody').querySelector('.op-row[data-id="' + CSS.escape(op.id) + '"]');
    if (row) {
      row.scrollIntoView({ block: 'nearest' });
      row.querySelector('[data-field="date"]').focus();
    }
  }

  function deleteOp(id) {
    const idx = state.operations.findIndex(o => o.id === id);
    if (idx < 0) return;
    const [op] = state.operations.splice(idx, 1);
    persist();
    renderOps();
    renderComputed();
    toast('Операция от ' + calc.formatDate(op.date) + ' удалена.', 'Вернуть', () => {
      state.operations.splice(Math.min(idx, state.operations.length), 0, op);
      persist();
      render();
    });
  }

  /** После правки даты строки пересортировываются, когда фокус уходит с поля даты. */
  function resortIfNeeded(focusTarget) {
    const shown = [...$('opsBody').querySelectorAll('.op-row')].map(r => r.dataset.id);
    const sorted = monthOps().map(o => o.id);
    if (shown.join() === sorted.join()) return;
    const row = focusTarget && focusTarget.closest ? focusTarget.closest('.op-row') : null;
    const id = row ? row.dataset.id : null;
    const field = focusTarget && focusTarget.dataset ? focusTarget.dataset.field : null;
    renderOps();
    if (id && field) {
      const el = $('opsBody').querySelector('.op-row[data-id="' + CSS.escape(id) + '"] [data-field="' + field + '"]');
      if (el) el.focus();
    }
  }

  // ---------- Расчёт ----------
  function renderComputed() {
    const c = client();
    if (!c) return;
    const r = calc.computeMonth(c, state.operations, key());

    // Шапка месяца и итоговое «уравнение»
    $('statementTitle').textContent = c.name;
    $('statementSub').textContent = r.title + ', ' + r.daysInMonth + ' ' + plural(r.daysInMonth, 'день', 'дня', 'дней') +
      '. Паллет на начало месяца — ' + fmt(r.opening.value) + ', на конец — ' + fmt(r.closingBalance) + '.';
    $('equation').innerHTML =
      term('Хранение', money(r.storage.sum)) +
      '<span class="eq-op" aria-hidden="true">+</span>' +
      term('Услуги', money(r.services.sum)) +
      '<span class="eq-op" aria-hidden="true">=</span>' +
      term(r.key < todayKey ? 'К оплате' : r.key === todayKey ? 'К оплате, если остаток не изменится' : 'Прогноз к оплате', money(r.total), true);

    // Хранение по периодам
    const t = r.tariffs;
    $('storageHint').textContent = 'Цена за паллету в сутки: ' + fmt(t.priceLow) + ' ₽, если паллет меньше ' + fmt(t.threshold) +
      ', и ' + fmt(t.priceHigh) + ' ₽ — если ' + fmt(t.threshold) + ' и больше.';
    let rows = r.periods.map(p =>
      '<tr><td>' + shortDate(p.start) + '</td><td>' + shortDate(p.end) + '</td><td class="n">' + p.days +
      '</td><td class="n">' + fmt(p.pallets) + '</td><td class="n">' + fmt(p.price) + '</td><td class="n strong">' + fmt(p.sum) + '</td></tr>'
    ).join('');
    if (!rows) rows = '<tr><td colspan="6" class="muted">Паллет на хранении не было</td></tr>';
    $('storageTable').innerHTML =
      '<thead><tr><th scope="col">С</th><th scope="col">По</th><th scope="col" class="n">Дней</th><th scope="col" class="n">Паллет</th>' +
      '<th scope="col" class="n">Цена, ₽</th><th scope="col" class="n">Сумма, ₽</th></tr></thead>' +
      '<tbody>' + rows + '</tbody>' +
      '<tfoot><tr><th scope="row" colspan="2">Итого</th><td class="n">' + r.storage.days + '</td><td></td><td></td><td class="n">' + fmt(r.storage.sum) + '</td></tr></tfoot>';

    // Услуги
    const S = r.services;
    const line = (label, unit, l) =>
      '<tr><td>' + label + '</td><td class="n">' + fmt(l.qty) + (unit ? ' <span class="muted">' + unit + '</span>' : '') +
      '</td><td class="n">' + fmt(l.price) + '</td><td class="n strong">' + fmt(l.sum) + '</td></tr>';
    $('servicesTable').innerHTML =
      '<thead><tr><th scope="col">Услуга</th><th scope="col" class="n">Количество</th><th scope="col" class="n">Цена, ₽</th><th scope="col" class="n">Сумма, ₽</th></tr></thead>' +
      '<tbody>' +
      line('Заказы', '', S.orders) +
      line('Погрузка (отдал)', 'палл.', S.load) +
      line('Разгрузка (принял)', 'палл.', S.unload) +
      line('Перепалечивание', 'палл.', S.repal) +
      '</tbody>' +
      '<tfoot><tr><th scope="row" colspan="3">Итого</th><td class="n">' + fmt(S.sum) + '</td></tr></tfoot>';

    // Предупреждения
    $('warnings').innerHTML = r.warnings.map(w => '<li>' + esc(w.message) + '</li>').join('');

    updateBalances();
    renderYear();
  }

  function term(label, value, result) {
    return '<div class="eq-term' + (result ? ' eq-result' : '') + '"><span class="eq-label">' + label +
      '</span><span class="eq-value">' + value + '</span></div>';
  }

  function plural(n, one, few, many) {
    const m10 = n % 10, m100 = n % 100;
    if (m10 === 1 && m100 !== 11) return one;
    if (m10 >= 2 && m10 <= 4 && (m100 < 12 || m100 > 14)) return few;
    return many;
  }

  // ---------- Тарифы ----------
  const TARIFF_FIELDS = Object.keys(calc.DEFAULT_TARIFFS);

  function renderTariffs() {
    const c = client();
    const k = key();
    const t = calc.effectiveTariffs(c, k);
    for (const f of TARIFF_FIELDS) $('t-' + f).value = t[f];
    renderTariffsHint();
  }

  function renderTariffsHint() {
    const c = client();
    const k = key();
    const t = calc.effectiveTariffs(c, k);
    $('t-thresholdEcho').textContent = fmt(t.threshold);
    $('t-thresholdEcho2').textContent = fmt(t.threshold);
    const since = calc.tariffsSince(c, k);
    $('tariffsHint').textContent = since
      ? 'Действуют с ' + genMonth(since) + ' и для следующих месяцев. Прошлые месяцы считаются по своим тарифам.'
      : 'Стандартные цены. Если изменить их здесь, новые цены будут действовать с ' + genMonth(k) + ' и дальше.';
    $('tariffsReset').hidden = !(c.tariffsByMonth && c.tariffsByMonth[k]);
  }

  function onTariffInput() {
    const c = client();
    const k = key();
    const base = calc.effectiveTariffs(c, k);
    const t = { ...base };
    for (const f of TARIFF_FIELDS) {
      const raw = $('t-' + f).value;
      if (raw !== '' && Number.isFinite(Number(raw)) && Number(raw) >= 0) t[f] = Number(raw);
    }
    c.tariffsByMonth = c.tariffsByMonth || {};
    c.tariffsByMonth[k] = t;
    persist();
    renderTariffsHint();
    renderComputed();
  }

  // ---------- Доходы за год ----------
  function renderYear() {
    const { year } = calc.parseMonthKey(key());
    const y = calc.yearSummary(state.clients, state.operations, year);
    $('yearTitle').textContent = 'Доходы за ' + year + ' год';
    const rows = y.months.map(m => {
      const tag = !m.active ? '' : m.key === todayKey ? ' <span class="tag">идёт</span>' : m.key > todayKey ? ' <span class="tag">прогноз</span>' : '';
      const current = m.key === key() ? ' class="is-current"' : '';
      return '<tr' + current + '><td><button type="button" class="link" data-action="goto-month" data-month="' + m.key + '">' + m.title + '</button>' + tag +
        '</td><td class="n">' + (m.storage ? fmt(m.storage) : '—') + '</td><td class="n">' + (m.services ? fmt(m.services) : '—') +
        '</td><td class="n strong">' + (m.total ? fmt(m.total) : '—') + '</td></tr>';
    }).join('');
    $('yearTable').innerHTML =
      '<thead><tr><th scope="col">Месяц</th><th scope="col" class="n">Хранение, ₽</th><th scope="col" class="n">Услуги, ₽</th><th scope="col" class="n">Всего, ₽</th></tr></thead>' +
      '<tbody>' + rows + '</tbody>' +
      '<tfoot><tr><th scope="row">Итого за год</th><td class="n">' + fmt(y.storage) + '</td><td class="n">' + fmt(y.services) + '</td><td class="n">' + fmt(y.total) + '</td></tr></tfoot>';
  }

  // ---------- Файлы ----------
  function saveBlob(blob, name) {
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = name;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 4000);
  }

  async function downloadBook(book) {
    try {
      const blob = await xlsx.pack(window.JSZip, book.sheets, { title: book.title }, 'blob');
      saveBlob(blob, book.fileName);
      toast('Скачан файл «' + book.fileName + '».');
    } catch (e) {
      toast('Не получилось собрать файл Excel: ' + (e && e.message ? e.message : e));
    }
  }

  function exportMonth() {
    const c = client();
    downloadBook(report.monthWorkbook(c, calc.computeMonth(c, state.operations, key())));
  }
  function exportAll() { downloadBook(report.allClientsWorkbook(state.clients, state.operations, key())); }
  function exportYear() {
    downloadBook(report.yearWorkbook(state.clients, state.operations, calc.parseMonthKey(key()).year, todayKey));
  }

  function backup() {
    const blob = new Blob([store.exportJson(state)], { type: 'application/json' });
    saveBlob(blob, 'Склад резервная копия ' + calc.formatDate(todayIso) + '.json');
    toast('Резервная копия сохранена. Храните файл в надёжном месте.');
  }

  async function restoreFromFile(file) {
    let next;
    try {
      next = store.importJson(await file.text());
    } catch (e) {
      toast('Не удалось открыть копию: ' + e.message + '.');
      return;
    }
    const ok = await ask({
      title: 'Восстановить данные из копии?',
      text: 'В копии: клиентов — ' + next.clients.length + ', операций — ' + next.operations.length + '. ' +
        (state.clients.length ? 'Текущие данные (клиентов — ' + state.clients.length + ', операций — ' + state.operations.length + ') будут заменены.' : ''),
      ok: 'Восстановить данные',
    });
    if (!ok) return;
    if (!next.ui.month) next.ui.month = todayKey;
    state = next;
    persist();
    render();
    toast('Данные восстановлены из копии.');
  }

  // ---------- Клиенты ----------
  function addClient(name) {
    const c = calc.newClient(store.uid(), name.trim());
    state.clients.push(c);
    state.ui.clientId = c.id;
    persist();
    render();
    toast('Клиент «' + c.name + '» добавлен.');
  }

  async function newClientDialog() {
    const name = await ask({ title: 'Новый клиент', field: 'Название клиента', value: '', ok: 'Добавить клиента' });
    if (name && name.trim()) addClient(name);
  }

  async function renameClient() {
    const c = client();
    const name = await ask({ title: 'Переименовать клиента', field: 'Название клиента', value: c.name, ok: 'Сохранить название' });
    if (name && name.trim()) {
      c.name = name.trim().slice(0, 120);
      persist();
      render();
    }
  }

  async function deleteClient() {
    const c = client();
    const count = state.operations.filter(o => o.clientId === c.id).length;
    const ok = await ask({
      title: 'Удалить клиента «' + c.name + '»?',
      text: 'Вместе с ним удалятся все его операции (' + count + ') и тарифы. Отменить это нельзя — если сомневаетесь, сначала сохраните резервную копию.',
      ok: 'Удалить клиента',
      danger: true,
    });
    if (!ok) return;
    state.clients = state.clients.filter(x => x.id !== c.id);
    state.operations = state.operations.filter(o => o.clientId !== c.id);
    state.ui.clientId = state.clients[0] ? state.clients[0].id : null;
    persist();
    render();
    toast('Клиент «' + c.name + '» удалён.');
  }

  function loadSample() {
    const names = new Set(state.clients.map(c => c.name));
    let name = 'Пример — ноябрь 2026';
    for (let i = 2; names.has(name); i++) name = 'Пример — ноябрь 2026 (' + i + ')';
    const s = sample.buildSample(store.uid, name);
    state.clients.push(...s.clients);
    state.operations.push(...s.operations);
    state.ui.clientId = s.clients[0].id;
    state.ui.month = '2026-11';
    persist();
    render();
    toast('Открыт пример с бумажного листа за ноябрь 2026: к оплате 98 300 ₽.');
  }

  // ---------- Диалог и уведомления ----------
  function ask(opts) {
    const dlg = $('dialog');
    if (typeof dlg.showModal !== 'function') {
      if (opts.field) return Promise.resolve(window.prompt(opts.title, opts.value || ''));
      return Promise.resolve(window.confirm(opts.title + '\n\n' + (opts.text || '')));
    }
    $('dialogTitle').textContent = opts.title;
    $('dialogText').textContent = opts.text || '';
    $('dialogText').hidden = !opts.text;
    $('dialogField').hidden = !opts.field;
    $('dialogOk').textContent = opts.ok;
    $('dialogOk').classList.toggle('btn-danger', !!opts.danger);
    const input = $('dialogInput');
    input.required = !!opts.field;
    if (opts.field) {
      $('dialogLabel').textContent = opts.field;
      input.value = opts.value || '';
    }
    return new Promise(resolve => {
      const done = result => {
        $('dialogForm').removeEventListener('submit', onSubmit);
        $('dialogCancel').removeEventListener('click', onCancel);
        dlg.removeEventListener('cancel', onCancel);
        if (dlg.open) dlg.close();
        resolve(result);
      };
      const onSubmit = e => {
        e.preventDefault();
        if (opts.field && !input.value.trim()) { input.focus(); return; }
        done(opts.field ? input.value : true);
      };
      const onCancel = e => { if (e) e.preventDefault(); done(null); };
      $('dialogForm').addEventListener('submit', onSubmit);
      $('dialogCancel').addEventListener('click', onCancel);
      dlg.addEventListener('cancel', onCancel);
      dlg.showModal();
      if (opts.field) { input.focus(); input.select(); } else $('dialogCancel').focus();
    });
  }

  let toastTimer = null;
  function toast(message, actionLabel, action) {
    const el = $('toast');
    el.innerHTML = '<span>' + esc(message) + '</span>' +
      (actionLabel ? '<button type="button" class="link toast-action">' + esc(actionLabel) + '</button>' : '');
    el.hidden = false;
    if (actionLabel) {
      el.querySelector('.toast-action').addEventListener('click', () => { el.hidden = true; action(); }, { once: true });
    }
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => { el.hidden = true; }, actionLabel ? 8000 : 5000);
  }

  function closeMenus(except) {
    document.querySelectorAll('details.menu[open]').forEach(d => { if (d !== except) d.removeAttribute('open'); });
  }

  // ---------- События ----------
  const actions = {
    'client-new': newClientDialog,
    'client-rename': renameClient,
    'client-delete': deleteClient,
    'export-month': exportMonth,
    'export-all': exportAll,
    'export-year': exportYear,
    'backup': backup,
    'restore': () => $('restoreFile').click(),
    'load-sample': loadSample,
    'op-add': addOp,
    'tariffs-reset': () => {
      delete client().tariffsByMonth[key()];
      persist();
      renderTariffs();
      renderComputed();
    },
    'opening-auto': () => {
      delete client().openingBalances[key()];
      persist();
      renderOpening();
      renderComputed();
    },
  };

  document.addEventListener('click', e => {
    const btn = e.target.closest('[data-action]');
    const menu = e.target.closest('details.menu');
    closeMenus(btn ? null : menu);
    if (!btn) return;
    const a = btn.dataset.action;
    if (a === 'op-delete') return deleteOp(btn.closest('.op-row').dataset.id);
    if (a === 'goto-month') return setMonth(btn.dataset.month);
    if (actions[a]) actions[a]();
  });
  document.addEventListener('keydown', e => { if (e.key === 'Escape') closeMenus(); });

  $('welcomeForm').addEventListener('submit', e => {
    e.preventDefault();
    const name = $('welcomeName').value.trim();
    if (name) addClient(name);
  });

  $('clientSelect').addEventListener('change', e => {
    state.ui.clientId = e.target.value;
    persist();
    render();
  });
  $('monthSelect').addEventListener('change', () => {
    setMonth(calc.monthKey(Number($('yearSelect').value), Number($('monthSelect').value)));
  });
  $('yearSelect').addEventListener('change', () => {
    setMonth(calc.monthKey(Number($('yearSelect').value), Number($('monthSelect').value)));
  });
  $('prevMonth').addEventListener('click', () => setMonth(calc.addMonths(key(), -1)));
  $('nextMonth').addEventListener('click', () => setMonth(calc.addMonths(key(), 1)));

  // Остаток на начало: ввод — сразу пересчёт; пустое поле — вернуть перенесённый остаток
  $('opening').addEventListener('input', e => {
    if (e.target.id !== 'openingInput') return;
    const c = client();
    const raw = e.target.value;
    if (raw === '') delete c.openingBalances[key()];
    else c.openingBalances[key()] = Math.max(0, calc.num(raw));
    persist();
    renderOpeningHint();
    renderComputed();
  });
  $('opening').addEventListener('change', e => {
    if (e.target.id === 'openingInput') renderOpening();
  });

  // Журнал: числа и примечания пересчитываются на лету, дата — по изменению
  $('opsBody').addEventListener('input', e => {
    const field = e.target.dataset.field;
    if (!field || field === 'date') return;
    const op = findOp(e.target.closest('.op-row').dataset.id);
    if (!op) return;
    if (field === 'note') op.note = e.target.value.slice(0, 300);
    else op[field] = Math.max(0, Math.round(calc.num(e.target.value)));
    persist();
    if (field !== 'note') renderComputed();
  });
  $('opsBody').addEventListener('change', e => {
    if (e.target.dataset.field !== 'date') return;
    const op = findOp(e.target.closest('.op-row').dataset.id);
    const v = e.target.value;
    if (!op || !/^\d{4}-\d{2}-\d{2}$/.test(v)) return;
    op.date = v;
    persist();
    renderComputed();
  });
  $('opsBody').addEventListener('focusout', e => {
    if (e.target.dataset.field !== 'date') return;
    const op = findOp(e.target.closest('.op-row').dataset.id);
    if (op && op.date.slice(0, 7) !== key()) {
      const target = op.date.slice(0, 7);
      renderOps();
      renderComputed();
      toast('Операция от ' + calc.formatDate(op.date) + ' перенесена в ' + calc.monthTitle(target).toLowerCase() + '.', 'Открыть', () => setMonth(target));
      return;
    }
    resortIfNeeded(e.relatedTarget);
  });

  $('tariffsForm').addEventListener('input', onTariffInput);
  $('tariffsForm').addEventListener('change', renderTariffs);
  $('tariffsForm').addEventListener('submit', e => e.preventDefault());

  $('restoreFile').addEventListener('change', e => {
    const f = e.target.files && e.target.files[0];
    e.target.value = '';
    if (f) restoreFromFile(f);
  });

  render();
  if (storage.broken) {
    toast('Браузер не даёт сохранять данные (возможно, включён приватный режим). Введённое пропадёт после закрытия вкладки.');
  }
})();
