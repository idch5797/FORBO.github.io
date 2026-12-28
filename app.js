/* FORBO · Статусы заказов — логика светлого информационного табло */
(function () {
  'use strict';

  var REFRESH_INTERVAL_MS = 30000;

  var AVATAR_PALETTE = [
    { color: '#b54708', bg: '#fff4e5', border: '#f9dbaf' },
    { color: '#175cd3', bg: '#eff8ff', border: '#b2ddff' },
    { color: '#6941c6', bg: '#f4f0ff', border: '#d9d6fe' },
    { color: '#c11574', bg: '#fdf2fa', border: '#fcceee' },
    { color: '#0e7090', bg: '#ecfdff', border: '#a5f0fc' },
    { color: '#c4320a', bg: '#fff4ed', border: '#f9dbaf' }
  ];

  var state = {
    meta: null,
    orders: [],
    query: '',
    sort: 'new',
    live: false,
    connecting: false,
    lastFetchOk: true,
    apiUnavailable: false,
    loading: false,
    fatal: false,
    signature: '',
    openOrders: Object.create(null),
    searchTimer: null
  };

  var els = {};

  /* ─── Утилиты ─────────────────────────────────────────────────────────── */

  function $(id) {
    return document.getElementById(id);
  }

  function plural(n, one, few, many) {
    var abs = Math.abs(Number(n) || 0) % 100;
    var last = abs % 10;
    if (abs > 10 && abs < 20) return many;
    if (last > 1 && last < 5) return few;
    if (last === 1) return one;
    return many;
  }

  function positionsLabel(n) {
    return n + ' ' + plural(n, 'позиция', 'позиции', 'позиций');
  }

  function toDate(value) {
    if (!value) return null;
    var date = value instanceof Date ? value : new Date(value);
    return isNaN(date.getTime()) ? null : date;
  }

  function pad2(value) {
    return String(value).padStart(2, '0');
  }

  function formatDate(date) {
    return pad2(date.getDate()) + '.' + pad2(date.getMonth() + 1) + '.' + date.getFullYear();
  }

  function formatTime(date) {
    return pad2(date.getHours()) + ':' + pad2(date.getMinutes());
  }

  function formatDateTime(date) {
    return formatDate(date) + ' · ' + formatTime(date);
  }

  function parseISODate(value) {
    var match = /^(\d{4})-(\d{2})-(\d{2})/.exec(value || '');
    if (!match) return null;
    return new Date(Number(match[1]), Number(match[2]) - 1, Number(match[3]));
  }

  function parseOrderDate(value) {
    var match = /^(\d{1,2})\.(\d{1,2})\.(\d{4})$/.exec(String(value || '').trim());
    if (!match) return 0;
    return new Date(Number(match[3]), Number(match[2]) - 1, Number(match[1])).getTime();
  }

  function orderNumber(value) {
    var n = Number(String(value || '').replace(/[^\d]/g, ''));
    return isNaN(n) ? 0 : n;
  }

  function normalize(value) {
    return String(value == null ? '' : value).toLowerCase().replace(/ё/g, 'е').trim();
  }

  function hashString(value) {
    var hash = 0;
    var text = String(value || '');
    for (var i = 0; i < text.length; i++) {
      hash = ((hash << 5) - hash + text.charCodeAt(i)) | 0;
    }
    return Math.abs(hash);
  }

  function initials(name) {
    var parts = String(name || '').trim().split(/\s+/).filter(Boolean);
    if (!parts.length) return '—';
    if (parts.length === 1) return parts[0].slice(0, 2).toUpperCase();
    return (parts[0].charAt(0) + parts[1].charAt(0)).toUpperCase();
  }

  function applyAvatar(el, name) {
    var palette = AVATAR_PALETTE[hashString(name || '—') % AVATAR_PALETTE.length];
    el.style.setProperty('--avatar-color', palette.color);
    el.style.setProperty('--avatar-bg', palette.bg);
    el.style.setProperty('--avatar-border', palette.border);
    el.textContent = initials(name);
  }

  function dueChipClass(item) {
    if (item && item.green) return ' due-chip--green';

    var value = normalize(item && item.due);
    if (!value) return '';
    if (value.indexOf('уточн') !== -1 || value === 'н/д' || value === 'нет' || value === 'тбд') {
      return ' due-chip--clarify';
    }
    if (value.indexOf('калуг') !== -1) {
      return ' due-chip--kaluga';
    }
    return '';
  }

  function safeId(value) {
    return String(value == null ? '' : value).replace(/[^\w-]/g, '_');
  }

  /* ─── Шапка, статистика, статус режима ───────────────────────────────── */

  function updateHeader() {
    var meta = state.meta || {};

    var updated = toDate(meta.updatedAt);
    els.updatedDate.textContent = updated ? formatDate(updated) : '—';
    els.updatedTime.textContent = updated ? formatTime(updated) : '';

    var fileModified = toDate(meta.fileModified);
    if (fileModified) {
      els.fileModifiedHint.textContent = 'файл изменён ' + formatDateTime(fileModified);
    } else if (meta.fileName) {
      els.fileModifiedHint.textContent = 'источник: ' + meta.fileName;
    } else {
      els.fileModifiedHint.textContent = 'нет данных об источнике';
    }

    var departure = parseISODate(meta.departureDate);
    if (departure) {
      els.departureDate.textContent = formatDate(departure);
      var weekday = new Intl.DateTimeFormat('ru-RU', { weekday: 'long' }).format(departure);
      els.departureWeekday.textContent = weekday.charAt(0).toUpperCase() + weekday.slice(1);
    } else if (meta.departureText) {
      els.departureDate.textContent = meta.departureText;
      els.departureWeekday.textContent = 'дата из ячейки V1';
    } else {
      els.departureDate.textContent = 'Не указана';
      els.departureWeekday.textContent = 'ячейка V1 пуста';
    }

    els.fileName.textContent = meta.fileName || '—';
    els.sheetName.textContent = meta.sheetName || 'Forbo';
  }

  function updateModeNote() {
    els.modeNote.classList.remove('is-live', 'is-error');

    if (state.fatal) {
      els.modeNote.classList.add('is-error');
      els.modeText.textContent = 'Данные не загружены';
      return;
    }

    if (state.connecting && !state.live) {
      els.modeText.textContent = 'Подключение к таблице…';
      return;
    }

    if (state.live) {
      if (!state.lastFetchOk) {
        els.modeNote.classList.add('is-error');
        els.modeText.textContent = 'Нет связи с таблицей · показаны последние загруженные данные';
      } else {
        els.modeNote.classList.add('is-live');
        els.modeText.textContent = 'Автообновление включено · каждые 30 секунд';
      }
      return;
    }

    if (isPublishedHost()) {
      els.modeText.textContent = 'Опубликованная версия · данные из снимка data.js';
      return;
    }

    if (state.apiUnavailable) {
      els.modeText.textContent = 'Статичный снимок данных · локальное автообновление недоступно';
      return;
    }

    els.modeText.textContent = 'Статичный снимок данных · обновление через «Обновить данные.cmd»';
  }

  function updateRefreshButton() {
    els.refreshBtn.classList.remove('is-loading');
    if (canUseLiveApi()) {
      els.refreshBtn.title = 'Обновить данные из таблицы';
      els.refreshBtn.setAttribute('aria-label', 'Обновить данные из таблицы');
    } else if (isPublishedHost()) {
      els.refreshBtn.title = 'Обновить страницу';
      els.refreshBtn.setAttribute('aria-label', 'Обновить страницу');
    } else {
      els.refreshBtn.title = 'Перечитать данные (после «Обновить данные.cmd»)';
      els.refreshBtn.setAttribute('aria-label', 'Перечитать данные');
    }
  }

  /* ─── Применение данных ───────────────────────────────────────────────── */

  function applyData(data, options) {
    options = options || {};

    var incomingOrders = Array.isArray(data.orders) ? data.orders.slice() : [];
    for (var i = 0; i < incomingOrders.length; i++) {
      if (!Array.isArray(incomingOrders[i].items)) incomingOrders[i].items = [];
    }

    var signature = JSON.stringify(incomingOrders);
    var ordersChanged = signature !== state.signature;

    state.meta = data.meta || {};
    state.orders = incomingOrders;
    state.signature = signature;
    state.fatal = false;
    state.connecting = false;

    updateHeader();
    updateModeNote();

    if (ordersChanged || options.force) {
      renderOrders();
    }
  }

  function showFatal(title, text) {
    state.fatal = true;
    state.connecting = false;
    state.orders = [];
    state.signature = '';
    state.openOrders = Object.create(null);

    els.ordersRows.replaceChildren();
    els.ordersList.hidden = true;
    els.visibleCount.textContent = '0';
    els.emptyTitle.textContent = title;
    els.emptyText.textContent = text;
    els.emptyReset.hidden = true;
    els.emptyState.hidden = false;

    updateModeNote();
  }

  /* ─── Сортировка и поиск ──────────────────────────────────────────────── */

  function compareByOrderDesc(a, b) {
    var diff = orderNumber(b.order) - orderNumber(a.order);
    if (diff !== 0) return diff;
    return String(b.order).localeCompare(String(a.order), 'ru');
  }

  function compareByOrderAsc(a, b) {
    var diff = orderNumber(a.order) - orderNumber(b.order);
    if (diff !== 0) return diff;
    return String(a.order).localeCompare(String(b.order), 'ru');
  }

  function compareOrders(a, b) {
    switch (state.sort) {
      case 'order-desc':
        return compareByOrderDesc(a, b);
      case 'order-asc':
        return compareByOrderAsc(a, b);
      case 'manager': {
        var managerDiff = String(a.manager || '').localeCompare(String(b.manager || ''), 'ru');
        return managerDiff !== 0 ? managerDiff : compareByOrderDesc(a, b);
      }
      case 'items': {
        var itemsDiff = b.items.length - a.items.length;
        return itemsDiff !== 0 ? itemsDiff : compareByOrderDesc(a, b);
      }
      case 'new':
      default: {
        var dateDiff = parseOrderDate(b.orderDate) - parseOrderDate(a.orderDate);
        return dateDiff !== 0 ? dateDiff : compareByOrderDesc(a, b);
      }
    }
  }

  function matchesQuery(order, tokens) {
    if (!tokens.length) return true;
    var parts = [order.order, order.manager, order.orderDate];
    for (var i = 0; i < order.items.length; i++) {
      parts.push(
        order.items[i].name,
        order.items[i].project,
        order.items[i].qty,
        order.items[i].due,
        order.items[i].green ? 'зелёный' : 'не зелёный'
      );
    }
    var haystack = normalize(parts.join(' '));
    for (var t = 0; t < tokens.length; t++) {
      if (haystack.indexOf(tokens[t]) === -1) return false;
    }
    return true;
  }

  function getVisibleOrders() {
    var tokens = normalize(state.query).split(/\s+/).filter(Boolean);
    var list = [];

    for (var i = 0; i < state.orders.length; i++) {
      if (matchesQuery(state.orders[i], tokens)) list.push(state.orders[i]);
    }

    list.sort(compareOrders);
    return list;
  }

  /* ─── Строки заказов и раскрывающийся состав ─────────────────────────── */

  function createChevron() {
    var span = document.createElement('span');
    span.className = 'order-row__arrow';
    span.setAttribute('aria-hidden', 'true');
    span.innerHTML = '<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.3" stroke-linecap="round" stroke-linejoin="round"><path d="m9 18 6-6-6-6"/></svg>';
    return span;
  }

  function updateOrderItemState(orderItem, button, details, isOpen) {
    orderItem.classList.toggle('is-open', isOpen);
    button.setAttribute('aria-expanded', isOpen ? 'true' : 'false');
    details.setAttribute('aria-hidden', isOpen ? 'false' : 'true');
  }

  function createOrderItem(order, index) {
    var items = Array.isArray(order.items) ? order.items : [];
    var manager = order.manager || 'Не указан';
    var total = items.length;
    var attentionCount = 0;
    var greenCount = 0;

    for (var i = 0; i < items.length; i++) {
      if (items[i] && items[i].green) greenCount++;
      else attentionCount++;
    }

    var orderId = String(order.order);
    var isOpen = !!state.openOrders[orderId];
    var detailsId = 'order-details-' + safeId(orderId) + '-' + index;

    var orderItem = document.createElement('div');
    orderItem.className = 'order-item';
    orderItem.dataset.order = orderId;
    orderItem.setAttribute('role', 'listitem');
    orderItem.style.setProperty('--i', String(Math.min(index, 18)));

    var button = document.createElement('button');
    button.type = 'button';
    button.className = 'order-row';
    button.setAttribute('aria-expanded', isOpen ? 'true' : 'false');
    button.setAttribute('aria-controls', detailsId);
    button.addEventListener('click', function () {
      var nextOpen = !orderItem.classList.contains('is-open');
      if (nextOpen) state.openOrders[orderId] = true;
      else delete state.openOrders[orderId];
      updateOrderItemState(orderItem, button, details, nextOpen);
    });

    var number = document.createElement('span');
    number.className = 'order-row__order';
    var numero = document.createElement('span');
    numero.className = 'order-row__numero';
    numero.setAttribute('aria-hidden', 'true');
    numero.textContent = '№';
    var numberValue = document.createElement('span');
    numberValue.textContent = orderId;
    number.appendChild(numero);
    number.appendChild(numberValue);

    var managerCell = document.createElement('span');
    managerCell.className = 'order-row__manager';
    var avatar = document.createElement('span');
    avatar.className = 'avatar';
    avatar.setAttribute('aria-hidden', 'true');
    applyAvatar(avatar, order.manager || '—');
    var managerName = document.createElement('span');
    managerName.className = 'manager-name';
    managerName.textContent = manager;
    managerCell.appendChild(avatar);
    managerCell.appendChild(managerName);

    var positions = document.createElement('span');
    positions.className = 'order-row__positions';
    var badge = document.createElement('span');
    badge.className = 'positions-badge';
    badge.textContent = positionsLabel(total);
    positions.appendChild(badge);
    if (greenCount > 0) {
      var note = document.createElement('span');
      note.className = 'positions-note';
      note.textContent = 'не зелёных: ' + attentionCount;
      positions.appendChild(note);
    }

    button.appendChild(number);
    button.appendChild(managerCell);
    button.appendChild(positions);
    button.appendChild(createChevron());

    var details = document.createElement('div');
    details.className = 'order-details';
    details.id = detailsId;
    details.setAttribute('aria-hidden', isOpen ? 'false' : 'true');

    var detailsInner = document.createElement('div');
    detailsInner.className = 'order-details__inner';
    var detailsContent = document.createElement('div');
    detailsContent.className = 'order-details__content';

    if (greenCount > 0) {
      var detailsHead = document.createElement('div');
      detailsHead.className = 'order-details__head';

      var detailsTitle = document.createElement('span');
      detailsTitle.className = 'order-details__title';
      detailsTitle.textContent = 'Позиции заказа';

      var counts = document.createElement('span');
      counts.className = 'order-details__counts';

      var greenChip = document.createElement('span');
      greenChip.className = 'count-chip count-chip--green';
      greenChip.textContent = 'Зелёный срок: ' + greenCount;
      counts.appendChild(greenChip);

      detailsHead.appendChild(detailsTitle);
      detailsHead.appendChild(counts);
      detailsContent.appendChild(detailsHead);
    }

    var table = document.createElement('table');
    table.className = 'items-table';

    var thead = document.createElement('thead');
    var headRow = document.createElement('tr');
    var thName = document.createElement('th');
    thName.scope = 'col';
    thName.textContent = 'Наименование и проект';
    var thQty = document.createElement('th');
    thQty.scope = 'col';
    thQty.className = 'col-qty';
    thQty.textContent = 'Количество';
    var thDue = document.createElement('th');
    thDue.scope = 'col';
    thDue.className = 'col-due';
    thDue.textContent = 'Срок (K)';
    headRow.appendChild(thName);
    headRow.appendChild(thQty);
    headRow.appendChild(thDue);
    thead.appendChild(headRow);
    table.appendChild(thead);

    var tbody = document.createElement('tbody');

    for (var j = 0; j < items.length; j++) {
      var item = items[j] || {};
      var tr = document.createElement('tr');

      var tdName = document.createElement('td');
      var nameWrap = document.createElement('div');
      nameWrap.className = 'item-name-wrap';

      var name = document.createElement('span');
      name.className = 'item-name';
      name.textContent = item.name || '—';
      nameWrap.appendChild(name);

      if (item.project) {
        var project = document.createElement('span');
        project.className = 'item-project';
        project.textContent = item.project;
        nameWrap.appendChild(project);
      }

      tdName.appendChild(nameWrap);

      var tdQty = document.createElement('td');
      tdQty.className = 'col-qty';
      tdQty.textContent = item.qty || '—';

      var tdDue = document.createElement('td');
      tdDue.className = 'col-due';
      var dueChip = document.createElement('span');
      dueChip.className = 'due-chip' + dueChipClass(item);
      dueChip.textContent = item.due || 'не указан';
      tdDue.appendChild(dueChip);

      tr.appendChild(tdName);
      tr.appendChild(tdQty);
      tr.appendChild(tdDue);
      tbody.appendChild(tr);
    }

    table.appendChild(tbody);
    detailsContent.appendChild(table);
    detailsInner.appendChild(detailsContent);
    details.appendChild(detailsInner);

    orderItem.appendChild(button);
    orderItem.appendChild(details);
    updateOrderItemState(orderItem, button, details, isOpen);

    return orderItem;
  }

  function renderOrders() {
    var visible = getVisibleOrders();
    var queryActive = normalize(state.query).length > 0;

    els.ordersRows.replaceChildren();

    if (!state.orders.length) {
      els.ordersList.hidden = true;
      els.visibleCount.textContent = '0';
      els.emptyTitle.textContent = 'Заказов для отображения нет';
      els.emptyText.textContent = 'В таблице нет заказов, где срок в столбце K не выделен зелёным. Если таблица изменилась, обновите данные.';
      els.emptyReset.hidden = true;
      els.emptyState.hidden = false;
      return;
    }

    if (!visible.length) {
      els.ordersList.hidden = true;
      els.visibleCount.textContent = '0 из ' + state.orders.length;
      els.emptyTitle.textContent = 'Ничего не найдено';
      els.emptyText.textContent = 'Попробуйте изменить запрос: поиск работает по номеру заказа, менеджеру, наименованию позиции, проекту, количеству и сроку.';
      els.emptyReset.hidden = false;
      els.emptyState.hidden = false;
      return;
    }

    els.emptyState.hidden = true;
    els.ordersList.hidden = false;
    els.visibleCount.textContent = queryActive ? (visible.length + ' из ' + state.orders.length) : String(visible.length);

    var fragment = document.createDocumentFragment();
    for (var i = 0; i < visible.length; i++) {
      fragment.appendChild(createOrderItem(visible[i], i));
    }
    els.ordersRows.appendChild(fragment);
  }

  /* ─── Живое обновление из локального сервера ─────────────────────────── */

  function isHttp() {
    return location.protocol === 'http:' || location.protocol === 'https:';
  }

  function isLocalServerHost() {
    if (!isHttp()) return false;
    var host = location.hostname;
    return host === 'localhost' || host === '127.0.0.1' || host === '::1' || host === '[::1]';
  }

  function isPublishedHost() {
    return isHttp() && !isLocalServerHost();
  }

  function canUseLiveApi() {
    return isLocalServerHost() && !state.apiUnavailable;
  }

  function fetchLive(options) {
    options = options || {};
    if (state.loading) return Promise.resolve();

    state.loading = true;
    if (options.initial) {
      state.connecting = true;
      updateModeNote();
    }
    if (options.manual) els.refreshBtn.classList.add('is-loading');

    var url = '/api/data?ts=' + Date.now();

    return fetch(url, { cache: 'no-store', headers: { Accept: 'application/json' } })
      .then(function (response) {
        if (!response.ok) throw new Error('HTTP ' + response.status);
        return response.json();
      })
      .then(function (data) {
        if (!data || !data.meta || !Array.isArray(data.orders)) {
          throw new Error('Некорректный формат данных');
        }
        state.live = true;
        state.lastFetchOk = true;
        state.apiUnavailable = false;
        state.connecting = false;
        applyData(data, { liveUpdate: !options.initial });
        updateRefreshButton();
      })
      .catch(function () {
        state.lastFetchOk = false;
        state.connecting = false;
        if (!state.live) {
          // Локальный API не ответил (например, сайт открыт со статичного хостинга) —
          // работаем как обычный статичный сайт и не повторяем запросы.
          state.apiUnavailable = true;
          updateRefreshButton();
        }
        if (!state.meta) {
          showFatal('Не удалось загрузить данные', 'Проверьте, что окно «Табло» запущено, Excel доступен, а таблица не перемещена.');
        } else {
          updateModeNote();
        }
      })
      .then(function () {
        state.loading = false;
        els.refreshBtn.classList.remove('is-loading');
      });
  }

  function handleRefreshClick() {
    if (canUseLiveApi() || state.live) {
      fetchLive({ manual: true });
    } else {
      location.reload();
    }
  }

  function startLivePolling() {
    if (!isLocalServerHost()) return;
    fetchLive({ initial: true });

    setInterval(function () {
      if (!document.hidden && !state.apiUnavailable) fetchLive({ silent: true });
    }, REFRESH_INTERVAL_MS);

    document.addEventListener('visibilitychange', function () {
      if (!document.hidden && !state.apiUnavailable) fetchLive({ silent: true });
    });
  }

  /* ─── События и запуск ────────────────────────────────────────────────── */

  function bindEvents() {
    els.refreshBtn.addEventListener('click', handleRefreshClick);
    els.sortSelect.addEventListener('change', function () {
      state.sort = els.sortSelect.value;
      renderOrders();
    });

    els.searchInput.addEventListener('input', function () {
      state.query = els.searchInput.value;
      els.searchClear.hidden = !state.query;
      clearTimeout(state.searchTimer);
      state.searchTimer = setTimeout(renderOrders, 70);
    });

    function resetSearch() {
      clearTimeout(state.searchTimer);
      state.query = '';
      els.searchInput.value = '';
      els.searchClear.hidden = true;
      renderOrders();
      els.searchInput.focus();
    }

    els.searchClear.addEventListener('click', resetSearch);
    els.emptyReset.addEventListener('click', resetSearch);
  }

  function cacheElements() {
    [
      'updatedDate', 'updatedTime', 'fileModifiedHint', 'refreshBtn',
      'departureDate', 'departureWeekday',
      'searchInput', 'searchClear', 'sortSelect',
      'visibleCount', 'ordersList', 'ordersRows', 'emptyState', 'emptyTitle', 'emptyText', 'emptyReset',
      'fileName', 'sheetName', 'modeNote', 'modeText'
    ].forEach(function (id) {
      els[id] = $(id);
    });
  }

  function boot() {
    cacheElements();
    bindEvents();
    updateRefreshButton();
    updateModeNote();

    var local = window.FORBO_DATA;
    if (local && local.meta && Array.isArray(local.orders)) {
      applyData(local, { force: true });
    } else {
      showFatal('Нет данных для отображения', 'Запустите «Обновить данные.cmd», чтобы сформировать data.js из таблицы Excel, или откройте табло через «Запустить табло.cmd».');
    }

    startLivePolling();
  }

  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', boot);
  } else {
    boot();
  }
})();
