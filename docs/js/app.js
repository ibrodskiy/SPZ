/**
 * Логика страницы: код доступа, запрос карточки, экраны и рендер.
 *
 * Правила:
 *   - данные из API вставляются только через textContent и DOM-API (никакого innerHTML);
 *   - код уходит только на адрес API, в адресной строке не остаётся;
 *   - при недоступности сети показывается последняя сохранённая карточка.
 */
(function (global) {
  'use strict';

  var doc = global.document;
  var format = global.SPZFormat;
  var status = global.SPZStatus;

  var STORAGE_CODE = 'spz.code';
  var STORAGE_CARD = 'spz.card';
  var MAX_RETRY_DELAY_MS = 800;

  var state = {
    code: '',
    card: null,
    cardSavedAt: '',
    lastFetchAt: 0,
    loading: false
  };

  var itemSequence = 0;

  // ------------------------------------------------------------------
  // DOM-построители. Вынесены в AppDom, чтобы их можно было проверить
  // в Node на подставном документе: данные должны попадать в текст, а не в HTML.
  // ------------------------------------------------------------------

  function createChip(targetDoc, entryStatus) {
    var chip = targetDoc.createElement('span');
    chip.className = 'chip chip--' + entryStatus.tone;

    var icon = targetDoc.createElement('span');
    icon.className = 'chip__icon';
    icon.setAttribute('aria-hidden', 'true');
    icon.textContent = entryStatus.icon;

    var label = targetDoc.createElement('span');
    label.className = 'chip__label';
    label.textContent = entryStatus.label;

    chip.appendChild(icon);
    chip.appendChild(label);
    return chip;
  }

  function appendDetailRow(targetDoc, list, term, value) {
    if (!value) {
      return;
    }

    var termNode = targetDoc.createElement('dt');
    termNode.textContent = term;

    var valueNode = targetDoc.createElement('dd');
    valueNode.textContent = value;

    list.appendChild(termNode);
    list.appendChild(valueNode);
  }

  function createDetails(targetDoc, entry, kind) {
    var details = targetDoc.createElement('div');
    details.className = 'item__details';
    var list = targetDoc.createElement('dl');
    list.className = 'details';

    if (kind === 'training') {
      var training = entry.item;
      appendDetailRow(targetDoc, list, 'Тип', training.perpetual ? 'Бессрочное' : 'Периодическое');
      if (training.last_date) {
        appendDetailRow(targetDoc, list, 'Последняя проверка', format.formatDate(training.last_date));
      }
      if (training.valid_until) {
        appendDetailRow(targetDoc, list, 'Действует до', format.formatDate(training.valid_until));
      }
      if (training.threshold_days) {
        appendDetailRow(targetDoc, list, 'Порог «Скоро срок»', format.daysPhrase(training.threshold_days));
      }
      if (training.scheduled_date) {
        var place = training.scheduled_place ? ', ' + String(training.scheduled_place).trim() : '';
        appendDetailRow(targetDoc, list, 'Запланировано', format.formatDate(training.scheduled_date) + place);
      }
      if (training.needs_clarification) {
        appendDetailRow(targetDoc, list, 'Примечание', 'Данные могут запаздывать — уточните у ответственного.');
      }
    } else {
      var document = entry.item;
      if (document.ack_date) {
        appendDetailRow(targetDoc, list, 'Дата ознакомления', format.formatDate(document.ack_date));
      }
      if (document.due_date) {
        appendDetailRow(targetDoc, list, 'Ознакомиться до', format.formatDate(document.due_date));
      }
      if (!document.acknowledged) {
        appendDetailRow(targetDoc, list, 'Состояние', 'Ознакомление не отмечено.');
      }
    }

    if (!list.firstChild) {
      appendDetailRow(targetDoc, list, 'Подробности', 'Нет дополнительных данных.');
    }

    details.appendChild(list);
    return details;
  }

  function createItem(targetDoc, entry, kind) {
    itemSequence += 1;
    var detailsId = 'item-details-' + itemSequence;

    var item = targetDoc.createElement('li');
    item.className = 'item';

    var button = targetDoc.createElement('button');
    button.type = 'button';
    button.className = 'item__button';
    button.setAttribute('aria-expanded', 'false');
    button.setAttribute('aria-controls', detailsId);

    var head = targetDoc.createElement('span');
    head.className = 'item__head';

    var title = targetDoc.createElement('span');
    title.className = 'item__name';
    title.textContent = String(entry.item.name || '');

    head.appendChild(title);
    head.appendChild(createChip(targetDoc, entry.status));
    button.appendChild(head);

    if (entry.status.detail) {
      var detail = targetDoc.createElement('span');
      detail.className = 'item__detail';
      detail.textContent = entry.status.detail;
      button.appendChild(detail);
    }

    if (kind === 'document' && entry.item.number) {
      var numberLine = targetDoc.createElement('span');
      numberLine.className = 'item__detail';
      numberLine.textContent = 'Номер: ' + String(entry.item.number);
      button.appendChild(numberLine);
    }

    var details = createDetails(targetDoc, entry, kind);
    details.id = detailsId;
    details.hidden = true;

    button.addEventListener('click', function () {
      var expanded = button.getAttribute('aria-expanded') === 'true';
      button.setAttribute('aria-expanded', expanded ? 'false' : 'true');
      details.hidden = expanded;
    });

    item.appendChild(button);
    item.appendChild(details);
    return item;
  }

  var AppDom = {
    createChip: createChip,
    createDetails: createDetails,
    createItem: createItem
  };

  global.AppDom = AppDom;

  // ------------------------------------------------------------------
  // Эксплуатация
  // ------------------------------------------------------------------

  function byId(id) {
    return doc.getElementById(id);
  }

  function showScreen(name) {
    var screens = ['code', 'loading', 'message', 'card'];
    for (var i = 0; i < screens.length; i++) {
      var screen = byId('screen-' + screens[i]);
      if (screen) {
        screen.hidden = screens[i] !== name;
      }
    }

    var changeButton = byId('change-code');
    if (changeButton) {
      changeButton.hidden = name !== 'card';
    }

    var refreshButton = byId('refresh-card');
    if (refreshButton) {
      refreshButton.hidden = name !== 'card';
    }

    if (name === 'code') {
      var input = byId('code-input');
      if (input) {
        input.focus();
      }
    }
  }

  function clearNode(node) {
    while (node.firstChild) {
      node.removeChild(node.firstChild);
    }
  }

  function readStored(key) {
    try {
      return global.localStorage.getItem(key) || '';
    } catch (err) {
      return '';
    }
  }

  function writeStored(key, value) {
    try {
      global.localStorage.setItem(key, value);
    } catch (err) {
      // Приватный режим или переполнение — просто не сохраняем.
    }
  }

  function removeStored(key) {
    try {
      global.localStorage.removeItem(key);
    } catch (err) {
      // Ничего страшного.
    }
  }

  function readSavedCard() {
    var raw = readStored(STORAGE_CARD);
    if (!raw) {
      return null;
    }

    try {
      var parsed = JSON.parse(raw);
      if (!parsed || !parsed.card || !parsed.card.employee) {
        return null;
      }
      return parsed;
    } catch (err) {
      removeStored(STORAGE_CARD);
      return null;
    }
  }

  function saveCard(code, card) {
    var savedAt = new Date().toISOString();
    state.card = card;
    state.cardSavedAt = savedAt;
    writeStored(STORAGE_CARD, JSON.stringify({ code: code, savedAt: savedAt, card: card }));
  }

  function forgetEverything() {
    state.code = '';
    state.card = null;
    state.cardSavedAt = '';
    state.lastFetchAt = 0;
    removeStored(STORAGE_CODE);
    removeStored(STORAGE_CARD);
  }

  function buildSections(card) {
    var container = byId('sections');
    clearNode(container);

    var settings = card.settings || {};
    var options = {
      urgentDays: Number(global.CONFIG.URGENT_DAYS) || 7,
      defaultThreshold: Number(settings.default_threshold) || 30
    };
    var today = format.localTodayParts();

    var trainings = (card.employee.trainings || []).map(function (item) {
      return { item: item, status: status.trainingStatus(item, today, options), kind: 'training' };
    });
    var documents = (card.employee.documents || []).map(function (item) {
      return { item: item, status: status.documentStatus(item, today), kind: 'document' };
    });

    appendSection(container, 'Обучения и инструктажи', trainings, 'training');
    appendSection(container, 'Нормативные документы', documents, 'document');
  }

  function appendSection(container, title, entries, kind) {
    var section = doc.createElement('section');
    section.className = 'section';

    var heading = doc.createElement('h2');
    heading.className = 'section__title';
    heading.textContent = title;
    section.appendChild(heading);

    if (!entries.length) {
      var empty = doc.createElement('p');
      empty.className = 'muted';
      empty.textContent = 'Записей нет.';
      section.appendChild(empty);
    } else {
      var groups = status.groupEntries(entries);
      var order = [status.GROUP_ATTENTION, status.GROUP_SOON, status.GROUP_OK];

      for (var i = 0; i < order.length; i++) {
        var groupKey = order[i];
        var groupEntries = groups[groupKey];
        if (!groupEntries.length) {
          continue;
        }

        var group = doc.createElement('div');
        group.className = 'group group--' + groupKey;

        var groupTitle = doc.createElement('h3');
        groupTitle.className = 'group__title';
        groupTitle.textContent = status.groupLabel(groupKey);
        group.appendChild(groupTitle);

        var list = doc.createElement('ul');
        list.className = 'items';

        for (var j = 0; j < groupEntries.length; j++) {
          list.appendChild(createItem(doc, groupEntries[j], kind));
        }

        group.appendChild(list);
        section.appendChild(group);
      }
    }

    container.appendChild(section);
  }

  function renderContacts(settings) {
    var footer = byId('contacts');
    clearNode(footer);

    var responsible = (settings && settings.responsible) || {};
    var phone = String(responsible.phone || '').trim();
    var email = String(responsible.email || '').trim();
    var hasContacts = Boolean(responsible.name || phone || email);

    footer.hidden = !hasContacts;
    if (!hasContacts) {
      return;
    }

    var title = doc.createElement('h2');
    title.className = 'contacts__title';
    title.textContent = 'Ответственный за обучение';
    footer.appendChild(title);

    if (responsible.name) {
      var name = doc.createElement('p');
      name.textContent = String(responsible.name);
      footer.appendChild(name);
    }

    if (phone) {
      var phoneLine = doc.createElement('p');
      var phoneLink = doc.createElement('a');
      phoneLink.href = 'tel:' + phone.replace(/[^\d+]/g, '');
      phoneLink.textContent = phone;
      phoneLine.appendChild(phoneLink);
      footer.appendChild(phoneLine);
    }

    if (email) {
      var emailLine = doc.createElement('p');
      if (email.indexOf('@') > 0 && email.indexOf(' ') === -1) {
        var emailLink = doc.createElement('a');
        emailLink.href = 'mailto:' + email;
        emailLink.textContent = email;
        emailLine.appendChild(emailLink);
      } else {
        emailLine.textContent = email;
      }
      footer.appendChild(emailLine);
    }
  }

  function renderCard(card, savedAt, offline) {
    byId('employee-name').textContent = String(card.employee.name || '');
    byId('employee-position').textContent = String(card.employee.position || '');

    var published = format.formatDateTime(card.published_at);
    byId('data-freshness').textContent = published ? 'Данные на ' + published : 'Дата публикации неизвестна';

    var settings = card.settings || {};
    var staleDays = Number(settings.stale_days) || Number(global.CONFIG.DEFAULT_STALE_DAYS) || 7;
    var staleBanner = byId('stale-banner');
    if (status.isPublishedStale(card.published_at, format.localTodayParts(), staleDays)) {
      staleBanner.textContent = 'Данные опубликованы давно и могут быть неактуальны. Уточните у ответственного.';
      staleBanner.hidden = false;
    } else {
      staleBanner.hidden = true;
    }

    var offlineBanner = byId('offline-banner');
    if (offline) {
      var savedText = format.formatDateTime(savedAt || card.published_at);
      offlineBanner.textContent = 'Нет связи. Показаны данные на ' + (savedText || 'неизвестное время') + '.';
      offlineBanner.hidden = false;
    } else {
      offlineBanner.hidden = true;
    }

    buildSections(card);
    renderContacts(settings);
    showScreen('card');
  }

  function showMessage(title, text) {
    byId('message-title').textContent = title;
    byId('message-text').textContent = text;

    var retry = byId('message-retry');
    retry.hidden = !state.code;

    showScreen('message');
  }

  function showSavedCardOrMessage(title, text) {
    var saved = readSavedCard();
    if (saved && saved.card && status.normalizeCode(saved.code) === state.code) {
      renderCard(saved.card, saved.savedAt, true);
      return;
    }
    showMessage(title, text);
  }

  function requestCard(code) {
    var url = global.CONFIG.API_URL + '?action=card&code=' + encodeURIComponent(code);
    var controller = typeof global.AbortController !== 'undefined' ? new global.AbortController() : null;
    var timer = null;

    if (controller) {
      timer = global.setTimeout(function () {
        controller.abort();
      }, Number(global.CONFIG.FETCH_TIMEOUT_MS) || 20000);
    }

    function done() {
      if (timer) {
        global.clearTimeout(timer);
      }
    }

    return global.fetch(url, {
      method: 'GET',
      credentials: 'omit',
      signal: controller ? controller.signal : undefined
    }).then(function (response) {
      return response.text().then(function (text) {
        done();
        return { httpStatus: response.status, text: text };
      });
    }, function (error) {
      done();
      throw error;
    });
  }

  function parseCardResponse(text) {
    if (!text) {
      return null;
    }

    try {
      var parsed = JSON.parse(text);
      if (!parsed || typeof parsed !== 'object' || typeof parsed.ok !== 'boolean') {
        return null;
      }
      return parsed;
    } catch (err) {
      return null;
    }
  }

  function handleCardSuccess(code, card) {
    saveCard(code, card);
    writeStored(STORAGE_CODE, code);
    state.code = code;
    state.lastFetchAt = Date.now();
    renderCard(card, state.cardSavedAt, false);
  }

  function handleNotFound() {
    forgetEverything();
    showMessage(
      'Код не найден',
      'Проверьте ссылку или обратитесь к ответственному за обучение: возможно, код устарел или в нём опечатка.'
    );
  }

  function handleUnavailable() {
    showSavedCardOrMessage(
      'Сервер недоступен',
      'Не удалось получить данные. Показать сохранённую карточку тоже не получилось — проверьте подключение и попробуйте ещё раз.'
    );
  }

  function handleNetworkError() {
    showSavedCardOrMessage(
      'Нет связи',
      'Не удалось связаться с сервером. Проверьте интернет и попробуйте ещё раз.'
    );
  }

  function loadCard(code, options) {
    var settings = options || {};
    state.loading = true;

    if (!settings.silent) {
      showScreen('loading');
    }

    var attempt = 0;

    function attemptOnce() {
      attempt += 1;
      return requestCard(code).then(function (raw) {
        var parsed = parseCardResponse(raw.text);

        if (!parsed) {
          throw new Error('bad_response');
        }

        state.loading = false;

        if (parsed.ok && parsed.employee) {
          handleCardSuccess(code, parsed);
          return;
        }

        if (parsed.error === 'not_found') {
          handleNotFound();
          return;
        }

        handleUnavailable();
      }).catch(function () {
        if (attempt < 2) {
          return new Promise(function (resolve) {
            global.setTimeout(resolve, MAX_RETRY_DELAY_MS);
          }).then(attemptOnce);
        }

        state.loading = false;
        handleNetworkError();
      });
    }

    return attemptOnce();
  }

  function startWithCode(code) {
    if (state.code && state.code !== code) {
      removeStored(STORAGE_CARD);
      state.card = null;
      state.cardSavedAt = '';
    }

    state.code = code;
    writeStored(STORAGE_CODE, code);
    loadCard(code);
  }

  function resetToCodeScreen() {
    forgetEverything();
    var input = byId('code-input');
    if (input) {
      input.value = '';
    }
    var error = byId('code-error');
    if (error) {
      error.hidden = true;
    }
    showScreen('code');
  }

  function handleSubmit(event) {
    event.preventDefault();

    var input = byId('code-input');
    var error = byId('code-error');
    var raw = input.value;

    var hashIndex = raw.indexOf('#');
    if (hashIndex >= 0) {
      raw = raw.slice(hashIndex + 1);
    }

    var code = status.normalizeCode(raw);

    if (!status.isValidCode(code)) {
      error.textContent = 'Код должен состоять из 10 символов: XXXXX-XXXXX. Проверьте, нет ли лишних знаков.';
      error.hidden = false;
      input.value = code;
      input.focus();
      return;
    }

    error.hidden = true;
    input.value = code;
    startWithCode(code);
  }

  function registerServiceWorker() {
    if (!('serviceWorker' in global.navigator)) {
      return;
    }

    try {
      global.navigator.serviceWorker.register('sw.js').catch(function () {
        // Без service worker сайт всё равно работает.
      });
    } catch (err) {
      // Ничего страшного.
    }
  }

  function refreshIfStale() {
    if (!state.code || state.loading) {
      return;
    }

    var interval = Number(global.CONFIG.REFRESH_INTERVAL_MS) || 300000;
    if (Date.now() - state.lastFetchAt < interval) {
      return;
    }

    loadCard(state.code, { silent: true });
  }

  function init() {
    var form = byId('code-form');
    if (form) {
      form.addEventListener('submit', handleSubmit);
    }

    // Видимая нормализация: пробелы убираются, дефис ставится сам.
    var codeInput = byId('code-input');
    if (codeInput) {
      codeInput.addEventListener('blur', function () {
        codeInput.value = status.normalizeCode(codeInput.value);
      });
    }

    var changeButton = byId('change-code');
    if (changeButton) {
      changeButton.addEventListener('click', function () {
        resetToCodeScreen();
      });
    }

    var refreshButton = byId('refresh-card');
    if (refreshButton) {
      refreshButton.addEventListener('click', function () {
        if (state.code) {
          loadCard(state.code);
        }
      });
    }

    var retry = byId('message-retry');
    if (retry) {
      retry.addEventListener('click', function () {
        if (state.code) {
          loadCard(state.code);
        } else {
          showScreen('code');
        }
      });
    }

    var enterCode = byId('message-enter-code');
    if (enterCode) {
      enterCode.addEventListener('click', resetToCodeScreen);
    }

    doc.addEventListener('visibilitychange', function () {
      if (doc.visibilityState === 'visible') {
        refreshIfStale();
      }
    });

    global.addEventListener('online', refreshIfStale);

    registerServiceWorker();

    var hash = global.location.hash ? global.location.hash.slice(1) : '';
    if (hash) {
      try {
        global.history.replaceState(null, '', global.location.pathname + global.location.search);
      } catch (err) {
        // Старые браузеры могут не поддерживать — не критично.
      }
    }

    var codeFromHash = '';
    if (hash) {
      try {
        codeFromHash = status.normalizeCode(decodeURIComponent(hash));
      } catch (err) {
        codeFromHash = status.normalizeCode(hash);
      }
    }
    var storedCode = status.normalizeCode(readStored(STORAGE_CODE));
    var code = status.isValidCode(codeFromHash) ? codeFromHash : storedCode;

    if (!status.isValidCode(code)) {
      forgetEverything();
      showScreen('code');
      return;
    }

    // Сохранённая карточка другого сотрудника не должна показываться.
    var savedCard = readSavedCard();
    if (savedCard && status.normalizeCode(savedCard.code) !== code) {
      removeStored(STORAGE_CARD);
    }

    state.code = code;
    writeStored(STORAGE_CODE, code);
    loadCard(code);
  }

  if (doc.readyState === 'loading') {
    doc.addEventListener('DOMContentLoaded', init);
  } else {
    init();
  }
})(typeof window !== 'undefined' ? window : globalThis);
