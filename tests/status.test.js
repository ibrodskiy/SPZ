'use strict';

/**
 * Тесты статусов карточки: границы сроков, бессрочные, уточнение,
 * документы, склонения и нормализация кода.
 *
 * Скрипты сайта — обычные файлы без модулей, поэтому загружаются в vm,
 * как их загрузил бы браузер.
 */

const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const test = require('node:test');
const assert = require('node:assert/strict');

const DOCS_JS = path.join(__dirname, '..', 'docs', 'js');

const sandbox = {};
vm.createContext(sandbox);
for (const file of ['format.js', 'status.js']) {
  vm.runInContext(fs.readFileSync(path.join(DOCS_JS, file), 'utf8'), sandbox, { filename: file });
}

const { SPZFormat: format, SPZStatus: status } = sandbox;

/** Объекты и массивы из vm-контекста сравниваем через JSON: у них свои прототипы. */
function plain(value) {
  return JSON.parse(JSON.stringify(value));
}

const TODAY = { year: 2026, month: 11, day: 29 };

function training(overrides) {
  return Object.assign(
    {
      name: 'Охрана труда',
      perpetual: false,
      passed: false,
      last_date: '2025-11-29',
      valid_until: '2026-11-29',
      threshold_days: 30,
      needs_clarification: false,
      scheduled_date: null,
      scheduled_place: '',
    },
    overrides,
  );
}

function documentItem(overrides) {
  return Object.assign(
    { name: 'Политика', number: 'П-01', acknowledged: false, ack_date: null, due_date: null },
    overrides,
  );
}

function dateIn(days) {
  const date = new Date(Date.UTC(TODAY.year, TODAY.month - 1, TODAY.day + days));
  return date.toISOString().slice(0, 10);
}

test('календарные дни считаются без часов и часового пояса', () => {
  assert.equal(format.daysUntil('2026-11-29', TODAY), 0);
  assert.equal(format.daysUntil('2026-11-30', TODAY), 1);
  assert.equal(format.daysUntil('2026-11-28', TODAY), -1);
  assert.equal(format.daysUntil('2027-11-29', TODAY), 365);
});

test('переход на летнее время не сдвигает календарные дни', () => {
  // В Европе 29.03.2026 переводят часы; для календарной арифметики это не важно.
  assert.equal(format.daysUntil('2026-03-30', { year: 2026, month: 3, day: 28 }), 2);
  assert.equal(format.daysUntil('2026-10-26', { year: 2026, month: 10, day: 24 }), 2);
  // Сутки через дату перехода остаются сутками.
  assert.equal(format.daysUntil('2026-03-29', { year: 2026, month: 3, day: 28 }), 1);
});

test('границы статусов обучения', () => {
  const at = (days) => status.trainingStatus(training({ valid_until: dateIn(days) }), TODAY, { urgentDays: 7, defaultThreshold: 30 });

  assert.equal(at(0).code, 'urgent');
  assert.equal(at(0).label, 'Срочно');
  assert.equal(at(1).code, 'urgent');
  assert.equal(at(7).code, 'urgent');
  assert.equal(at(8).code, 'soon');
  assert.equal(at(30).code, 'soon');
  assert.equal(at(31).code, 'ok');
  assert.equal(at(-1).code, 'overdue');
  assert.equal(at(-1).label, 'Просрочено');
});

test('свой порог обучения важнее общего', () => {
  const entry = training({ valid_until: dateIn(20), threshold_days: 15 });
  assert.equal(status.trainingStatus(entry, TODAY, { urgentDays: 7, defaultThreshold: 30 }).code, 'ok');

  const entryWithDefault = training({ valid_until: dateIn(20), threshold_days: 30 });
  assert.equal(status.trainingStatus(entryWithDefault, TODAY, { urgentDays: 7, defaultThreshold: 30 }).code, 'soon');
});

test('бессрочные обучения', () => {
  const passed = status.trainingStatus(training({ perpetual: true, passed: true, valid_until: null }), TODAY, {});
  assert.equal(passed.label, 'Пройдено');
  assert.equal(passed.tone, 'ok');

  const failed = status.trainingStatus(training({ perpetual: true, passed: false, valid_until: null }), TODAY, {});
  assert.equal(failed.label, 'Не пройдено');
  assert.equal(failed.tone, 'danger');
  assert.equal(failed.group, 'attention');
});

test('обучение без дат считается не пройденным', () => {
  const result = status.trainingStatus(training({ valid_until: null, last_date: null }), TODAY, {});
  assert.equal(result.label, 'Не пройдено');
  assert.equal(result.tone, 'danger');
});

test('нужное уточнение — информационный статус, а не красный', () => {
  const result = status.trainingStatus(
    training({ needs_clarification: true, valid_until: dateIn(-5) }),
    TODAY,
    { urgentDays: 7 },
  );

  assert.equal(result.label, 'Данные уточняются');
  assert.equal(result.tone, 'info');
  assert.notEqual(result.tone, 'danger');
  assert.equal(result.group, 'attention');
  assert.match(result.detail, /Указанный срок/);
});

test('запланированная проверка попадает в описание', () => {
  const result = status.trainingStatus(
    training({ valid_until: dateIn(-3), scheduled_date: '2026-12-15', scheduled_place: 'Учебный центр' }),
    TODAY,
    {},
  );

  assert.match(result.detail, /Запланировано: 15\.12\.2026, Учебный центр/);
});

test('документы: ознакомлен, сроки', () => {
  const acknowledged = status.documentStatus(documentItem({ acknowledged: true, ack_date: '2026-11-01' }), TODAY);
  assert.equal(acknowledged.label, 'Ознакомлен');
  assert.match(acknowledged.detail, /01\.11\.2026/);

  const notAcknowledged = status.documentStatus(documentItem(), TODAY);
  assert.equal(notAcknowledged.label, 'Не ознакомлен');
  assert.equal(notAcknowledged.tone, 'danger');

  const withDue = status.documentStatus(documentItem({ due_date: '2026-12-31' }), TODAY);
  assert.match(withDue.detail, /Ознакомиться до 31\.12\.2026/);

  const overdue = status.documentStatus(documentItem({ due_date: '2026-11-01' }), TODAY);
  assert.match(overdue.detail, /Срок прошёл: 01\.11\.2026/);
});

test('склонение дней', () => {
  assert.equal(format.daysWord(1), 'день');
  assert.equal(format.daysWord(2), 'дня');
  assert.equal(format.daysWord(4), 'дня');
  assert.equal(format.daysWord(5), 'дней');
  assert.equal(format.daysWord(11), 'дней');
  assert.equal(format.daysWord(21), 'день');
  assert.equal(format.daysWord(22), 'дня');
  assert.equal(format.daysWord(25), 'дней');
  assert.equal(format.daysPhrase(3), '3 дня');
});

test('«осталось N дн.» с правильным склонением', () => {
  assert.equal(status.remainingPhrase(0), 'Срок сегодня');
  assert.equal(status.remainingPhrase(1), 'остался 1 день');
  assert.equal(status.remainingPhrase(2), 'осталось 2 дня');
  assert.equal(status.remainingPhrase(5), 'осталось 5 дней');
});

test('нормализация кода', () => {
  assert.equal(status.normalizeCode('aaaaa-22222'), 'AAAAA-22222');
  assert.equal(status.normalizeCode(' AAAAA 22222 '), 'AAAAA-22222');
  assert.equal(status.normalizeCode('AAAAA22222'), 'AAAAA-22222');
  assert.equal(status.normalizeCode('aaa'), 'AAA');
  assert.equal(status.normalizeCode(''), '');
  assert.equal(status.normalizeCode(null), '');
});

test('проверка кода', () => {
  assert.equal(status.isValidCode('AAAAA-22222'), true);
  assert.equal(status.isValidCode('aaaaa22222'), true);
  assert.equal(status.isValidCode('AAAAA-2222'), false);
  assert.equal(status.isValidCode('AAAAA-2222O'), false);
  assert.equal(status.isValidCode('AAAAA-22221'), false);
  assert.equal(status.isValidCode(''), false);
});

test('сортировка: внимание, скоро срок, в порядке', () => {
  const entries = [
    { item: { name: 'В порядке' }, status: status.trainingStatus(training({ valid_until: dateIn(100) }), TODAY, {}) },
    { item: { name: 'Скоро' }, status: status.trainingStatus(training({ valid_until: dateIn(20) }), TODAY, {}) },
    { item: { name: 'Срочно' }, status: status.trainingStatus(training({ valid_until: dateIn(2) }), TODAY, {}) },
    { item: { name: 'Просрочено' }, status: status.trainingStatus(training({ valid_until: dateIn(-2) }), TODAY, {}) },
  ];

  const groups = status.groupEntries(entries);
  assert.deepEqual(plain(groups.attention.map((entry) => entry.item.name)), ['Просрочено', 'Срочно']);
  assert.deepEqual(plain(groups.soon.map((entry) => entry.item.name)), ['Скоро']);
  assert.deepEqual(plain(groups.ok.map((entry) => entry.item.name)), ['В порядке']);
});

test('устаревание публикации', () => {
  assert.equal(status.isPublishedStale('2026-11-29', TODAY, 7), false);
  assert.equal(status.isPublishedStale('2026-11-23', TODAY, 7), false);
  assert.equal(status.isPublishedStale('2026-11-22', TODAY, 7), false);
  assert.equal(status.isPublishedStale('2026-11-21', TODAY, 7), true);
  assert.equal(status.isPublishedStale(null, TODAY, 7), false);
});

test('формат даты и времени', () => {
  assert.equal(format.formatDate('2027-01-05'), '05.01.2027');
  assert.equal(format.formatDate(''), '');
  assert.equal(format.formatDate('мусор'), '');
  assert.equal(format.formatDateTime(''), '');

  const formatted = format.formatDateTime('2026-11-29T05:00:00.000Z');
  assert.match(formatted, /^\d{2}\.\d{2}\.\d{4} \d{2}:\d{2}$/);
});
