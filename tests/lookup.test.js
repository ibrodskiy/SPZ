'use strict';

/**
 * Тесты выдачи карточки: чистые функции из Lookup.gs и проверка кода из Validate.gs.
 *
 * Ни Apps Script, ни Google Таблица не нужны: файлы загружаются в vm,
 * как это делает Node для любого скрипта без модулей.
 */

const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const test = require('node:test');
const assert = require('node:assert/strict');

const PROJECT_ROOT = path.join(__dirname, '..');
const VALIDATE_PATH = path.join(PROJECT_ROOT, 'apps-script', 'Validate.gs');
const LOOKUP_PATH = path.join(PROJECT_ROOT, 'apps-script', 'Lookup.gs');

const sandbox = {};
vm.createContext(sandbox);
vm.runInContext(fs.readFileSync(VALIDATE_PATH, 'utf8'), sandbox, { filename: VALIDATE_PATH });
vm.runInContext(fs.readFileSync(LOOKUP_PATH, 'utf8'), sandbox, { filename: LOOKUP_PATH });

const { normalizeCode, isValidCode, constantTimeEquals, findEntryIndex, buildCardPayload } = sandbox;

/** Учебная «хеш-функция»: в реальном сервере здесь HMAC-SHA256. */
function fakeHash(code) {
  return 'hash:' + normalizeCode(code);
}

/** Объекты из vm-контекста сравниваем через JSON: у них свои прототипы. */
function plain(value) {
  return JSON.parse(JSON.stringify(value));
}

function employeeJson(extra) {
  return JSON.stringify({
    id: 'E0001',
    code: 'AAAAA-22222',
    name: 'Петров Пётр Петрович',
    position: 'Машинист',
    email: 'petrov@example.com',
    trainings: [{ name: 'Охрана труда', threshold_days: 30 }],
    documents: [{ name: 'Политика', acknowledged: true }],
    ...extra,
  });
}

const SETTINGS_JSON = JSON.stringify({
  default_threshold: 30,
  stale_days: 7,
  responsible: { name: 'Орлова Ирина Викторовна', email: 'responsible@example.com', phone: '+7 000 000-00-00' },
  site_url: 'https://example.com/',
});

const META = {
  published_at: '2026-11-29T05:00:00.000Z',
  generated_at: '2026-11-29T04:00:00.000Z',
  server_time: '2026-11-29T05:00:01.000Z',
};

test('findEntryIndex находит нужную строку', () => {
  const hashes = [fakeHash('AAAAA-22222'), fakeHash('BCDEG-34567'), fakeHash('HJKMN-PQRST')];
  assert.equal(findEntryIndex(hashes, fakeHash('BCDEG-34567')), 1);
  assert.equal(findEntryIndex(hashes, fakeHash('HJKMN-PQRST')), 2);
});

test('findEntryIndex возвращает -1, если хеша нет', () => {
  const hashes = [fakeHash('AAAAA-22222'), fakeHash('BCDEG-34567')];
  assert.equal(findEntryIndex(hashes, fakeHash('HJKMN-PQRST')), -1);
});

test('findEntryIndex на пустой таблице возвращает -1', () => {
  assert.equal(findEntryIndex([], fakeHash('AAAAA-22222')), -1);
  assert.equal(findEntryIndex([], ''), -1);
});

test('findEntryIndex не падает на мусоре', () => {
  assert.equal(findEntryIndex(null, 'hash'), -1);
  assert.equal(findEntryIndex([null, undefined, 42, 'hash:x'], 'hash:x'), 3);
  assert.equal(findEntryIndex(['a'], ''), -1);
  assert.equal(findEntryIndex(['a'], null), -1);
});

test('constantTimeEquals сравнивает строки без раннего выхода', () => {
  assert.equal(constantTimeEquals('abc', 'abc'), true);
  assert.equal(constantTimeEquals('abc', 'abd'), false);
  assert.equal(constantTimeEquals('abc', 'abcd'), false);
  assert.equal(constantTimeEquals('', ''), true);
  assert.equal(constantTimeEquals(null, 'abc'), false);
});

test('код в другом регистре и с дефисом находит ту же запись', () => {
  const hashes = [fakeHash('AAAAA-22222'), fakeHash('BCDEG-34567')];

  const variants = ['aaaaa22222', 'AAAAA-22222', 'aaaaa-22222', ' AAAAA 22222 '];
  for (const variant of variants) {
    assert.equal(normalizeCode(variant), 'AAAAA22222', variant);
    assert.equal(isValidCode(variant), true, variant);
    assert.equal(findEntryIndex(hashes, fakeHash(variant)), 0, variant);
  }
});

test('невалидный код не проходит проверку', () => {
  for (const code of ['', 'AAAAA-2222', 'AAAAA-2222O', 'AAAAA-22221', 'ABCDE-FGHIJ']) {
    assert.equal(isValidCode(code), false, code);
  }
});

test('ответ карточки не содержит код, email и внутренний номер', () => {
  const payload = buildCardPayload(employeeJson(), SETTINGS_JSON, META);

  assert.equal(payload.ok, true);
  assert.deepEqual(Object.keys(payload.employee).sort(), ['documents', 'name', 'position', 'trainings']);

  const serialized = JSON.stringify(payload);
  assert.equal(serialized.includes('AAAAA22222'), false, 'код доступа не должен попадать в ответ');
  assert.equal(serialized.includes('petrov@example.com'), false, 'email сотрудника не должен попадать в ответ');
  assert.equal(serialized.includes('"id"'), false, 'внутренний номер не должен попадать в ответ');
  assert.equal('employees' in payload, false, 'ответ не должен содержать список сотрудников');
});

test('ответ карточки содержит только одного сотрудника и его настройки', () => {
  const payload = buildCardPayload(employeeJson(), SETTINGS_JSON, META);

  assert.equal(payload.employee.name, 'Петров Пётр Петрович');
  assert.equal(payload.employee.position, 'Машинист');
  assert.equal(payload.employee.trainings.length, 1);
  assert.equal(payload.employee.documents.length, 1);

  assert.equal(payload.settings.default_threshold, 30);
  assert.equal(payload.settings.stale_days, 7);
  assert.equal(payload.settings.responsible.email, 'responsible@example.com');
  assert.equal(payload.settings.site_url, 'https://example.com/');

  assert.equal(payload.published_at, META.published_at);
  assert.equal(payload.generated_at, META.generated_at);
  assert.equal(payload.server_time, META.server_time);
});

test('испорченный JSON сотрудника даёт unavailable', () => {
  assert.deepEqual(plain(buildCardPayload('не json', SETTINGS_JSON, META)), { ok: false, error: 'unavailable' });
  assert.deepEqual(plain(buildCardPayload('', SETTINGS_JSON, META)), { ok: false, error: 'unavailable' });
  assert.deepEqual(plain(buildCardPayload('[]', SETTINGS_JSON, META)), { ok: false, error: 'unavailable' });
  assert.deepEqual(plain(buildCardPayload(null, SETTINGS_JSON, META)), { ok: false, error: 'unavailable' });
});

test('без настроек карточка всё равно собирается', () => {
  const payload = buildCardPayload(employeeJson(), '', null);

  assert.equal(payload.ok, true);
  assert.equal(payload.settings.default_threshold, null);
  assert.equal(payload.settings.site_url, '');
  assert.deepEqual(plain(payload.settings.responsible), { name: '', email: '', phone: '' });
  assert.equal(payload.published_at, null);
});

test('обучения и документы всегда массивы', () => {
  const payload = buildCardPayload(JSON.stringify({ name: 'Тест', position: 'Слесарь' }), SETTINGS_JSON, META);

  assert.deepEqual(plain(payload.employee.trainings), []);
  assert.deepEqual(plain(payload.employee.documents), []);
});
