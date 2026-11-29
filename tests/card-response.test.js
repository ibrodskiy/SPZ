'use strict';

/**
 * Тест выдачи карточки на подставных сервисах Google.
 *
 * Настоящий Apps Script не запускается: SpreadsheetApp, PropertiesService,
 * CacheService и Utilities заменены маленькими заглушками в памяти.
 * Проверяется связка doGet -> cardResponse -> Lookup/Validate:
 * найден, не найден, невалидный код, пустой снимок, нет секрета,
 * счётчик неудач и сброс его одной строкой в журнал.
 */

const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const crypto = require('node:crypto');
const test = require('node:test');
const assert = require('node:assert/strict');

const PROJECT_ROOT = path.join(__dirname, '..');
const APPS = path.join(PROJECT_ROOT, 'apps-script');

const SECRET = 'test-secret-for-lookup';
const CODE = 'AAAAA-22222';
const EMPLOYEE_JSON = JSON.stringify({
  id: 'E0001',
  code: CODE,
  name: 'Петров Пётр Петрович',
  position: 'Машинист',
  email: 'petrov@example.com',
  trainings: [{ name: 'Охрана труда', valid_until: '2026-03-14' }],
  documents: [{ name: 'Политика', acknowledged: true }],
});
const SETTINGS_JSON = JSON.stringify({
  default_threshold: 30,
  stale_days: 7,
  responsible: { name: 'Орлова Ирина Викторовна', email: 'responsible@example.com', phone: '+7 000 000-00-00' },
  site_url: 'https://example.com/',
});

function makeSheet(name, rows) {
  const sheet = {
    name,
    rows,
    getLastRow() {
      return rows.length;
    },
    getMaxRows() {
      return Math.max(rows.length, 1);
    },
    getRange(row, col, numRows, numCols) {
      return {
        getValues() {
          const out = [];
          for (let i = 0; i < numRows; i += 1) {
            const source = rows[row - 1 + i] || [];
            const line = [];
            for (let j = 0; j < numCols; j += 1) {
              const value = source[col - 1 + j];
              line.push(value === undefined ? null : value);
            }
            out.push(line);
          }
          return out;
        },
        setValues() {
          return this;
        },
        getValue() {
          const source = rows[row - 1] || [];
          return source[col - 1] === undefined ? null : source[col - 1];
        },
        clearContent() {
          return this;
        },
      };
    },
    appendRow(values) {
      rows.push(values.slice());
    },
    insertRowsAfter() {},
    setFrozenRows() {},
  };
  return sheet;
}

function boot(options) {
  const cache = new Map();
  const journal = makeSheet('Журнал', [['время', 'действие', 'результат', 'сотрудников']]);
  const sheets = [
    makeSheet('Снимок', options.snapshotRows),
    makeSheet('Снимок_пред', [['code_hash', 'internal_id', 'json']]),
    makeSheet('Мета', options.metaRows),
    journal,
  ];

  const spreadsheet = {
    getSheetByName(name) {
      return sheets.find((sheet) => sheet.name === name) || null;
    },
    insertSheet(name) {
      const sheet = makeSheet(name, []);
      sheets.push(sheet);
      return sheet;
    },
  };

  const context = {
    SpreadsheetApp: { getActiveSpreadsheet: () => spreadsheet },
    PropertiesService: {
      getScriptProperties: () => ({ getProperty: (key) => (key in options.properties ? options.properties[key] : null) }),
    },
    CacheService: {
      getScriptCache: () => ({
        get: (key) => (cache.has(key) ? cache.get(key) : null),
        put: (key, value) => cache.set(key, value),
        remove: (key) => cache.delete(key),
      }),
    },
    Utilities: {
      computeHmacSha256Signature(value, key) {
        const buffer = crypto.createHmac('sha256', key).update(String(value)).digest();
        return Array.from(buffer).map((byte) => (byte > 127 ? byte - 256 : byte));
      },
    },
    ContentService: {
      createTextOutput: (text) => ({ text, mime: null, setMimeType(mime) { this.mime = mime; return this; } }),
      MimeType: { JSON: 'application/json' },
    },
    LockService: { getScriptLock: () => ({ tryLock: () => true, releaseLock() {} }) },
  };

  vm.createContext(context);
  for (const file of ['Validate.gs', 'Lookup.gs', 'Code.gs']) {
    vm.runInContext(fs.readFileSync(path.join(APPS, file), 'utf8'), context, { filename: file });
  }

  return { context, cache, journal, sheets };
}

function requestCard(context, code) {
  const response = context.doGet({ parameter: { action: 'card', code } });
  return JSON.parse(response.text);
}

/** Тот же хеш, что считает сервер: HMAC-SHA256 от нормализованного кода. */
function hashOf(code) {
  const normalized = code.replace(/[\s-]+/g, '').toUpperCase();
  return crypto.createHmac('sha256', SECRET).update(normalized).digest('hex');
}

function snapshotRows() {
  return [['code_hash', 'internal_id', 'json'], [hashOf(CODE), 'E0001', EMPLOYEE_JSON]];
}

function metaRows(publishedAt) {
  return [
    ['published_at', 'generated_at', 'schema_version', 'employees_count', 'settings'],
    [publishedAt, '2026-11-29T04:00:00.000Z', 1, 1, SETTINGS_JSON],
  ];
}

test('карточка находится по коду и не содержит лишних полей', () => {
  const booted = boot({
    snapshotRows: snapshotRows(),
    metaRows: metaRows('2026-11-29T05:00:00.000Z'),
    properties: { HASH_SECRET: SECRET },
  });

  const payload = requestCard(booted.context, CODE);

  assert.equal(payload.ok, true);
  assert.equal(payload.employee.name, 'Петров Пётр Петрович');
  assert.equal(payload.employee.position, 'Машинист');
  assert.deepEqual(Object.keys(payload.employee).sort(), ['documents', 'name', 'position', 'trainings']);
  assert.equal(JSON.stringify(payload).includes('petrov@example.com'), false);

  assert.equal(payload.settings.default_threshold, 30);
  assert.equal(payload.published_at, '2026-11-29T05:00:00.000Z');
  assert.equal(typeof payload.server_time, 'string');
});

test('код в другом регистре и без дефиса находит ту же карточку', () => {
  const booted = boot({
    snapshotRows: snapshotRows(),
    metaRows: metaRows('2026-11-29T05:00:00.000Z'),
    properties: { HASH_SECRET: SECRET },
  });

  const payload = requestCard(booted.context, 'aaaaa22222');
  assert.equal(payload.ok, true);
  assert.equal(payload.employee.name, 'Петров Пётр Петрович');
});

test('неизвестный и невалидный код дают одинаковый not_found', () => {
  const booted = boot({
    snapshotRows: snapshotRows(),
    metaRows: metaRows('2026-11-29T05:00:00.000Z'),
    properties: { HASH_SECRET: SECRET },
  });

  const unknown = requestCard(booted.context, 'HJKMN-PQRST');
  const invalid = requestCard(booted.context, 'AAAAA-2222O');

  assert.deepEqual(unknown, { ok: false, error: 'not_found' });
  assert.deepEqual(invalid, { ok: false, error: 'not_found' });
});

test('пустой снимок и отсутствие секрета дают unavailable', () => {
  const empty = boot({
    snapshotRows: [['code_hash', 'internal_id', 'json']],
    metaRows: [['published_at', 'generated_at', 'schema_version', 'employees_count', 'settings']],
    properties: { HASH_SECRET: SECRET },
  });
  assert.deepEqual(requestCard(empty.context, CODE), { ok: false, error: 'unavailable' });

  const noSecret = boot({
    snapshotRows: snapshotRows(),
    metaRows: metaRows('2026-11-29T05:00:00.000Z'),
    properties: {},
  });
  assert.deepEqual(requestCard(noSecret.context, CODE), { ok: false, error: 'unavailable' });
});

test('ping работает, неизвестное действие отклоняется', () => {
  const booted = boot({
    snapshotRows: snapshotRows(),
    metaRows: metaRows('2026-11-29T05:00:00.000Z'),
    properties: { HASH_SECRET: SECRET },
  });

  const ping = JSON.parse(booted.context.doGet({ parameter: { action: 'ping' } }).text);
  assert.equal(ping.ok, true);
  assert.equal(ping.published_at, '2026-11-29T05:00:00.000Z');

  const other = JSON.parse(booted.context.doGet({ parameter: { action: 'employees' } }).text);
  assert.deepEqual(other, { ok: false, error: 'not_found' });
});

test('неудачи считаются в кэше и сбрасываются одной строкой журнала', () => {
  const booted = boot({
    snapshotRows: snapshotRows(),
    metaRows: metaRows('2026-11-29T05:00:00.000Z'),
    properties: { HASH_SECRET: SECRET },
  });

  requestCard(booted.context, 'HJKMN-PQRST');
  requestCard(booted.context, 'BCDEG-34567');

  assert.equal(booted.cache.get('card_miss_count'), '2');

  booted.context.flushCardMisses();

  const journalRows = booted.journal.rows;
  const last = journalRows[journalRows.length - 1];
  assert.equal(last[1], 'card');
  assert.match(String(last[2]), /не найден: 2 за период/);
  assert.equal(booted.cache.get('card_miss_count'), undefined);

  // повторный сброс ничего не добавляет
  const rowsBefore = booted.journal.rows.length;
  booted.context.flushCardMisses();
  assert.equal(booted.journal.rows.length, rowsBefore);
});
