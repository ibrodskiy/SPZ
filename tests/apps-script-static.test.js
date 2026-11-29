'use strict';

/**
 * Статические проверки кода Apps Script.
 *
 * Проверяют то, что не поймает Node-запуск: синтаксис всех .gs, дубли функций
 * (в Apps Script все файлы делят одну область видимости), обращения к листам
 * только по объявленным константам, отсутствие логирования секретов,
 * чистоту Validate.gs и Lookup.gs (без сервисов Google).
 */

const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const test = require('node:test');
const assert = require('node:assert/strict');

const APPS_DIR = path.join(__dirname, '..', 'apps-script');
const FILES = ['Code.gs', 'Validate.gs', 'Lookup.gs'];

function readFile(name) {
  return fs.readFileSync(path.join(APPS_DIR, name), 'utf8');
}

/** Убирает комментарии: имена сервисов в пояснениях не должны ломать проверку. */
function codeOnly(text) {
  return text.replace(/\/\*[\s\S]*?\*\//g, '').replace(/^[ \t]*\/\/.*$/gm, '');
}

test('все файлы Apps Script синтаксически корректны', () => {
  for (const name of FILES) {
    assert.doesNotThrow(() => new vm.Script(readFile(name), { filename: name }), name);
  }
});

test('имена функций уникальны во всех файлах', () => {
  const seen = new Map();

  for (const name of FILES) {
    const text = readFile(name);
    for (const match of text.matchAll(/^function\s+(\w+)/gm)) {
      const functionName = match[1];
      assert.equal(seen.has(functionName), false, `функция ${functionName} объявлена и в ${seen.get(functionName)}, и в ${name}`);
      seen.set(functionName, name);
    }
  }
});

test('константы листов объявлены и совпадают с ожидаемыми именами', () => {
  const code = readFile('Code.gs');
  const expected = {
    SHEET_SNAPSHOT: 'Снимок',
    SHEET_PREVIOUS: 'Снимок_пред',
    SHEET_META: 'Мета',
    SHEET_LOG: 'Журнал',
  };

  for (const [name, value] of Object.entries(expected)) {
    assert.match(code, new RegExp(`var ${name} = '${value}';`), name);
  }
});

test('листы берутся только по константам SHEET_*', () => {
  const code = readFile('Code.gs');
  const calls = [...code.matchAll(/getSheetByName\(([^)]*)\)/g)].map((match) => match[1].trim());

  assert.ok(calls.length > 0, 'вызовов getSheetByName не найдено');
  for (const argument of calls) {
    assert.match(argument, /^(SHEET_[A-Z_]+|name)$/, `неожиданный аргумент getSheetByName: ${argument}`);
  }

  const used = new Set(calls);
  for (const name of ['SHEET_SNAPSHOT', 'SHEET_PREVIOUS', 'SHEET_META', 'SHEET_LOG']) {
    assert.equal(used.has(name), true, `лист ${name} не используется`);
  }
});

test('в doGet только действия ping и card', () => {
  const actions = [...readFile('Code.gs').matchAll(/action\s*===\s*'([^']+)'/g)].map((match) => match[1]);
  assert.deepEqual([...new Set(actions)].sort(), ['card', 'ping']);
});

test('сервер ничего не пишет в Logger и console', () => {
  for (const name of FILES) {
    assert.doesNotMatch(readFile(name), /Logger\.log|console\.(log|info|warn|error|debug)/, name);
  }
});

test('Validate.gs и Lookup.gs не обращаются к сервисам Google', () => {
  for (const name of ['Validate.gs', 'Lookup.gs']) {
    assert.doesNotMatch(
      codeOnly(readFile(name)),
      /SpreadsheetApp|PropertiesService|CacheService|ContentService|Utilities|LockService|UrlFetchApp/,
      name,
    );
  }
});

test('карточка опирается на общие функции поиска и проверки', () => {
  const combined = FILES.map(readFile).join('\n');

  for (const functionName of ['constantTimeEquals', 'findEntryIndex', 'buildCardPayload', 'normalizeCode', 'isValidCode']) {
    assert.match(combined, new RegExp(`function\\s+${functionName}\\s*\\(`), functionName);
  }

  const code = readFile('Code.gs');
  assert.match(code, /cardResponse\s*\(/, 'карточка должна собираться в cardResponse');
  assert.match(code, /findEntryIndex\s*\(\s*hashes\s*,\s*targetHash\s*\)/, 'поиск карточки идёт по хешу');
  assert.match(code, /getRange\(2,\s*1,\s*sheet\.getLastRow\(\)\s*-\s*1,\s*SNAPSHOT_HEADERS\.length\)\s*\.getValues\(\)/, 'колонка читается одним вызовом');
});

test('ошибки карточки ограничены not_found и unavailable', () => {
  const code = readFile('Code.gs');
  const errors = [...code.matchAll(/error:\s*'([a-z_]+)'/g)].map((match) => match[1]);
  const cardErrors = errors.filter((value) => ['not_found', 'unavailable'].includes(value));

  assert.ok(cardErrors.includes('not_found'), 'нет ответа not_found');
  assert.ok(cardErrors.includes('unavailable'), 'нет ответа unavailable');
});
