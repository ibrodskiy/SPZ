'use strict';

/**
 * Проверяет собранный модуль VBA (vba/SnapshotExport.bas):
 *
 *   - файл состоит только из ASCII (редактор VBA не умеет Unicode);
 *   - переводы строк — CRLF, как в редакторе VBA;
 *   - каждая русская строка из исходника закодирована в R("...") как
 *     16-ричные коды UTF-16 и декодируется обратно тем же способом, что
 *     и функция R в VBA;
 *   - количество процедур и закрывающих End совпадает с исходником.
 *
 * Исходник — vba/src/SnapshotExport.src.bas, сборка — python tools/build_vba.py.
 */

const fs = require('node:fs');
const path = require('node:path');
const test = require('node:test');
const assert = require('node:assert/strict');

const PROJECT_ROOT = path.join(__dirname, '..');
const SOURCE_PATH = path.join(PROJECT_ROOT, 'vba', 'src', 'SnapshotExport.src.bas');
const MODULE_PATH = path.join(PROJECT_ROOT, 'vba', 'SnapshotExport.bas');

const CALL = /R\("([^"]*)"\)/g;
const PROCEDURE_START = /^\s*(?:Public |Private )?(?:Sub|Function)\s+\w+/gm;
const PROCEDURE_END = /^\s*End (?:Sub|Function)\s*$/gm;

function readText(filePath) {
  return fs.readFileSync(filePath, 'utf8');
}

/** Строки из вызовов R("...") только в строках кода, без комментариев. */
function collectSourceStrings(sourceText) {
  const strings = [];
  for (const line of sourceText.split(/\r?\n/)) {
    if (line.trim().startsWith("'")) {
      continue;
    }
    for (const match of line.matchAll(CALL)) {
      strings.push(match[1]);
    }
  }
  return strings;
}

/** Аргументы R("...") собранного модуля — это уже 16-ричные коды. */
function collectModuleCodes(moduleText) {
  return [...moduleText.matchAll(CALL)].map((match) => match[1]);
}

/** Тот же алгоритм, что в VBA-функции R: 4 знака на один символ UTF-16. */
function decodeCodes(hexText) {
  assert.equal(hexText.length % 4, 0, `длина кодов не кратна 4: ${hexText}`);
  let result = '';
  for (let index = 0; index < hexText.length; index += 4) {
    result += String.fromCharCode(parseInt(hexText.slice(index, index + 4), 16));
  }
  return result;
}

function countProcedures(text) {
  return {
    starts: (text.match(PROCEDURE_START) || []).length,
    ends: (text.match(PROCEDURE_END) || []).length,
  };
}

test('собранный модуль состоит только из ASCII и без BOM', () => {
  const bytes = fs.readFileSync(MODULE_PATH);
  const nonAscii = bytes.filter((byte) => byte > 127);
  assert.equal(nonAscii.length, 0, `найдено не-ASCII байтов: ${nonAscii.length}`);
  assert.notDeepEqual([...bytes.subarray(0, 3)], [0xef, 0xbb, 0xbf], 'в файле не должно быть BOM');
});

test('в собранном модуле переводы строк CRLF', () => {
  const text = readText(MODULE_PATH);
  const lineFeeds = (text.match(/\n/g) || []).length;
  const crlf = (text.match(/\r\n/g) || []).length;
  assert.equal(lineFeeds, crlf, 'есть переводы строк не CRLF');
  assert.equal((text.match(/\r(?!\n)/g) || []).length, 0, 'есть одиночные CR');
});

test('модуль начинается с Attribute и Option Explicit', () => {
  const lines = readText(MODULE_PATH).split('\r\n');
  assert.equal(lines[0], 'Attribute VB_Name = "SnapshotExport"');
  assert.equal(lines[1], 'Option Explicit');
});

test('каждая русская строка кодируется и декодируется обратно', () => {
  const sourceStrings = collectSourceStrings(readText(SOURCE_PATH));
  const moduleCodes = collectModuleCodes(readText(MODULE_PATH));

  assert.ok(sourceStrings.length > 0, 'в исходнике не найдено ни одной строки в R(...)');
  assert.equal(moduleCodes.length, sourceStrings.length, 'число строк в сборке не совпало с исходником');

  moduleCodes.forEach((codes, index) => {
    assert.match(codes, /^[0-9A-F]+$/, `строка ${index + 1}: коды должны быть в верхнем регистре HEX`);
    assert.equal(decodeCodes(codes), sourceStrings[index], `строка ${index + 1} декодируется в другой текст`);
  });
});

test('число процедур и End в сборке совпадает с исходником', () => {
  const source = countProcedures(readText(SOURCE_PATH));
  const module = countProcedures(readText(MODULE_PATH));

  assert.ok(source.starts > 0, 'в исходнике не найдено процедур');
  assert.deepEqual(module, source);
  assert.equal(module.starts, module.ends, 'число объявлений и End должно совпадать');
});

test('исходник остаётся русским и не содержит кодов', () => {
  const sourceText = readText(SOURCE_PATH);
  assert.match(sourceText, /[А-Яа-яЁё]/, 'исходник должен быть на русском');
  assert.doesNotMatch(sourceText, /R\("[0-9A-F]{8,}"\)/, 'в исходнике не должно быть готовых кодов');
});

test('в сборке нет русских букв в комментариях', () => {
  const moduleText = readText(MODULE_PATH);
  assert.doesNotMatch(moduleText, /[А-Яа-яЁё]/, 'в ASCII-модуле не должно быть кириллицы');
});
