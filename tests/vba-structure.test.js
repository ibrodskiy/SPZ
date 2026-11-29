'use strict';

/**
 * Независимая проверка структуры собранного модуля VBA (vba/SnapshotExport.bas).
 *
 * Именно на таких ошибках Excel падает с «User-defined type not defined»
 * или «Compile error»:
 *   - Type/Enum стоят после процедур (обязаны быть в разделе объявлений);
 *   - в «As ...» встречается неизвестный тип;
 *   - две процедуры с одинаковым именем;
 *   - функция не присваивает результат.
 *
 * Тест намеренно не повторяет Python-линтер буквально: он читает тот же
 * файл своим разбором, чтобы поймать расхождения.
 */

const fs = require('node:fs');
const path = require('node:path');
const test = require('node:test');
const assert = require('node:assert/strict');

const MODULE_PATH = path.join(__dirname, '..', 'vba', 'SnapshotExport.bas');

const BUILTIN_TYPES = new Set([
  'any', 'application', 'boolean', 'byte', 'chart', 'collection', 'currency',
  'date', 'decimal', 'dictionary', 'double', 'font', 'integer', 'long',
  'object', 'range', 'shape', 'single', 'string', 'variant', 'vbmsgboxresult',
  'workbook', 'worksheet', 'worksheetfunction',
]);

const PROCEDURE_START = /^\s*(?:(Public|Private)\s+)?(Sub|Function)\s+(\w+)\s*\(/i;
const PROCEDURE_END = /^\s*End\s+(Sub|Function)\s*$/i;
const TYPE_START = /^\s*(?:(?:Public|Private)\s+)?(Type|Enum)\s+(\w+)/i;
const TYPE_END = /^\s*End\s+(Type|Enum)\s*$/i;

function readLines() {
  return fs.readFileSync(MODULE_PATH, 'utf8').split('\r\n');
}

/** Убирает комментарий (кавычки учитываются). */
function stripComment(line) {
  let inString = false;
  for (let index = 0; index < line.length; index += 1) {
    const char = line[index];
    if (inString) {
      if (char === '"') {
        if (line[index + 1] === '"') {
          index += 1;
          continue;
        }
        inString = false;
      }
    } else if (char === '"') {
      inString = true;
    } else if (char === "'") {
      return line.slice(0, index);
    }
  }
  return line;
}

/** Заменяет содержимое строк пробелами, чтобы «As» внутри текста не мешал. */
function maskStrings(line) {
  let result = '';
  let inString = false;
  for (let index = 0; index < line.length; index += 1) {
    const char = line[index];
    if (inString) {
      if (char === '"') {
        if (line[index + 1] === '"') {
          result += '  ';
          index += 1;
          continue;
        }
        inString = false;
        result += '"';
        continue;
      }
      result += ' ';
    } else if (char === '"') {
      inString = true;
      result += '"';
    } else {
      result += char;
    }
  }
  return result;
}

function maskedLines() {
  return readLines().map((line) => (line.trim().startsWith("'") ? '' : maskStrings(stripComment(line))));
}

function findFirstProcedure(lines) {
  return lines.findIndex((line) => PROCEDURE_START.test(line));
}

function procedureBlocks(lines) {
  const blocks = [];
  let index = 0;
  while (index < lines.length) {
    const match = PROCEDURE_START.exec(lines[index]);
    if (!match) {
      index += 1;
      continue;
    }
    let end = index;
    while (end < lines.length && !PROCEDURE_END.test(lines[end])) {
      end += 1;
    }
    blocks.push({ name: match[3], kind: match[2].toLowerCase(), start: index, end });
    index = end + 1;
  }
  return blocks;
}

test('Option Explicit стоит до первой процедуры', () => {
  const lines = maskedLines();
  const firstProcedure = findFirstProcedure(lines);
  const optionIndex = lines.findIndex((line) => line.trim().toLowerCase() === 'option explicit');
  assert.notEqual(firstProcedure, -1, 'в модуле нет процедур');
  assert.notEqual(optionIndex, -1, 'нет Option Explicit');
  assert.ok(optionIndex < firstProcedure, 'Option Explicit должен быть до первой процедуры');
});

test('все Type и Enum объявлены до первой процедуры', () => {
  const lines = maskedLines();
  const firstProcedure = findFirstProcedure(lines);
  const declarations = [];

  lines.forEach((line, index) => {
    const start = TYPE_START.exec(line);
    if (start) {
      declarations.push({ kind: start[1], name: start[2], index, end: null });
    }
    const end = TYPE_END.exec(line);
    if (end && declarations.length) {
      declarations[declarations.length - 1].end = index;
    }
  });

  assert.ok(declarations.length > 0, 'в модуле должен быть хотя бы один Type (SettingsData)');
  for (const declaration of declarations) {
    assert.ok(
      declaration.index < firstProcedure,
      `${declaration.kind} ${declaration.name} объявлен после первой процедуры (строка ${declaration.index + 1})`,
    );
    assert.notEqual(declaration.end, null, `у ${declaration.kind} ${declaration.name} нет End`);
    assert.ok(
      declaration.end < firstProcedure,
      `${declaration.kind} ${declaration.name} заканчивается после первой процедуры`,
    );
  }

  const names = declarations.map((declaration) => declaration.name.toLowerCase());
  assert.ok(names.includes('settingsdata'), 'тип SettingsData должен быть объявлен');
  assert.equal(new Set(names).size, names.length, 'имена типов не должны повторяться');
});

test('все типы в «As» известны: объявлены в модуле или встроены', () => {
  const lines = maskedLines();
  const declared = new Set();
  for (const line of lines) {
    const match = TYPE_START.exec(line);
    if (match) {
      declared.add(match[2].toLowerCase());
    }
  }

  const unknown = [];
  lines.forEach((line, index) => {
    const pattern = /\bAs\s+(?:New\s+)?([A-Za-z][\w.]*)/gi;
    let match;
    while ((match = pattern.exec(line)) !== null) {
      const typeName = match[1].toLowerCase();
      if (!BUILTIN_TYPES.has(typeName) && !declared.has(typeName)) {
        unknown.push(`${typeName} (строка ${index + 1})`);
      }
    }
  });

  assert.deepEqual(unknown, [], `неизвестные типы: ${unknown.join(', ')}`);
});

test('имена процедур не повторяются', () => {
  const blocks = procedureBlocks(maskedLines());
  const seen = new Map();
  for (const block of blocks) {
    const key = block.name.toLowerCase();
    assert.ok(!seen.has(key), `процедура ${block.name} объявлена дважды (строки ${seen.get(key) + 1} и ${block.start + 1})`);
    seen.set(key, block.start);
  }
});

test('каждая функция присваивает возвращаемое значение', () => {
  const lines = maskedLines();
  const blocks = procedureBlocks(lines);
  const problems = [];

  for (const block of blocks) {
    if (block.kind !== 'function') {
      continue;
    }
    const pattern = new RegExp(`^\\s*(?:Set\\s+)?${block.name}\\s*=`, 'i');
    const assigns = lines.slice(block.start + 1, block.end).some((line) => pattern.test(line));
    if (!assigns) {
      problems.push(`${block.name} (строка ${block.start + 1})`);
    }
  }

  assert.deepEqual(problems, [], `функции без присваивания результата: ${problems.join(', ')}`);
});

test('блоки открыты и закрыты парно', () => {
  const lines = maskedLines();
  const count = (pattern) => lines.filter((line) => pattern.test(line)).length;

  const pairs = [
    ['If / End If', /^\s*If\b.*\bThen\s*$/i, /^\s*End If\s*$/i],
    ['For / Next', /^\s*For\b/i, /^\s*Next\b/i],
    ['Do / Loop', /^\s*Do\b/i, /^\s*Loop\b/i],
    ['With / End With', /^\s*With\b/i, /^\s*End With\s*$/i],
    ['Select Case / End Select', /^\s*Select Case\b/i, /^\s*End Select\s*$/i],
    ['Type / End Type', /^\s*(?:(?:Public|Private)\s+)?Type\s+\w+/i, /^\s*End Type\s*$/i],
    ['Enum / End Enum', /^\s*(?:(?:Public|Private)\s+)?Enum\s+\w+/i, /^\s*End Enum\s*$/i],
  ];

  for (const [label, openPattern, closePattern] of pairs) {
    const open = count(openPattern);
    const close = count(closePattern);
    assert.equal(open, close, `${label}: открытий ${open}, закрытий ${close}`);
  }
});
