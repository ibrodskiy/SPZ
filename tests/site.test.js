'use strict';

/**
 * Статические проверки сайта: PWA-манифест, service worker, отсутствие
 * внешних ресурсов и innerHTML, защита от XSS на подставном DOM.
 */

const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const test = require('node:test');
const assert = require('node:assert/strict');

const DOCS = path.join(__dirname, '..', 'docs');
const JS_DIR = path.join(DOCS, 'js');

function read(relative) {
  return fs.readFileSync(path.join(DOCS, relative), 'utf8');
}

function readBytes(relative) {
  return fs.readFileSync(path.join(DOCS, relative));
}

function listFiles(dir) {
  const result = [];
  for (const entry of fs.readdirSync(dir, { withFileTypes: true })) {
    const full = path.join(dir, entry.name);
    if (entry.isDirectory()) {
      result.push(...listFiles(full));
    } else {
      result.push(full);
    }
  }
  return result;
}

function pngSize(bytes) {
  assert.equal(bytes.readUInt32BE(0), 0x89504e47, 'не PNG');
  return { width: bytes.readUInt32BE(16), height: bytes.readUInt32BE(20) };
}

test('все скрипты сайта синтаксически корректны', () => {
  for (const file of [...listFiles(JS_DIR), path.join(DOCS, 'sw.js'), path.join(DOCS, 'config.js')]) {
    assert.doesNotThrow(
      () => new vm.Script(fs.readFileSync(file, 'utf8'), { filename: file }),
      path.basename(file),
    );
  }
});

// ---------------------------------------------------------------- манифест

test('манифест PWA описывает приложение и относительные пути', () => {
  const manifest = JSON.parse(read('manifest.webmanifest'));

  assert.equal(manifest.name, 'Проверка знаний');
  assert.equal(manifest.lang, 'ru');
  assert.equal(manifest.display, 'standalone');
  assert.equal(manifest.start_url, './');
  assert.equal(manifest.scope, './');

  const sizes = manifest.icons.map((icon) => icon.sizes).sort();
  assert.deepEqual(sizes, ['192x192', '512x512']);
});

test('иконки существуют и нужного размера', () => {
  const expected = {
    'icons/icon-192.png': 192,
    'icons/icon-512.png': 512,
    'icons/apple-touch-icon.png': 180,
  };

  for (const [file, size] of Object.entries(expected)) {
    const bytes = readBytes(file);
    const dimensions = pngSize(bytes);
    assert.equal(dimensions.width, size, file);
    assert.equal(dimensions.height, size, file);
  }
});

// ---------------------------------------------------------------- страница

test('index.html закрыт от индексации и не ссылается наружу', () => {
  const html = read('index.html');

  assert.match(html, /<meta name="robots" content="noindex, nofollow">/);
  assert.match(html, /<meta name="referrer" content="no-referrer">/);
  assert.match(html, /<html lang="ru">/);
  assert.match(html, /<link rel="manifest" href="manifest\.webmanifest">/);
  assert.match(html, /<link rel="stylesheet" href="css\/style\.css">/);
  assert.match(html, /<link rel="apple-touch-icon" href="icons\/apple-touch-icon\.png">/);

  assert.doesNotMatch(html, /<(script|link)[^>]+(src|href)="https?:\/\//);
  assert.doesNotMatch(html, /<script(?![^>]*\bsrc=)[^>]*>/, 'встроенных скриптов быть не должно');

  const scripts = [...html.matchAll(/<script src="([^"]+)"/g)].map((match) => match[1]);
  assert.deepEqual(scripts, ['config.js', 'js/format.js', 'js/status.js', 'js/app.js']);
});

/**
 * Адрес веб-приложения Apps Script: плейсхолдер при настройке или настоящий
 * идентификатор развёртывания (буквы, цифры, дефис, подчёркивание).
 */
const API_URL_PATTERN = /^https:\/\/script\.google\.com\/macros\/s\/(?:ВАШ_АДРЕС|[A-Za-z0-9_-]+)\/exec$/;

function countExternalUrls(text) {
  return (text.match(/https?:\/\//g) || []).length;
}

/** Значение CONFIG.API_URL из текста config.js. */
function readApiUrl(configText) {
  const match = /API_URL\s*:\s*'([^']*)'/.exec(configText);
  return match ? match[1] : '';
}

/**
 * Проверяет config.js: ровно один внешний адрес, и это значение API_URL
 * правильного вида. Возвращает список проблем (пусто — всё хорошо).
 */
function configProblems(configText) {
  const problems = [];
  const occurrences = countExternalUrls(configText);
  const apiUrl = readApiUrl(configText);

  if (occurrences !== 1) {
    problems.push(`внешних адресов в config.js: ${occurrences}, ожидается ровно 1`);
  }
  if (!apiUrl) {
    problems.push('не найдено значение CONFIG.API_URL');
  }
  if (apiUrl && !API_URL_PATTERN.test(apiUrl)) {
    problems.push(`CONFIG.API_URL не похож на адрес Apps Script: ${apiUrl}`);
  }

  // Единственный внешний адрес обязан быть значением API_URL, а не чем-то ещё.
  const found = configText.match(/https?:\/\/[^\s'"]+/g) || [];
  if (found.length === 1 && apiUrl && found[0] !== apiUrl) {
    problems.push(`внешний адрес стоит не в CONFIG.API_URL: ${found[0]}`);
  }

  return problems;
}

test('внешний адрес только один — CONFIG.API_URL в config.js', () => {
  const files = listFiles(DOCS).filter((file) => /\.(html|css|js|webmanifest)$/.test(file));

  for (const file of files) {
    const relative = path.relative(DOCS, file).split(path.sep).join('/');
    const text = fs.readFileSync(file, 'utf8');

    if (relative === 'config.js') {
      assert.deepEqual(configProblems(text), []);
      continue;
    }

    assert.equal(countExternalUrls(text), 0, `внешний адрес в ${relative}`);
  }
});

test('проверка конфига ловит посторонние адреса', () => {
  const placeholder = "var CONFIG = { API_URL: 'https://script.google.com/macros/s/ВАШ_АДРЕС/exec' };";
  const real = "var CONFIG = { API_URL: 'https://script.google.com/macros/s/AKfycbwKsyi4a8wzI7DllAtUjbr3L7NNNdyCzalxwZ3TmD9xUcatAbOnrN-n5IQVogxLDefZ/exec' };";

  assert.deepEqual(configProblems(placeholder), []);
  assert.deepEqual(configProblems(real), []);

  const badConfigs = [
    real + "\n// https://cdn.example.com/app.js",
    "var CONFIG = { API_URL: 'https://example.com/exec' };",
    "var CONFIG = { API_URL: 'https://script.google.com/macros/s/ABC' };",
    "var CONFIG = { API_URL: 'http://script.google.com/macros/s/ABC/exec' };",
    "var CONFIG = { API_URL: 'https://script.google.com/macros/s/ABC/exec' };\nvar FONT = 'https://fonts.googleapis.com/css2';",
    "var CONFIG = { API_URL: '' };",
    'var CONFIG = {};',
  ];

  for (const text of badConfigs) {
    assert.notDeepEqual(configProblems(text), [], `должен считаться плохим: ${text}`);
  }
});

test('service worker кэширует оболочку и не трогает API', () => {
  const sw = read('sw.js');

  assert.match(sw, /var CACHE_NAME = 'spz-shell-v\d+';/);
  for (const file of ['index.html', 'css/style.css', 'js/app.js', 'manifest.webmanifest', 'icons/icon-192.png']) {
    assert.ok(sw.includes(`'./${file}'`), `в оболочке нет ${file}`);
  }

  assert.match(sw, /url\.origin !== self\.location\.origin/, 'запросы к API должны обходить кэш');
  assert.match(sw, /caches\.delete\(key\)/, 'старые кэши должны удаляться');
  assert.doesNotMatch(sw, /script\.google\.com/, 'адрес API в service worker не нужен');
});

// ---------------------------------------------------------------- XSS и DOM

function makeElement(tagName) {
  return {
    tagName: String(tagName).toUpperCase(),
    className: '',
    textContent: '',
    id: '',
    hidden: false,
    attributes: {},
    children: [],
    appendChild(child) {
      this.children.push(child);
      child.parentNode = this;
      return child;
    },
    removeChild(child) {
      const index = this.children.indexOf(child);
      if (index >= 0) {
        this.children.splice(index, 1);
      }
      return child;
    },
    setAttribute(name, value) {
      this.attributes[name] = String(value);
    },
    getAttribute(name) {
      return Object.prototype.hasOwnProperty.call(this.attributes, name) ? this.attributes[name] : null;
    },
    addEventListener() {},
    get firstChild() {
      return this.children.length ? this.children[0] : null;
    },
  };
}

function loadApp() {
  const fakeDocument = {
    readyState: 'loading',
    addEventListener() {},
    getElementById() {
      return null;
    },
    createElement(tagName) {
      return makeElement(tagName);
    },
  };

  const storage = new Map();

  const context = {
    document: fakeDocument,
    localStorage: {
      getItem: (key) => (storage.has(key) ? storage.get(key) : null),
      setItem: (key, value) => storage.set(key, String(value)),
      removeItem: (key) => storage.delete(key),
    },
    navigator: {},
    location: { hash: '', pathname: '/', search: '' },
    history: { replaceState() {} },
    addEventListener() {},
    setTimeout: () => 0,
    clearTimeout() {},
    AbortController: undefined,
    fetch: undefined,
  };

  vm.createContext(context);
  for (const file of ['config.js', 'js/format.js', 'js/status.js', 'js/app.js']) {
    vm.runInContext(read(file), context, { filename: file });
  }

  return context;
}

function collect(node, result) {
  result.push(node);
  for (const child of node.children || []) {
    collect(child, result);
  }
  return result;
}

test('опасная строка в названии документа остаётся текстом, а не HTML', () => {
  const context = loadApp();
  const app = context.AppDom;

  assert.ok(app && typeof app.createItem === 'function');

  const dangerousName = '<img src=x onerror="alert(1)">';
  const item = {
    name: dangerousName,
    number: 'П-01',
    acknowledged: false,
    ack_date: null,
    due_date: '2026-12-31',
  };
  const entry = {
    item: item,
    status: context.SPZStatus.documentStatus(item, context.SPZFormat.localTodayParts()),
  };

  const element = app.createItem(context.document, entry, 'document');
  const nodes = collect(element, []);

  const images = nodes.filter((node) => node.tagName === 'IMG');
  assert.equal(images.length, 0, 'из текста не должен появиться тег img');

  const texts = nodes.map((node) => node.textContent);
  assert.ok(texts.includes(dangerousName), 'опасная строка должна остаться текстом');

  const parsedNames = nodes.filter((node) => node.className === 'item__name');
  assert.equal(parsedNames.length, 1);
  assert.equal(parsedNames[0].textContent, dangerousName);
});

test('статус выводится текстом и значком, а не только цветом', () => {
  const context = loadApp();
  const chip = context.AppDom.createChip(context.document, {
    tone: 'danger',
    icon: '!',
    label: 'Просрочено',
  });

  const nodes = collect(chip, []);
  const texts = nodes.map((node) => node.textContent).filter(Boolean);

  assert.ok(texts.includes('Просрочено'), 'нет текста статуса');
  assert.ok(texts.includes('!'), 'нет значка статуса');
  assert.equal(chip.className, 'chip chip--danger');
});

// ---------------------------------------------------------------- код без innerHTML

test('в docs/js нет innerHTML и других способов вставки HTML', () => {
  const forbidden = [
    /\.innerHTML\b/,
    /\.outerHTML\b/,
    /insertAdjacentHTML/,
    /document\.write\b/,
    /\beval\s*\(/,
    /new\s+Function\s*\(/,
  ];

  for (const file of listFiles(JS_DIR)) {
    const text = fs.readFileSync(file, 'utf8');
    for (const pattern of forbidden) {
      assert.doesNotMatch(text, pattern, `${path.basename(file)}: ${pattern}`);
    }
  }
});

// ---------------------------------------------------------------- инициализация

const CARD_FIXTURE = {
  ok: true,
  employee: {
    name: 'Петров Пётр Петрович',
    position: 'Машинист',
    trainings: [
      { name: 'Охрана труда', perpetual: false, passed: false, last_date: '2025-03-14', valid_until: '2026-03-14', threshold_days: 30, needs_clarification: false, scheduled_date: null, scheduled_place: '' },
      { name: 'Пожарная безопасность', perpetual: true, passed: true, last_date: null, valid_until: null, threshold_days: 365, needs_clarification: false, scheduled_date: null, scheduled_place: '' },
    ],
    documents: [
      { name: 'Политика', number: 'П-01', acknowledged: true, ack_date: '2026-02-10', due_date: null },
    ],
  },
  settings: {
    default_threshold: 30,
    stale_days: 7,
    responsible: { name: 'Орлова Ирина Викторовна', email: 'responsible@example.com', phone: '+7 000 000-00-00' },
    site_url: 'https://example.com/',
  },
  published_at: '2026-11-29T05:00:00.000Z',
  generated_at: '2026-11-29T04:00:00.000Z',
  server_time: '2026-11-29T05:00:01.000Z',
};

const ELEMENT_IDS = [
  'screen-code', 'screen-loading', 'screen-message', 'screen-card',
  'code-form', 'code-input', 'code-error',
  'change-code', 'refresh-card', 'message-retry', 'message-enter-code',
  'message-title', 'message-text',
  'employee-name', 'employee-position', 'data-freshness', 'stale-banner',
  'offline-banner', 'sections', 'contacts',
  'responsible-name', 'responsible-phone', 'responsible-email',
];

function loadAppWithDom(options) {
  const elements = new Map();
  for (const id of ELEMENT_IDS) {
    const element = makeElement('div');
    element.id = id;
    element.focus = function () {};
    elements.set(id, element);
  }

  const handlers = new Map();
  const fetchCalls = [];
  const historyCalls = [];
  const storage = new Map();

  const fakeDocument = {
    readyState: 'loading',
    visibilityState: 'visible',
    addEventListener(type, handler) {
      handlers.set(type, handler);
    },
    getElementById(id) {
      return elements.get(id) || null;
    },
    createElement(tagName) {
      return makeElement(tagName);
    },
  };

  const context = {
    document: fakeDocument,
    localStorage: {
      getItem: (key) => (storage.has(key) ? storage.get(key) : null),
      setItem: (key, value) => storage.set(key, String(value)),
      removeItem: (key) => storage.delete(key),
    },
    navigator: {},
    location: { hash: options.hash || '', pathname: '/SPZ/', search: '' },
    history: {
      replaceState(state, title, url) {
        historyCalls.push(url);
      },
    },
    addEventListener() {},
    setTimeout: () => 0,
    clearTimeout() {},
    AbortController: undefined,
    fetch(url) {
      fetchCalls.push(String(url));
      return Promise.resolve({
        status: 200,
        text: () => Promise.resolve(JSON.stringify(CARD_FIXTURE)),
      });
    },
  };

  vm.createContext(context);
  for (const file of ['config.js', 'js/format.js', 'js/status.js', 'js/app.js']) {
    vm.runInContext(read(file), context, { filename: file });
  }

  return { context, elements, handlers, fetchCalls, historyCalls, storage };
}

test('код из ссылки уходит в API, адресная строка очищается, карточка показывается', async () => {
  const booted = loadAppWithDom({ hash: '#AAAAA-22222' });

  assert.equal(typeof booted.handlers.get('DOMContentLoaded'), 'function');
  booted.handlers.get('DOMContentLoaded')();

  await new Promise((resolve) => setImmediate(resolve));

  assert.equal(booted.fetchCalls.length, 1);
  assert.match(booted.fetchCalls[0], /\?action=card&code=AAAAA-22222$/);
  assert.deepEqual(booted.historyCalls, ['/SPZ/']);
  assert.equal(booted.storage.get('spz.code'), 'AAAAA-22222');
  assert.equal(booted.storage.has('spz.card'), true);

  assert.equal(booted.elements.get('employee-name').textContent, 'Петров Пётр Петрович');
  assert.equal(booted.elements.get('screen-card').hidden, false);
  assert.equal(booted.elements.get('screen-code').hidden, true);

  // В самой карточке кода доступа нет: он хранится отдельной записью.
  const saved = JSON.parse(booted.storage.get('spz.card'));
  assert.equal(JSON.stringify(saved.card).includes('22222'), false);
  assert.equal(saved.code, 'AAAAA-22222');
});

test('невалидный код из ссылки не уходит на сервер', async () => {
  const booted = loadAppWithDom({ hash: '#ABC' });
  booted.handlers.get('DOMContentLoaded')();

  await new Promise((resolve) => setImmediate(resolve));

  assert.equal(booted.fetchCalls.length, 0);
  assert.equal(booted.elements.get('screen-code').hidden, false);
  assert.equal(booted.storage.has('spz.code'), false);
});
