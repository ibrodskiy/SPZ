/**
 * Выдача карточки сотрудника: чистые функции без сервисов Google.
 *
 * Здесь только отбор строки по хешу кода и сборка ответа из JSON.
 * Ни SpreadsheetApp, ни PropertiesService не используются, поэтому файл
 * можно загрузить в Node и протестировать без Apps Script.
 *
 * Ответ карточки намеренно узкий: имя, должность, обучения и документы.
 * Ни кода, ни email, ни внутреннего номера сотрудника в ответе нет.
 */

/** Поля карточки сотрудника, которые можно отдавать на сайт. */
var CARD_EMPLOYEE_FIELDS = ['name', 'position', 'trainings', 'documents'];

/**
 * Сравнение строк без раннего выхода: время работы зависит только от длин,
 * а не от того, где строки различаются.
 */
function constantTimeEquals(a, b) {
  if (typeof a !== 'string' || typeof b !== 'string') {
    return false;
  }

  var lengthA = a.length;
  var lengthB = b.length;
  var length = Math.max(lengthA, lengthB);
  var difference = lengthA ^ lengthB;

  for (var i = 0; i < length; i++) {
    var charA = i < lengthA ? a.charCodeAt(i) : 0;
    var charB = i < lengthB ? b.charCodeAt(i) : 0;
    difference |= charA ^ charB;
  }

  return difference === 0;
}

/**
 * Ищет хеш в списке хешей снимка.
 *
 * hashes — массив строк (по строке на сотрудника, сверху вниз);
 * targetHash — хеш кода из запроса.
 * Возвращает индекс найденной строки (0..n-1) или -1.
 *
 * Сравниваются все строки, даже после находки: так время ответа не зависит
 * от позиции сотрудника в таблице.
 */
function findEntryIndex(hashes, targetHash) {
  if (!Array.isArray(hashes)) {
    return -1;
  }
  if (typeof targetHash !== 'string' || targetHash.length === 0) {
    return -1;
  }

  var found = -1;

  for (var i = 0; i < hashes.length; i++) {
    var value = hashes[i];
    if (typeof value !== 'string') {
      continue;
    }
    if (constantTimeEquals(value, targetHash) && found === -1) {
      found = i;
    }
  }

  return found;
}

/** Разбирает JSON в обычный объект. Для массивов, чисел и мусора возвращает null. */
function parseJsonObject(json) {
  if (typeof json !== 'string' || json === '') {
    return null;
  }

  try {
    var value = JSON.parse(json);
    if (!value || typeof value !== 'object' || Array.isArray(value)) {
      return null;
    }
    return value;
  } catch (err) {
    return null;
  }
}

function isCardPlainObject(value) {
  return typeof value === 'object' && value !== null && !Array.isArray(value);
}

function numberOrNull(value) {
  if (typeof value === 'number' && isFinite(value)) {
    return value;
  }
  return null;
}

function stringOrEmpty(value) {
  if (typeof value === 'string') {
    return value;
  }
  return '';
}

function stringOrNull(value) {
  if (typeof value === 'string' && value !== '') {
    return value;
  }
  return null;
}

/**
 * Собирает ответ карточки.
 *
 * employeeJson — JSON сотрудника из листа «Снимок» (может содержать лишние поля);
 * settingsJson — JSON настроек из листа «Мета» (или пустая строка);
 * meta — {published_at, generated_at, server_time}.
 *
 * Возвращает объект ответа. Если JSON сотрудника испорчен — {ok:false, error:'unavailable'}.
 * Поля вне списка CARD_EMPLOYEE_FIELDS в ответ не попадают, поэтому код доступа,
 * email и внутренний номер не могут утечь даже из старой строки таблицы.
 */
function buildCardPayload(employeeJson, settingsJson, meta) {
  var employee = parseJsonObject(employeeJson);
  if (!employee) {
    return { ok: false, error: 'unavailable' };
  }

  var settings = parseJsonObject(settingsJson);
  var responsible = settings && isCardPlainObject(settings.responsible) ? settings.responsible : {};

  var cardEmployee = {};
  for (var i = 0; i < CARD_EMPLOYEE_FIELDS.length; i++) {
    var field = CARD_EMPLOYEE_FIELDS[i];
    if (Object.prototype.hasOwnProperty.call(employee, field)) {
      cardEmployee[field] = employee[field];
    }
  }

  if (!Array.isArray(cardEmployee.trainings)) {
    cardEmployee.trainings = [];
  }
  if (!Array.isArray(cardEmployee.documents)) {
    cardEmployee.documents = [];
  }

  var cardSettings = {
    default_threshold: settings ? numberOrNull(settings.default_threshold) : null,
    stale_days: settings ? numberOrNull(settings.stale_days) : null,
    responsible: {
      name: stringOrEmpty(responsible.name),
      email: stringOrEmpty(responsible.email),
      phone: stringOrEmpty(responsible.phone)
    },
    site_url: settings ? stringOrEmpty(settings.site_url) : ''
  };

  var metaObject = isCardPlainObject(meta) ? meta : {};

  return {
    ok: true,
    employee: cardEmployee,
    settings: cardSettings,
    published_at: stringOrNull(metaObject.published_at),
    generated_at: stringOrNull(metaObject.generated_at),
    server_time: stringOrNull(metaObject.server_time)
  };
}
