/**
 * Даты и склонения для сайта.
 *
 * Все функции чистые: даты считаются по календарным дням без часов,
 * чтобы не зависеть от часового пояса и перехода на летнее время.
 */
(function (global) {
  'use strict';

  var MS_PER_DAY = 24 * 60 * 60 * 1000;

  function pad2(value) {
    return value < 10 ? '0' + value : String(value);
  }

  /**
   * Разбирает дату вида «ГГГГ-ММ-ДД» (лишнее время отбрасывается).
   * Возвращает { year, month, day } или null.
   */
  function toDateParts(value) {
    if (typeof value !== 'string') {
      return null;
    }

    var match = /^(\d{4})-(\d{2})-(\d{2})/.exec(value);
    if (!match) {
      return null;
    }

    var year = Number(match[1]);
    var month = Number(match[2]);
    var day = Number(match[3]);

    if (month < 1 || month > 12 || day < 1 || day > 31) {
      return null;
    }

    return { year: year, month: month, day: day };
  }

  /** Календарные сутки даты в UTC — только для арифметики, не для показа. */
  function toDayNumber(parts) {
    return Math.floor(Date.UTC(parts.year, parts.month - 1, parts.day) / MS_PER_DAY);
  }

  /** Сегодняшняя дата по часам устройства: { year, month, day }. */
  function localTodayParts(date) {
    var now = date || new Date();
    return {
      year: now.getFullYear(),
      month: now.getMonth() + 1,
      day: now.getDate()
    };
  }

  /** Дата «ДД.ММ.ГГГГ» из «ГГГГ-ММ-ДД». Пустая строка, если даты нет. */
  function formatDate(value) {
    var parts = toDateParts(value);
    if (!parts) {
      return '';
    }
    return pad2(parts.day) + '.' + pad2(parts.month) + '.' + parts.year;
  }

  /** Дата и время устройства из ISO-строки: «ДД.ММ.ГГГГ ЧЧ:ММ» в локальном времени. */
  function formatDateTime(isoString) {
    if (!isoString) {
      return '';
    }

    var date = new Date(isoString);
    if (isNaN(date.getTime())) {
      return '';
    }

    return pad2(date.getDate()) + '.' + pad2(date.getMonth() + 1) + '.' + date.getFullYear() +
      ' ' + pad2(date.getHours()) + ':' + pad2(date.getMinutes());
  }

  /** Склонение: 1 день, 2 дня, 5 дней. */
  function pluralize(count, one, few, many) {
    var absolute = Math.abs(count) % 100;
    var lastDigit = absolute % 10;

    if (absolute > 10 && absolute < 20) {
      return many;
    }
    if (lastDigit === 1) {
      return one;
    }
    if (lastDigit >= 2 && lastDigit <= 4) {
      return few;
    }
    return many;
  }

  function daysWord(count) {
    return pluralize(count, 'день', 'дня', 'дней');
  }

  /** «5 дней», «1 день», «2 дня». */
  function daysPhrase(count) {
    return String(count) + ' ' + daysWord(count);
  }

  /** Сколько календарных дней от сегодня до даты. null, если дата не разобрана. */
  function daysUntil(value, todayParts) {
    var target = toDateParts(value);
    if (!target) {
      return null;
    }

    var today = todayParts || localTodayParts();
    return Math.round(toDayNumber(target) - toDayNumber(today));
  }

  global.SPZFormat = {
    pad2: pad2,
    toDateParts: toDateParts,
    localTodayParts: localTodayParts,
    formatDate: formatDate,
    formatDateTime: formatDateTime,
    pluralize: pluralize,
    daysWord: daysWord,
    daysPhrase: daysPhrase,
    daysUntil: daysUntil
  };
})(typeof window !== 'undefined' ? window : globalThis);
