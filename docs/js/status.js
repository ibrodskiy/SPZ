/**
 * Статусы обучений и документов.
 *
 * Чистые функции: на вход — запись из карточки и «сегодня», на выход —
 * объект статуса. Ни DOM, ни сети здесь нет, поэтому всё покрывается тестами.
 *
 * Тон и группа:
 *   danger  — требует внимания (просрочено, срочно, не пройдено, не ознакомлен);
 *   warning — скоро срок;
 *   ok      — в порядке;
 *   info    — данные уточняются (не красный).
 */
(function (global) {
  'use strict';

  var format = global.SPZFormat;

  var GROUP_ATTENTION = 'attention';
  var GROUP_SOON = 'soon';
  var GROUP_OK = 'ok';

  var GROUP_ORDER = {};
  GROUP_ORDER[GROUP_ATTENTION] = 0;
  GROUP_ORDER[GROUP_SOON] = 1;
  GROUP_ORDER[GROUP_OK] = 2;

  var GROUP_LABELS = {};
  GROUP_LABELS[GROUP_ATTENTION] = 'Требует внимания';
  GROUP_LABELS[GROUP_SOON] = 'Скоро срок';
  GROUP_LABELS[GROUP_OK] = 'В порядке';

  var CODE_ALPHABET = 'ABCDEFGHJKMNPQRSTUVWXYZ23456789';

  /** Оставляет только буквы и цифры, приводит к верхнему регистру. */
  function cleanCode(value) {
    return String(value === null || value === undefined ? '' : value)
      .toUpperCase()
      .replace(/[^A-Z0-9]/g, '');
  }

  /** Приводит ввод к виду XXXXX-XXXXX: без пробелов, с дефисом после пяти знаков. */
  function normalizeCode(value) {
    var raw = cleanCode(value);

    if (raw.length > 10) {
      raw = raw.slice(0, 10);
    }
    if (raw.length <= 5) {
      return raw;
    }
    return raw.slice(0, 5) + '-' + raw.slice(5);
  }

  /** Код из 10 символов разрешённого набора (без 0, 1, I, L, O). */
  function isValidCode(value) {
    var raw = cleanCode(value);

    if (raw.length !== 10) {
      return false;
    }
    for (var i = 0; i < raw.length; i++) {
      if (CODE_ALPHABET.indexOf(raw.charAt(i)) === -1) {
        return false;
      }
    }
    return true;
  }

  function groupLabel(group) {
    return GROUP_LABELS[group] || '';
  }

  function remainingPhrase(days) {
    if (days === 0) {
      return 'Срок сегодня';
    }
    if (days === 1) {
      return 'остался 1 день';
    }
    return 'осталось ' + format.daysPhrase(days);
  }

  function scheduledText(training) {
    if (!training || !training.scheduled_date) {
      return '';
    }

    var text = 'Запланировано: ' + format.formatDate(training.scheduled_date);
    var place = training.scheduled_place ? String(training.scheduled_place).trim() : '';
    if (place) {
      text += ', ' + place;
    }
    return text + '.';
  }

  function statusOf(code, label, tone, group, icon, daysLeft, detail) {
    return {
      code: code,
      label: label,
      tone: tone,
      group: group,
      icon: icon,
      daysLeft: typeof daysLeft === 'number' ? daysLeft : null,
      detail: detail || ''
    };
  }

  /**
   * Статус обучения.
   *
   * options: { urgentDays: 7, defaultThreshold: 30 }.
   * todayParts — { year, month, day } по часам устройства.
   */
  function trainingStatus(training, todayParts, options) {
    var settings = options || {};
    var urgentDays = typeof settings.urgentDays === 'number' ? settings.urgentDays : 7;
    var defaultThreshold = typeof settings.defaultThreshold === 'number' ? settings.defaultThreshold : 30;
    var threshold = typeof training.threshold_days === 'number' ? training.threshold_days : defaultThreshold;
    var scheduled = scheduledText(training);
    var remaining = training.valid_until ? format.daysUntil(training.valid_until, todayParts) : null;

    if (training.needs_clarification) {
      var clarifyDetail = training.valid_until ? 'Указанный срок: ' + format.formatDate(training.valid_until) + '.' : '';
      return statusOf('clarify', 'Данные уточняются', 'info', GROUP_ATTENTION, 'i', remaining,
        joinDetails(clarifyDetail, scheduled));
    }

    if (training.perpetual) {
      if (training.passed) {
        return statusOf('passed', 'Пройдено', 'ok', GROUP_OK, '✓', null, joinDetails('Бессрочное обучение.', scheduled));
      }
      return statusOf('not_passed', 'Не пройдено', 'danger', GROUP_ATTENTION, '!', null,
        joinDetails('Бессрочное обучение не пройдено.', scheduled));
    }

    if (!training.valid_until && !training.last_date) {
      return statusOf('not_passed', 'Не пройдено', 'danger', GROUP_ATTENTION, '!', null, scheduled);
    }

    if (remaining === null) {
      return statusOf('not_passed', 'Не пройдено', 'danger', GROUP_ATTENTION, '!', null, scheduled);
    }

    if (remaining < 0) {
      return statusOf('overdue', 'Просрочено', 'danger', GROUP_ATTENTION, '!', remaining,
        joinDetails('Срок истёк ' + format.formatDate(training.valid_until) + '.', scheduled));
    }

    if (remaining <= urgentDays) {
      return statusOf('urgent', 'Срочно', 'danger', GROUP_ATTENTION, '!', remaining,
        joinDetails(capitalize(remainingPhrase(remaining)) + '.', scheduled));
    }

    if (remaining <= threshold) {
      return statusOf('soon', 'Скоро срок', 'warning', GROUP_SOON, '!', remaining,
        joinDetails(capitalize(remainingPhrase(remaining)) + ', до ' + format.formatDate(training.valid_until) + '.', scheduled));
    }

    return statusOf('ok', 'В порядке', 'ok', GROUP_OK, '✓', remaining,
      joinDetails('Действует до ' + format.formatDate(training.valid_until) + '.', scheduled));
  }

  /**
   * Статус документа.
   * acknowledged → «Ознакомлен»; иначе «Не ознакомлен» и срок из due_date.
   */
  function documentStatus(document, todayParts) {
    if (document.acknowledged) {
      var acknowledgedDetail = document.ack_date ? 'Дата ознакомления: ' + format.formatDate(document.ack_date) + '.' : '';
      return statusOf('acknowledged', 'Ознакомлен', 'ok', GROUP_OK, '✓', null, acknowledgedDetail);
    }

    var remaining = document.due_date ? format.daysUntil(document.due_date, todayParts) : null;
    var detail = '';

    if (remaining !== null) {
      if (remaining < 0) {
        detail = 'Срок прошёл: ' + format.formatDate(document.due_date) + '.';
      } else {
        detail = 'Ознакомиться до ' + format.formatDate(document.due_date) + '.';
      }
    }

    return statusOf('not_acknowledged', 'Не ознакомлен', 'danger', GROUP_ATTENTION, '!', remaining, detail);
  }

  function capitalize(text) {
    if (!text) {
      return '';
    }
    return text.charAt(0).toUpperCase() + text.slice(1);
  }

  function joinDetails(first, second) {
    var parts = [];
    if (first) {
      parts.push(first);
    }
    if (second) {
      parts.push(second);
    }
    return parts.join(' ');
  }

  /**
   * Сортировка записей: сначала «Требует внимания», затем «Скоро срок», потом «В порядке».
   * Внутри группы — по числу оставшихся дней, затем по названию.
   */
  function compareEntries(left, right) {
    var groupDiff = GROUP_ORDER[left.status.group] - GROUP_ORDER[right.status.group];
    if (groupDiff !== 0) {
      return groupDiff;
    }

    var leftDays = left.status.daysLeft;
    var rightDays = right.status.daysLeft;

    if (leftDays !== null && rightDays !== null && leftDays !== rightDays) {
      return leftDays - rightDays;
    }
    if (leftDays === null && rightDays !== null) {
      return 1;
    }
    if (leftDays !== null && rightDays === null) {
      return -1;
    }

    return String(left.item.name).localeCompare(String(right.item.name), 'ru');
  }

  function sortEntries(entries) {
    return entries.slice().sort(compareEntries);
  }

  /** Раскладывает записи по группам, сохраняя порядок сортировки. */
  function groupEntries(entries) {
    var groups = {};
    groups[GROUP_ATTENTION] = [];
    groups[GROUP_SOON] = [];
    groups[GROUP_OK] = [];

    var sorted = sortEntries(entries);
    for (var i = 0; i < sorted.length; i++) {
      groups[sorted[i].status.group].push(sorted[i]);
    }
    return groups;
  }

  /** Данные старше stale_days дней? */
  function isPublishedStale(publishedAt, todayParts, staleDays) {
    if (!publishedAt || !(staleDays > 0)) {
      return false;
    }

    var remaining = format.daysUntil(publishedAt, todayParts);
    if (remaining === null) {
      return false;
    }
    return -remaining > staleDays;
  }

  global.SPZStatus = {
    GROUP_ATTENTION: GROUP_ATTENTION,
    GROUP_SOON: GROUP_SOON,
    GROUP_OK: GROUP_OK,
    cleanCode: cleanCode,
    normalizeCode: normalizeCode,
    isValidCode: isValidCode,
    groupLabel: groupLabel,
    trainingStatus: trainingStatus,
    documentStatus: documentStatus,
    sortEntries: sortEntries,
    groupEntries: groupEntries,
    isPublishedStale: isPublishedStale,
    remainingPhrase: remainingPhrase
  };
})(typeof window !== 'undefined' ? window : globalThis);
