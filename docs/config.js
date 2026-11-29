/**
 * Настройки сайта.
 *
 * API_URL — адрес веб-приложения Apps Script, заканчивается на /exec.
 * Плейсхолдер нужно заменить на настоящий адрес: он публичный, но не секрет.
 */
var CONFIG = {
  API_URL: 'https://script.google.com/macros/s/AKfycbwKsyi4a8wzI7DllAtUjbr3L7NNNdyCzalxwZ3TmD9xUcatAbOnrN-n5IQVogxLDefZ/exec',
  URGENT_DAYS: 7,
  FETCH_TIMEOUT_MS: 20000,
  REFRESH_INTERVAL_MS: 5 * 60 * 1000,
  DEFAULT_STALE_DAYS: 7
};

