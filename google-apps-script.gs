/**
 * Приёмник заявок с лендинга Метабилдум → Google-таблица.
 *
 * Что делает: принимает POST от форм лендинга (JSON) и добавляет строку
 * в таблицу со всеми полями, включая новые:
 *   - form              — источник заявки: audit | program | instruction
 *   - marketing_consent — согласие на рекламную рассылку: Да | Нет
 *   - name, phone, email, company, position
 *
 * ── КАК ПОДКЛЮЧИТЬ ─────────────────────────────────────────────
 * 1. Откройте вашу Google-таблицу с заявками.
 * 2. В первой строке задайте заголовки колонок (порядок и язык — любые,
 *    скрипт сам разложит по ним). Например:
 *      Дата | Форма | Имя | Телефон | Email | Компания | Должность | Согласие на рассылку
 * 3. Расширения → Apps Script.
 * 4. Вставьте весь этот код (замените прежний doPost), впишите имя листа
 *    в SHEET_NAME ниже.
 * 5. Deploy (Развернуть) → Manage deployments → у активного развёртывания
 *    нажмите ✏️ → Version: New version → Deploy.
 *    ⚠️ Именно «новая версия существующего развёртывания» — тогда URL
 *    (…/exec) не меняется и в лендинге ничего править не нужно.
 * 6. Отправьте тестовую заявку с сайта — в таблице появится строка.
 *
 * Примечание про телефон: лендинг присылает номер с ведущим апострофом
 * ('+7 (999)…) — это заставляет Google Таблицы хранить его как текст и не
 * ломать формат. Апостроф в самой ячейке не отображается.
 */

var SHEET_NAME = 'Лист1'; // ← ВПИШИТЕ имя вашего листа (вкладка внизу таблицы)

// Читаемые названия источника заявки (для колонки «Форма»)
var FORM_LABELS = {
  audit:       'Экспресс-аудит',
  program:     'Программа под команду',
  instruction: 'Скачивание инструкции'
};

// Соответствие «заголовок колонки (в нижнем регистре)» → «ключ из формы»
var HEADER_MAP = {
  'дата': '__date__', 'date': '__date__', 'время': '__date__', 'timestamp': '__date__',
  'форма': 'form', 'источник': 'form', 'form': 'form',
  'имя': 'name', 'name': 'name',
  'телефон': 'phone', 'phone': 'phone',
  'email': 'email', 'почта': 'email', 'e-mail': 'email', 'эл. почта': 'email',
  'компания': 'company', 'название компании': 'company', 'company': 'company',
  'должность': 'position', 'position': 'position',
  'согласие на рассылку': 'marketing_consent', 'согласие': 'marketing_consent',
  'рассылка': 'marketing_consent', 'marketing_consent': 'marketing_consent', 'consent': 'marketing_consent'
};

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000); // защита от одновременных заявок

    var data  = JSON.parse(e.postData.contents);
    var ss    = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(SHEET_NAME) || ss.getSheets()[0];

    var lastCol = sheet.getLastColumn();
    var headers = lastCol > 0 ? sheet.getRange(1, 1, 1, lastCol).getValues()[0] : [];
    var hasHeaders = headers.some(function (h) { return HEADER_MAP[normalize(h)]; });

    var row;
    if (hasHeaders) {
      // Раскладываем значения по заголовкам таблицы
      row = headers.map(function (h) {
        var key = HEADER_MAP[normalize(h)];
        if (key === '__date__') return new Date();
        return valueFor(key, data);
      });
    } else {
      // Фолбэк: фиксированный порядок, если заголовки не распознаны
      row = [
        new Date(),
        valueFor('form', data),
        valueFor('name', data),
        valueFor('phone', data),
        valueFor('email', data),
        valueFor('company', data),
        valueFor('position', data),
        valueFor('marketing_consent', data)
      ];
    }

    sheet.appendRow(row);
    return jsonOut({ result: 'ok' });
  } catch (err) {
    return jsonOut({ result: 'error', error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

// Проверка, что веб-приложение живо (открыть URL в браузере)
function doGet() {
  return jsonOut({ result: 'ok', service: 'metabuildum-leads' });
}

function valueFor(key, data) {
  if (!key) return '';
  var v = (data[key] !== undefined && data[key] !== null) ? data[key] : '';
  if (key === 'form') v = FORM_LABELS[v] || v; // читаемое название источника
  return v;
}

function normalize(h) {
  return String(h).trim().toLowerCase();
}

function jsonOut(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
