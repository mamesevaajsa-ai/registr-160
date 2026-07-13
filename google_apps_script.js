/**
 * Google Apps Script Web App для приёма данных обращения со страницы
 * (index.html) и записи их новой строкой в Google-таблицу.
 *
 * Разворачивание:
 * 1. Открыть Google-таблицу учёта обращений.
 * 2. Расширения → Apps Script.
 * 3. Вставить этот файл целиком, заменив содержимое Code.gs.
 * 4. Убедиться, что в таблице есть лист с названием, указанным в SHEET_NAME
 *    (по умолчанию "Обращения"), и что первая строка — заголовки колонок
 *    в том же порядке, что и в функции appendRow ниже.
 * 5. Развернуть → Новое развёртывание → Веб-приложение:
 *    - Выполнять как: я (владелец таблицы)
 *    - У кого есть доступ: Все (Anyone)
 * 6. Скопировать URL веб-приложения и вставить его в index.html
 *    в константу GOOGLE_SCRIPT_URL.
 */

const SHEET_NAME = 'Обращения';

function doPost(e) {
  try {
    const params = e.parameter;
    appendRow(params);
    return ContentService.createTextOutput(
      JSON.stringify({ status: 'ok' })
    ).setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(
      JSON.stringify({ status: 'error', message: String(err) })
    ).setMimeType(ContentService.MimeType.JSON);
  }
}

function appendRow(params) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  if (!sheet) {
    throw new Error('Лист "' + SHEET_NAME + '" не найден');
  }

  const now = new Date();
  const timestamp = Utilities.formatDate(now, Session.getScriptTimeZone(), 'dd.MM.yyyy HH:mm:ss');

  sheet.appendRow([
    params.date || '',
    params.orderDate || '',
    params.filial || '',
    params.fio || '',
    params.address || '',
    params.iin || '',
    params.ls || '',
    params.phone || '',
    params.orderNo || '',
    params.orderType || '',
    params.orderStatus || '',
    params.comment || '',
    params.dirProcessDate || '',
    params.dirCancelled || '',
    params.dirFreeText || '',
    timestamp
  ]);
}

/**
 * Простой ответ на GET-запрос — удобно для проверки,
 * что веб-приложение развёрнуто и доступно.
 */
function doGet() {
  return ContentService.createTextOutput('OK: Web App для формы обращений работает');
}
