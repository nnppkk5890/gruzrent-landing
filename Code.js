/**
 * ГрузРент — приём заявок с лендинга в Google Таблицу.
 *
 * Как подключить:
 * 1. Создайте новую Google Таблицу (или используйте Яндекс Таблицы + интеграцию).
 * 2. Расширения → Apps Script. Удалите код по умолчанию и вставьте этот файл.
 * 3. Сохраните (Ctrl+S).
 * 4. «Начать развёртывание» → «Новое развёртывание» → тип «Веб-приложение».
 *    - Описание: ГрузРент — заявки
 *    - Запуск от имени: Я
 *    - Доступ: Все, у кого есть ссылка
 * 5. Скопируйте URL вида https://script.google.com/macros/s/…/exec.
 * 6. В index.html впишите этот URL в CONFIG.formEndpoint и поставьте demoMode: false.
 *
 * ВАЖНО: сервисы Google с 01.07.2025 ограничены к использованию в РФ (152-ФЗ).
 * Для клиентов из России используйте Яндекс Формы — инструкция в README.md.
 */

const SHEET_NAME = "Заявки";
const NOTIFY_EMAIL = ""; // например, "zakaz@example.ru" — тогда придёт письмо о новой заявке
const HEADERS = [
  "Дата и время",
  "ID заявки",
  "Имя",
  "Телефон",
  "Email",
  "Автомобиль",
  "Комментарий",
  "Источник",
];

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const data = parseRequest(e);
    if (!data.name || !data.phone) {
      return json({ ok: false, error: "Не заполнены обязательные поля: имя и телефон" });
    }
    if (!data.consent) {
      return json({ ok: false, error: "Нет согласия на обработку персональных данных" });
    }

    const sheet = getSheet();
    sheet.appendRow([
      new Date(),
      data.id || "GR-" + Date.now().toString().slice(-6),
      data.name,
      data.phone,
      data.email || "",
      data.truck || "",
      data.comment || "",
      data.source || "landing",
    ]);

    if (NOTIFY_EMAIL) {
      MailApp.sendEmail({
        to: NOTIFY_EMAIL,
        subject: "Новая заявка с лендинга ГрузРент — " + data.name,
        body: [
          "Имя: " + data.name,
          "Телефон: " + data.phone,
          "Email: " + (data.email || "—"),
          "Автомобиль: " + (data.truck || "—"),
          "Комментарий: " + (data.comment || "—"),
          "Дата: " + new Date().toLocaleString("ru-RU"),
        ].join("\n"),
      });
    }

    return json({ ok: true, id: data.id || "" });
  } catch (error) {
    return json({ ok: false, error: String(error) });
  } finally {
    lock.releaseLock();
  }
}

function doGet() {
  return json({ ok: true, service: "ГрузРент requests", time: new Date().toISOString() });
}

function parseRequest(e) {
  if (!e || !e.postData || !e.postData.contents) return {};
  const raw = e.postData.contents;
  try {
    return JSON.parse(raw);
  } catch (error) {
    const params = e.parameter || {};
    return params;
  }
}

function getSheet() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = spreadsheet.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = spreadsheet.insertSheet(SHEET_NAME);
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
    sheet.getRange(1, 1, 1, HEADERS.length).setFontWeight("bold").setBackground("#FFC53D");
    sheet.setFrozenRows(1);
    sheet.setColumnWidth(1, 150);
    sheet.setColumnWidth(3, 160);
    sheet.setColumnWidth(4, 150);
    sheet.setColumnWidth(6, 180);
    sheet.setColumnWidth(7, 280);
  }
  return sheet;
}

function json(payload) {
  return ContentService
    .createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}
