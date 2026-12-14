// Google Apps Script: принимает заявки с сайта и записывает их в таблицу.
// Колонки: ФИО | Группа | Возраст | Дата заявки

const SHEET_NAME = "Заявки";
const TIMEZONE = "Asia/Almaty"; // Астана

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);

    const data = JSON.parse(e.postData.contents);
    const fio = String(data.fio || "").trim().slice(0, 100);
    const group = String(data.group || "").trim().slice(0, 30);
    const age = Number(data.age);

    if (!fio || !group || !Number.isInteger(age) || age < 14 || age > 40) {
      return json({ ok: false, error: "invalid" });
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName(SHEET_NAME);
    if (!sheet) sheet = ss.insertSheet(SHEET_NAME);

    if (sheet.getLastRow() === 0) {
      sheet.appendRow(["ФИО", "Группа", "Возраст", "Дата заявки"]);
      sheet.getRange("A1:D1").setFontWeight("bold");
      sheet.setFrozenRows(1);
    }

    const date = Utilities.formatDate(new Date(), TIMEZONE, "dd.MM.yyyy HH:mm");
    sheet.appendRow([fio, group, age, date]);

    return json({ ok: true });
  } catch (err) {
    return json({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function doGet() {
  return json({ ok: true, info: "Сервис приёма заявок работает" });
}

function json(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
