/**
 * Google Apps Script для варианта 05.
 * Вставить в Apps Script той Google Таблицы, куда нужно сохранять расчёты.
 * Развернуть как веб-приложение: выполнять от имени владельца, доступ — всем.
 */
function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) {
      throw new Error('Пустое тело запроса.');
    }
    const data = JSON.parse(e.postData.contents);
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    if (!spreadsheet) throw new Error('Скрипт должен быть привязан к Google Таблице.');
    const sheet = spreadsheet.getActiveSheet();
    if (sheet.getLastRow() === 0) {
      sheet.appendRow(['Дата и время','ФИО','Вариант','Инструмент','Исходные данные (JSON)','Результаты (JSON)','Заключение','Предупреждения']);
      sheet.setFrozenRows(1);
    }
    sheet.appendRow([new Date(),data.student||'—',data.variant||'—',data.toolName||'—',JSON.stringify(data.inputs||{}),JSON.stringify(data.results||{}),data.conclusion||'—',data.warnings||'—']);
    return ContentService.createTextOutput(JSON.stringify({status:'success'})).setMimeType(ContentService.MimeType.JSON);
  } catch (error) {
    return ContentService.createTextOutput(JSON.stringify({status:'error',message:error.message})).setMimeType(ContentService.MimeType.JSON);
  }
}
function doGet() {
  return ContentService.createTextOutput('Интеграция «ГидроКонтроль», вариант 05: веб-приложение доступно.').setMimeType(ContentService.MimeType.TEXT);
}