/**
 * اختيارات جمعية طاقات (choices/index.html).
 * يستقبل الاختيارات ويضيف كل إرسال صفًا في أول ورقة من جدول مستقل.
 * الخطوات في README.md.
 */
var HEADERS = [
  'التاريخ', 'الاسم', 'Power BI', 'واتساب الرسمي', 'السحب الآلي من المنصات',
  'الذكاء الاصطناعي', 'التوقيع الإلكتروني المعتمد', 'البحث', 'الربط المحاسبي المباشر',
  'اسم النظام المحاسبي', 'بيانات برامج سابقة'
];

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var d = JSON.parse(e.postData.contents);
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
    if (sheet.getLastRow() === 0) {
      sheet.appendRow(HEADERS);
      sheet.setFrozenRows(1);
      sheet.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
      sheet.setRightToLeft(true);
    }
    sheet.appendRow([
      new Date(), clean(d.name), clean(d.powerbi), clean(d.whatsapp), clean(d.social),
      clean(d.ai), clean(d.esign), clean(d.search), clean(d.acc), clean(d.accName), clean(d.data)
    ]);
    return json({ ok: true });
  } catch (err) {
    return json({ ok: false });
  } finally {
    lock.releaseLock();
  }
}

/* يقصّ النص، ويمنع تفسيره كمعادلة في الجدول */
function clean(v) {
  v = String(v == null ? '' : v).slice(0, 2000);
  return /^[=+\-@]/.test(v) ? "'" + v : v;
}

function json(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
