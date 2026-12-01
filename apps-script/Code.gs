/**
 * رشفة — استقبال تسجيلات الاهتمام من صفحة الهبوط وحفظها في جوجل شيت.
 *
 * طريقة التركيب (مرة وحدة):
 * 1. افتح الشيت اللي تبغى التسجيلات فيه، ثم: الإضافات (Extensions) ← Apps Script.
 * 2. امسح الكود الموجود والصق هذا الملف كامل، ثم احفظ.
 * 3. نشر (Deploy) ← نشر جديد (New deployment) ← النوع: تطبيق ويب (Web app).
 *    - التنفيذ باسم (Execute as): أنا (Me)
 *    - من يقدر يوصل (Who has access): أي أحد (Anyone)
 * 4. انسخ رابط تطبيق الويب (ينتهي بـ /exec) وحطه في SHEET_URL داخل صفحة الهبوط.
 *
 * لو عدّلت الكود بعدين: نشر ← إدارة عمليات النشر ← تعديل ← إصدار جديد،
 * عشان يبقى نفس الرابط.
 */

var SHEET_NAME = 'التسجيلات';
var HEADERS = ['الوقت', 'الاسم', 'الجوال', 'المبنى', 'الباقة'];
var PLANS = { light: 'خفيفة', daily: 'يومية' };
var MAX_LEN = 100;

function doPost(e) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) {
    return json_({ ok: false, error: 'busy' });
  }
  try {
    var p = (e && e.parameter) || {};
    var name = clean_(p.name);
    var phone = clean_(p.phone);
    if (!name || !phone) {
      return json_({ ok: false, error: 'missing' });
    }
    getSheet_().appendRow([
      new Date(),
      asText_(name),
      asText_(phone), // يحفظ الصفر اللي في أول الرقم
      asText_(clean_(p.building)),
      PLANS[p.plan] || ''
    ]);
    return json_({ ok: true });
  } catch (err) {
    console.error(err);
    return json_({ ok: false, error: 'server' });
  } finally {
    lock.releaseLock();
  }
}

// يفتح تبويب التسجيلات، ولو ما كان موجود ينشئه بالعناوين.
function getSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.appendRow(HEADERS);
    sheet.setFrozenRows(1);
    sheet.setRightToLeft(true);
  }
  return sheet;
}

function clean_(v) {
  return String(v == null ? '' : v).replace(/[\u0000-\u001F]/g, ' ').trim().slice(0, MAX_LEN);
}

// علامة ' في البداية تخلي الشيت يعامل القيمة كنص:
// تحفظ الصفر في أول الجوال، وتمنع تنفيذ أي معادلة يكتبها أحد في النموذج.
function asText_(v) {
  return v ? "'" + v : '';
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
