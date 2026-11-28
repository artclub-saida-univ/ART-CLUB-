/**
 * ART CLUB — استقبال استمارات الانخراط في Google Sheet
 *
 * طريقة التركيب (مرة واحدة، نحو 5 دقائق):
 * 1) أنشئ ملف Google Sheets جديداً (مثلاً باسم "استمارات الانخراط 2026-2027").
 * 2) افتح محرر Apps Script بإحدى طريقتين:
 *    أ) من الحاسوب: في الجدول اختر Extensions ← Apps Script. (اترك SPREADSHEET_ID فارغاً)
 *    ب) من الجوال: افتح script.google.com في المتصفح (وإن لم يعمل فاختر "طلب نسخة سطح المكتب")
 *       ← New project، ثم الصق في SPREADSHEET_ID أدناه معرّف الجدول:
 *       هو الجزء بين /d/ و /edit في رابط الجدول.
 *    ثم احذف الشيفرة الموجودة والصق هذا الملف كاملاً واحفظ.
 * 3) اضغط Deploy ← New deployment ← اختر النوع Web app، واضبط:
 *      Execute as: Me
 *      Who has access: Anyone
 *    ثم Deploy ووافق على الصلاحيات (قد تظهر شاشة تحذير: Advanced ← Go to project).
 * 4) انسخ رابط Web app (ينتهي بـ /exec) وأرسله لي، أو الصقه في register.html مكان: var ENDPOINT="";
 * 5) افتح الرابط في المتصفح للتأكد: يجب أن يظهر {"ok":true,"status":"ready"}.
 *
 * ملاحظة: إذا عدّلت هذه الشيفرة لاحقاً فيجب إنشاء نشر جديد (Deploy ← Manage deployments ← Edit ← New version).
 */

var SPREADSHEET_ID = '';   // فارغ إذا فتحت المحرر من داخل الجدول؛ وإلا الصق معرّف الجدول بين علامتي الاقتباس
var SHEET_NAME = 'الردود';
var KEYS = ["name", "birth", "gender", "phone", "email", "faculty", "department", "major", "level", "student_id", "fields", "experience", "skills", "activities", "availability", "motivation", "bylaws", "photos"];
var HEADERS = ['التاريخ والوقت', 'المعرّف'].concat(["الاسم واللقب", "تاريخ الميلاد", "الجنس", "رقم الهاتف", "البريد الإلكتروني", "الكلية", "القسم", "التخصص", "المستوى الدراسي", "رقم التسجيل الجامعي", "المجالات المختارة", "الخبرة في المجالات", "المهارات والتجارب السابقة", "الأنشطة المرغوبة", "الاستعداد للمشاركة", "سبب الانضمام", "الالتزام بالقانون الداخلي", "استخدام الصور"]);
var REQUIRED = ['name', 'gender', 'phone', 'email', 'faculty', 'department', 'major', 'level',
                'fields', 'experience', 'activities', 'availability', 'motivation', 'bylaws', 'photos'];
var TEXT_KEYS = { phone: 1, student_id: 1, birth: 1 };   // تُحفظ كنص حتى لا يُحذف الصفر من بداية الهاتف
var MAX_LEN = 1200;

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    var d = JSON.parse((e && e.postData && e.postData.contents) || '{}');

    if (d.website) return reply_({ ok: true });                 // حقل مخفي: الروبوتات فقط تملؤه
    var id = String(d.id || '');
    if (!/^S-[\w-]{8,64}$/.test(id)) return reply_({ ok: false, error: 'bad id' });

    for (var i = 0; i < REQUIRED.length; i++) {
      var v = d[REQUIRED[i]];
      var empty = v === undefined || v === null || String(v).trim() === '' || (Array.isArray(v) && !v.length);
      if (empty) return reply_({ ok: false, error: 'missing ' + REQUIRED[i] });
    }

    var sh = sheet_();
    if (hasId_(sh, id)) return reply_({ ok: true, duplicate: true });   // إعادة إرسال لنفس الاستمارة

    var row = [Utilities.formatDate(new Date(), 'Africa/Algiers', 'yyyy-MM-dd HH:mm:ss'), id];
    for (var k = 0; k < KEYS.length; k++) row.push(cell_(KEYS[k], d[KEYS[k]]));
    sh.appendRow(row);
    return reply_({ ok: true });
  } catch (err) {
    console.error(err);
    return reply_({ ok: false, error: 'server' });
  } finally {
    try { lock.releaseLock(); } catch (ignore) {}
  }
}

function doGet() {                                              // للتأكد من أن النشر يعمل
  return reply_({ ok: true, status: 'ready' });
}

function cell_(key, v) {
  if (Array.isArray(v)) v = v.join('، ');
  v = (v === undefined || v === null) ? '' : String(v).slice(0, MAX_LEN);
  // البادئة ' تجعل الخلية نصاً: تحمي من الصيغ (=, +, -, @) وتحفظ أرقام الهاتف كما كُتبت
  if (v && (TEXT_KEYS[key] || /^[=+\-@\t\r]/.test(v))) v = "'" + v;
  return v;
}

function sheet_() {
  var ss = SPREADSHEET_ID ? SpreadsheetApp.openById(SPREADSHEET_ID) : SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
  if (sh.getLastRow() === 0) {
    sh.appendRow(HEADERS);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold').setBackground('#6B1020').setFontColor('#F6F0E6');
    sh.setRightToLeft(true);
  }
  return sh;
}

function hasId_(sh, id) {
  var last = sh.getLastRow();
  if (last < 2) return false;
  var ids = sh.getRange(2, 2, last - 1, 1).getValues();
  for (var i = 0; i < ids.length; i++) if (String(ids[i][0]) === id) return true;
  return false;
}

function reply_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
