/**
 * إحصائيات تجربة «رحلة المفاتيح»
 * يُلصق داخل Google Sheets: الإضافات ← Apps Script
 * شغّلي الدالة setup مرة واحدة، ثم انشري السكربت كتطبيق ويب.
 */
var SHEETS = {
  visits: ['الزيارات', ['الوقت', 'اليوم', 'رمز الجهاز', 'الدرس']],
  starts: ['البدء', ['الوقت', 'اليوم', 'رمز الجهاز', 'الدرس', 'الفصل']],
  results: ['النتائج', ['الوقت', 'اسم الطالبة', 'الفصل', 'الإجابات الصحيحة', 'عدد المهام', 'النسبة %', 'النجوم', 'النقاط', 'أفضل سلسلة', 'الزمن (ثانية)', 'المحطات المنجزة', 'المحاولة', 'المحاور', 'المشاعر', 'رمز الجهاز', 'الدرس']]
};
var STATS = 'الإحصائيات';

function sheet_(key) {
  var ss = SpreadsheetApp.getActiveSpreadsheet(), def = SHEETS[key];
  var sh = ss.getSheetByName(def[0]);
  if (!sh) {
    sh = ss.insertSheet(def[0]);
    sh.appendRow(def[1]);
    sh.setFrozenRows(1);
    sh.setRightToLeft(true);
    sh.getRange(1, 1, 1, def[1].length).setFontWeight('bold').setBackground('#1f2a44').setFontColor('#ffffff');
  }
  return sh;
}

function setup() {
  sheet_('visits'); sheet_('starts'); sheet_('results');
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var s = ss.getSheetByName(STATS) || ss.insertSheet(STATS, 0);
  s.clear(); s.setRightToLeft(true);
  s.getRange('A1:B1').setValues([['المؤشر', 'القيمة']]);
  var rows = [
    ['عدد الزيارات', "=COUNTA('الزيارات'!A2:A)"],
    ['عدد الأجهزة الزائرة', "=IFERROR(COUNTUNIQUE('الزيارات'!C2:C),0)"],
    ['مرات بدء الرحلة', "=COUNTA('البدء'!A2:A)"],
    ['محاولات التقييم المكتملة', "=COUNTA('النتائج'!A2:A)"],
    ['متوسط النسبة %', "=IFERROR(ROUND(AVERAGE('النتائج'!F2:F),1),0)"],
    ['محاولات فتحت الخزنة (70% فأكثر)', "=COUNTIF('النتائج'!F2:F,\">=70\")"]
  ];
  rows.forEach(function (r, i) { s.getRange(i + 2, 1).setValue(r[0]); s.getRange(i + 2, 2).setFormula(r[1]); });
  s.getRange('D1').setValue('الزيارات حسب اليوم');
  s.getRange('D2').setFormula("=IFERROR(QUERY('الزيارات'!A2:D,\"select B, count(A) where A is not null group by B label B 'اليوم', count(A) 'الزيارات'\",0),\"لا توجد بيانات بعد\")");
  s.getRange('G1').setValue('النتائج حسب الفصل');
  s.getRange('G2').setFormula("=IFERROR(QUERY('النتائج'!A2:F,\"select C, count(A), avg(F) where A is not null group by C label C 'الفصل', count(A) 'المحاولات', avg(F) 'متوسط النسبة %'\",0),\"لا توجد بيانات بعد\")");
  ['A1:B1', 'D1', 'G1'].forEach(function (a) { s.getRange(a).setFontWeight('bold').setBackground('#d4a94a'); });
  s.setColumnWidth(1, 240);
}

/* يمنع تفسير النص المرسل على أنه معادلة */
function clean_(v) {
  if (typeof v === 'number') return v;
  var t = String(v == null ? '' : v).slice(0, 300);
  return /^[=+\-@]/.test(t) ? "'" + t : t;
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var d = JSON.parse(e.postData.contents), now = new Date();
    var day = Utilities.formatDate(now, 'Asia/Riyadh', 'yyyy-MM-dd');
    if (d.type === 'visit') {
      sheet_('visits').appendRow([now, day, clean_(d.vid), clean_(d.lesson)]);
    } else if (d.type === 'start') {
      sheet_('starts').appendRow([now, day, clean_(d.vid), clean_(d.lesson), clean_(d.cls)]);
    } else if (d.type === 'result') {
      var total = Number(d.total) || 0, correct = Number(d.correct) || 0;
      var join = function (o) { return Object.keys(o || {}).map(function (k) { return k + ': ' + o[k]; }).join(' | '); };
      sheet_('results').appendRow([now, clean_(d.name), clean_(d.cls), correct, total, total ? Math.round(correct / total * 100) : 0,
        Number(d.stars) || 0, Number(d.xp) || 0, Number(d.bestStreak) || 0, Number(d.seconds) || 0, Number(d.stations) || 0, Number(d.attempt) || 0,
        clean_(join(d.axes)), clean_(join(d.feelings)), clean_(d.vid), clean_(d.lesson)]);
    }
    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

/* يعيد أعدادًا فقط، بلا أسماء ولا نتائج فردية */
function doGet() {
  var v = sheet_('visits'), n = v.getLastRow() - 1, seen = {};
  if (n > 0) v.getRange(2, 3, n, 1).getValues().forEach(function (r) { seen[r[0]] = 1; });
  return json_({
    ok: true,
    visits: Math.max(0, n),
    visitors: Object.keys(seen).length,
    starts: Math.max(0, sheet_('starts').getLastRow() - 1),
    completed: Math.max(0, sheet_('results').getLastRow() - 1)
  });
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
