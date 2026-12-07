/**
 * رَصْد — لوحة إجازات وزيارات المعلمات
 * Google Apps Script backend (Google Sheets + Google Drive).
 *
 * التثبيت:
 * 1) افتح جدول بيانات Google جديد ← الإضافات ← Apps Script.
 * 2) انسخ هذا الملف إلى Code.gs، وأنشئ ملف HTML باسم Index وانسخ فيه Index.html.
 * 3) شغّل الدالة setup() مرة واحدة ووافق على الأذونات.
 * 4) نشر ← نشر جديد ← تطبيق ويب.
 */

const SHEET_TEACHERS = 'المعلمات';
const SHEET_LOG = 'سجل الإجازات';
const FOLDER_NAME = 'رصد — مرفقات الإجازات';
const LOG_HEADERS = ['المعرّف', 'تاريخ التسجيل', 'المعلمة', 'النوع', 'تفصيل النوع',
  'من تاريخ', 'إلى تاريخ', 'عدد الأيام', 'تاريخ الاعتماد', 'ملاحظات', 'معرّف المرفق', 'رابط المرفق'];

function doGet() {
  // يقبل اسم ملف الواجهة بأكثر من شكل: Index أو index أو Index.html
  let page = null;
  for (const name of ['Index', 'index', 'Index.html', 'index.html', 'رصد']) {
    try { page = HtmlService.createHtmlOutputFromFile(name); break; } catch (e) {}
  }
  if (!page) {
    return HtmlService.createHtmlOutput('<h2 dir="rtl" style="font-family:sans-serif">لم يُعثر على ملف الواجهة. أنشئي ملف HTML باسم Index والصقي فيه كود Index.html.</h2>');
  }
  return page
    .setTitle('رَصْد — إجازات المعلمات')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/** يُنشئ الأوراق والأعمدة إن لم تكن موجودة. شغّليها مرة واحدة. */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let t = ss.getSheetByName(SHEET_TEACHERS);
  if (!t) {
    t = ss.insertSheet(SHEET_TEACHERS);
    t.getRange(1, 1, 1, 2).setValues([['اسم المعلمة', 'المادة / القسم']]).setFontWeight('bold');
    t.setRightToLeft(true);
  }
  let l = ss.getSheetByName(SHEET_LOG);
  if (!l) {
    l = ss.insertSheet(SHEET_LOG);
    l.getRange(1, 1, 1, LOG_HEADERS.length).setValues([LOG_HEADERS]).setFontWeight('bold');
    l.setFrozenRows(1);
    l.setRightToLeft(true);
  }
  // أعمدة التواريخ نص ثابت yyyy-mm-dd حتى لا تتغير مع المنطقة الزمنية
  l.getRange('F:G').setNumberFormat('@');
  l.getRange('I:I').setNumberFormat('@');
  getFolder_();
  return 'تم التجهيز';
}

function getFolder_() {
  const it = DriveApp.getFoldersByName(FOLDER_NAME);
  return it.hasNext() ? it.next() : DriveApp.createFolder(FOLDER_NAME);
}

function sheet_(name) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if (!sh) { setup(); return SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name); }
  return sh;
}

function fmtDate_(v) {
  if (!v) return '';
  if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  return String(v).slice(0, 10);
}

/** كل البيانات التي تحتاجها الواجهة في استدعاء واحد. */
function getData() {
  const t = sheet_(SHEET_TEACHERS);
  const teachers = t.getLastRow() < 2 ? [] :
    t.getRange(2, 1, t.getLastRow() - 1, 2).getValues()
      .filter(r => String(r[0]).trim())
      .map(r => ({ name: String(r[0]).trim(), dept: String(r[1] || '').trim() }));

  const l = sheet_(SHEET_LOG);
  const records = l.getLastRow() < 2 ? [] :
    l.getRange(2, 1, l.getLastRow() - 1, LOG_HEADERS.length).getValues()
      .filter(r => r[0])
      .map(r => ({
        id: String(r[0]),
        createdAt: r[1] instanceof Date ? r[1].toISOString() : String(r[1]),
        teacher: String(r[2]), type: String(r[3]), typeNote: String(r[4] || ''),
        from: fmtDate_(r[5]), to: fmtDate_(r[6]), days: Number(r[7]) || 0,
        approvedOn: fmtDate_(r[8]), notes: String(r[9] || ''),
        fileId: String(r[10] || '')
      }));
  return { teachers, records };
}

/** يضيف أسماء معلمات (مصفوفة نصوص) دون تكرار. */
function addTeachers(names) {
  const t = sheet_(SHEET_TEACHERS);
  const existing = new Set(t.getLastRow() < 2 ? [] :
    t.getRange(2, 1, t.getLastRow() - 1, 1).getValues().flat().map(s => String(s).trim()));
  const rows = [];
  (names || []).forEach(n => {
    n = String(n).trim();
    if (n && !existing.has(n)) { existing.add(n); rows.push([n, '']); }
  });
  if (rows.length) t.getRange(t.getLastRow() + 1, 1, rows.length, 2).setValues(rows);
  return getData();
}

function removeTeacher(name) {
  const t = sheet_(SHEET_TEACHERS);
  const vals = t.getRange(1, 1, t.getLastRow(), 1).getValues();
  for (let i = vals.length - 1; i >= 1; i--) {
    if (String(vals[i][0]).trim() === name) t.deleteRow(i + 1);
  }
  return getData();
}

/** يحفظ سجلاً جديداً. rec.image (اختياري) صورة بصيغة dataURL تُحفظ في Drive. */
function saveRecord(rec) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const l = sheet_(SHEET_LOG);
    const id = Utilities.getUuid().slice(0, 8);
    let fileId = '', fileUrl = '';
    if (rec.image) {
      const m = rec.image.match(/^data:(.+?);base64,(.*)$/);
      if (m) {
        const ext = m[1].split('/')[1] || 'png';
        const blob = Utilities.newBlob(Utilities.base64Decode(m[2]), m[1],
          `${rec.teacher} - ${rec.type} - ${rec.from}.${ext}`);
        const file = getFolder_().createFile(blob);
        fileId = file.getId(); fileUrl = file.getUrl();
      }
    }
    l.appendRow([id, new Date(), rec.teacher, rec.type, rec.typeNote || '',
      rec.from, rec.to || rec.from, Number(rec.days) || 0, rec.approvedOn || '', rec.notes || '',
      fileId, fileUrl]);
    return getData();
  } finally {
    lock.releaseLock();
  }
}

function deleteRecord(id) {
  const l = sheet_(SHEET_LOG);
  const vals = l.getRange(1, 1, l.getLastRow(), 11).getValues();
  for (let i = vals.length - 1; i >= 1; i--) {
    if (String(vals[i][0]) === String(id)) {
      const fid = vals[i][10];
      if (fid) { try { DriveApp.getFileById(fid).setTrashed(true); } catch (e) {} }
      l.deleteRow(i + 1);
    }
  }
  return getData();
}

/** يعيد المرفق كـ dataURL لعرضه داخل الصفحة (الملف يبقى خاصاً في Drive). */
function getAttachment(fileId) {
  const blob = DriveApp.getFileById(fileId).getBlob();
  return `data:${blob.getContentType()};base64,${Utilities.base64Encode(blob.getBytes())}`;
}
