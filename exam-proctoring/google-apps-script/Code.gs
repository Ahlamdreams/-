/**
 * توزيع المراقب الذكي — تطبيق ويب على Google Apps Script
 * الملفات المطلوبة في المشروع: Code.gs (هذا الملف) و index.html
 * البيانات تُحفظ في ملف JSON على Google Drive لصاحب السكريبت، فتظهر نفسها من أي جهاز.
 */
const DATA_FILE_KEY = 'EXAM_PROCTORING_DATA_FILE_ID';

function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('توزيع المراقب الذكي')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** يُرجع البيانات المحفوظة (نص JSON) أو نصاً فارغاً */
function loadData() {
  const f = getDataFile_(false);
  return f ? f.getBlob().getDataAsString('UTF-8') : '';
}

/** يحفظ البيانات (نص JSON) */
function saveData(json) {
  if (typeof json !== 'string' || json.length > 20 * 1024 * 1024) throw new Error('بيانات غير صالحة');
  JSON.parse(json); // تأكد أنها JSON سليمة
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    getDataFile_(true).setContent(json);
    return new Date().toISOString();
  } finally {
    lock.releaseLock();
  }
}

function getDataFile_(create) {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty(DATA_FILE_KEY);
  if (id) {
    try { return DriveApp.getFileById(id); } catch (e) { /* حُذف الملف: ننشئ غيره */ }
  }
  if (!create) return null;
  const file = DriveApp.createFile('بيانات-توزيع-المراقبة.json', '{}', MimeType.PLAIN_TEXT);
  props.setProperty(DATA_FILE_KEY, file.getId());
  return file;
}
