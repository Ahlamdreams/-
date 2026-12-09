/**
 * مِجْداف — الحفظ السحابي في Google Drive
 * ------------------------------------------------------------
 * 1) غيّري الرمز السري في السطر التالي إلى كلمة تختارينها (بدون مسافات)، واحفظيها عندك.
 * 2) نشر ← نشر جديد ← النوع: تطبيق ويب
 *      التنفيذ باسم: أنا        من يمكنه الوصول: أي شخص
 * 3) انسخي رابط تطبيق الويب (ينتهي بـ /exec) والصقيه في مِجْداف ← النسخ الاحتياطي ← الحفظ السحابي.
 *
 * تُحفظ الإعدادات في ملف واحد اسمه mijdaf-cloud.json في Google Drive الخاص بك.
 * لا يستطيع أحد قراءتها أو تغييرها بدون الرمز السري.
 */
const SECRET = 'ضعي-رمزك-السري-هنا';
const FILE_NAME = 'mijdaf-cloud.json';

function file_() {
  const it = DriveApp.getFilesByName(FILE_NAME);
  return it.hasNext() ? it.next() : null;
}
function read_() {
  const f = file_();
  if (!f) return null;
  try { return JSON.parse(f.getBlob().getDataAsString('UTF-8')); } catch (e) { return null; }
}
function out_(obj, cb) {
  const s = JSON.stringify(obj);
  if (cb && /^[\w.$]+$/.test(cb)) return ContentService.createTextOutput(cb + '(' + s + ')').setMimeType(ContentService.MimeType.JAVASCRIPT);
  return ContentService.createTextOutput(s).setMimeType(ContentService.MimeType.JSON);
}

/* القراءة: ?token=...&meta=1 (وقت آخر حفظ فقط) أو ?token=... (كل البيانات) */
function doGet(e) {
  const p = e.parameter || {};
  if (SECRET === 'ضعي-رمزك-السري-هنا') return out_({ ok: false, error: 'لم يُغيَّر الرمز السري في السكريبت بعد' }, p.callback);
  if (p.token !== SECRET) return out_({ ok: false, error: 'الرمز السري غير صحيح' }, p.callback);
  const data = read_();
  if (p.meta) return out_({ ok: true, at: data ? data.at || 0 : 0 }, p.callback);
  return out_({ ok: true, data: data }, p.callback);
}

/* الحفظ: يرسل مِجْداف {token, at, config, files} — الملفات الجديدة فقط، والقديمة تبقى */
function doPost(e) {
  let body;
  try { body = JSON.parse(e.postData.contents); } catch (err) { return out_({ ok: false, error: 'بيانات غير صالحة' }); }
  if (SECRET === 'ضعي-رمزك-السري-هنا' || body.token !== SECRET) return out_({ ok: false, error: 'الرمز السري غير صحيح' });
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const prev = read_() || {};
    const files = Object.assign({}, prev.files || {}, body.files || {});
    const keep = {};
    ((body.config && body.config.files) || []).forEach(function (f) { if (files[f.id]) keep[f.id] = files[f.id]; });
    const data = { app: 'school-bell', version: 1, at: body.at || Date.now(), date: new Date().toISOString(), config: body.config, files: keep };
    const txt = JSON.stringify(data);
    const f = file_();
    if (f) f.setContent(txt); else DriveApp.createFile(FILE_NAME, txt, 'application/json');
    return out_({ ok: true, at: data.at });
  } finally {
    lock.releaseLock();
  }
}
