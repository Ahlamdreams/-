/**
 * من القرار إلى الأثر — الخادم (Google Apps Script)
 * فكرة: الدكتورة نعيمة بنت حميد العلوي — مشرفة إدارة مدرسية
 * تصميم وإعداد: الأستاذة أحلام بنت علي الحمداني — مديرة مدرسة أم مالك الأنصارية للبنات
 *
 * التشغيل:
 * 1) أنشئي Google Sheet جديداً ← الإضافات ← Apps Script.
 * 2) الصقي هذا الملف في Code.gs، وأضيفي ملف HTML باسم index والصقي فيه index.html.
 * 3) (اختياري) شغّلي setup() مرة واحدة — وإن لم تشغّليها تُنشأ الأوراق تلقائياً عند أول دخول.
 * 4) نشر ← نشر جديد ← تطبيق ويب: التنفيذ باسمي، والوصول: أي شخص.
 *
 * الخصوصية: كل طلب يمر بالرمز المؤقت (token)، والخادم يُرجع لكل مدرسة بياناتها فقط.
 */

const SERVER_VERSION = 3; // يجب أن يطابق ما تنتظره صفحة index
const SH = { SCHOOLS: 'المدارس', DEC: 'القرارات', EV: 'الشواهد', SET: 'الإعدادات' };
const STAGE_NAMES = ['القرار','المبرر والممارسة','قياس الأثر'];

function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('من القرار إلى الأثر')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/* ======================= الإعداد الأولي ======================= */
function setup() {
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try { setupInner_(); } finally { lock.releaseLock(); }
}
function setupInner_() {
  const ss = ss_();
  const mk = (name, head) => {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    if (sh.getLastRow() === 0) { sh.appendRow(head); sh.setFrozenRows(1); sh.setRightToLeft(true); sh.getRange(1,1,1,head.length).setFontWeight('bold').setBackground('#0f4c5c').setFontColor('#fff'); }
    return sh;
  };
  mk(SH.SCHOOLS, ['id','اسم المدرسة','الرمز','فعالة']);
  mk(SH.DEC, ['id','schoolId','المدرسة','عنوان القرار','النوع','الخطوات المكتملة (من 3)','القبلي','البعدي','الأثر','مرشح','معتمد ⭐','آخر تحديث','data']);
  mk(SH.EV, ['id','decisionId','schoolId','المدرسة','المرحلة','العنوان','النوع','الرابط','التاريخ','data']);
  const set = mk(SH.SET, ['المفتاح','القيمة']);
  if (set.getLastRow() === 1) {
    const folder = DriveApp.createFolder('شواهد — من القرار إلى الأثر');
    [
      ['title', 'من القرار إلى الأثر'],
      ['slogan', 'قرار فاعل، ممارسة متطورة، تعلم أفضل'],
      ['year', '2026/2027'],
      ['adminCode', '12345'], // رمز المشرفة للتجربة — غيّريه من «الإعدادات» قبل نشر الرابط للمدارس
      ['types', JSON.stringify(['تحسين التحصيل الدراسي','مجتمعات التعلم المهنية','الزيارات الصفية وجولات التعلم','الحصص العلاجية','الخطط العلاجية والإثرائية','توزيع الأدوار والمسؤوليات','أخرى'])],
      ['folderId', folder.getId()]
    ].forEach(r => set.appendRow(r));
  }
  // مدرسة تجريبية برمز 12345 (يمكن إيقافها أو حذفها لاحقاً)
  const sc = sheet_(SH.SCHOOLS);
  if (sc.getLastRow() === 1) sc.appendRow([uid_(), 'مدرسة النور التجريبية للتعليم الأساسي', '12345', true]);
  if (sc.getLastRow() === 2) SCHOOL_LIST.forEach(([n, k]) => sc.appendRow([uid_(), n, k, true]));
  settingsMemo_ = null;
  Logger.log('رمز المشرفة: ' + getSettings_().adminCode + ' — رمز المدرسة التجريبية: 12345');
}

/* ======================= مدارس الفريق الإشرافي ======================= */
/* الأسماء كما في جدول الفريق الإشرافي (13) و(14)، والرموز كما أرسلتها المشرفة.
   معاذه العدوية لم يُرسل لها رمز، فوُضع لها رمز مؤقت يمكن تغييره. */
const SCHOOL_LIST = [
  ['يعرب بن بلعرب الصفوف (10-12)', '2201'],
  ['خديجة الكبرى الصفوف (5-9)', '2217'],
  ['ركائز المستقبل الصفوف (1-4) - مسائي', '2255'],
  ['معاذه العدوية الصفوف (7-10)', '2271'],
  ['دره بنت ابى سلمه الصفوف (5-6) - مسائي', '2257'],
  ['الفرقان الصفوف (1-4)', '2239'],
  ['زهور الادب الصفوف (1-4) - مسائي', '2263'],
  ['الاسراء الصفوف (1-4)', '2218'],
  ['سعيد بن سلطان الصفوف (9-12)', '2266'],
  ['هلال بن عطية الصفوف (5-10)', '2211'],
  ['الابتكار الصفوف (1-4)', '2243'],
  ['جعفر بن ابى طالب الصفوف (5-10)', '2209'],
  ['ام القرى الصفوف (1-9)', '2225'],
  ['حنين الصفوف (7-10)', '2208'],
  ['أم مالك الأنصارية الصفوف (5-6) - مسائي', '2264'],
  ['شيده الصفوف (10-1)', '2233']
];
/* شغّليها مرة واحدة من المحرر: تضيف المدارس الناقصة، وتضبط رمز الموجودة منها */
function addSchools() {
  withLock_(() => {
    const sh = sheet_(SH.SCHOOLS), have = schools_();
    SCHOOL_LIST.forEach(([name, code]) => {
      const x = have.find(s => String(s.name).trim() === name);
      if (x) sh.getRange(x.row, 3).setValue(code);
      else sh.appendRow([uid_(), name, code, true]);
    });
    sh.getRange(2, 3, Math.max(sh.getLastRow() - 1, 1), 1).setNumberFormat('@');
  });
  clearStart_();
  Logger.log('تمت إضافة ' + SCHOOL_LIST.length + ' مدرسة برموزها');
}

/* ======================= أدوات ======================= */
/* جدول البيانات: المرتبط بالسكربت، وإن كان السكربت مستقلاً يُنشأ جدول ويُحفظ معرّفه */
function ss_() {
  let ss = null;
  try { ss = SpreadsheetApp.getActiveSpreadsheet(); } catch (e) {}
  if (ss) return ss;
  const P = PropertiesService.getScriptProperties(), id = P.getProperty('SSID');
  if (id) { try { return SpreadsheetApp.openById(id); } catch (e) {} }
  ss = SpreadsheetApp.create('بيانات — من القرار إلى الأثر');
  P.setProperty('SSID', ss.getId());
  return ss;
}
/* يُرجع الورقة، وإن لم تكن موجودة يُجري الإعداد تلقائياً (لا حاجة لتشغيل setup يدوياً) */
function sheet_(n) {
  let sh = ss_().getSheetByName(n);
  if (!sh || sh.getLastRow() === 0) { setupInner_(); sh = ss_().getSheetByName(n); }
  return sh;
}
const uid_ = () => 'x' + Utilities.getUuid().replace(/-/g, '').slice(0, 9); // حرف في البداية حتى لا يحوّله Sheets إلى رقم
const now_ = () => new Date().toISOString();
function rows_(name) {
  const sh = sheet_(name), v = sh.getDataRange().getValues(); v.shift();
  return v.map((r, i) => ({ r, row: i + 2 }));
}
let settingsMemo_ = null;
function getSettings_() {
  if (settingsMemo_) return JSON.parse(JSON.stringify(settingsMemo_));
  const o = {};
  rows_(SH.SET).forEach(({ r }) => { let v = r[1]; try { if (/^[\[{]/.test(v)) v = JSON.parse(v); } catch (e) {} o[r[0]] = v; });
  settingsMemo_ = o; return JSON.parse(JSON.stringify(o));
}
function putSetting_(k, v) {
  const sh = sheet_(SH.SET), f = rows_(SH.SET).find(x => x.r[0] === k), val = typeof v === 'string' ? v : JSON.stringify(v);
  if (f) sh.getRange(f.row, 2).setValue(val); else sh.appendRow([k, val]);
  settingsMemo_ = null;
}
function newCode_() {
  const L = 'ABCDEFGHJKLMNPQRSTUVWXYZ';
  return L[Math.floor(Math.random()*24)] + L[Math.floor(Math.random()*24)] + '-' + Math.floor(1000 + Math.random() * 9000);
}
function schools_() { return rows_(SH.SCHOOLS).map(({ r, row }) => ({ id: String(r[0]), name: r[1], code: String(r[2]), active: r[3] !== false && r[3] !== 'لا', row })); }

/* ---------- الجلسات ---------- */
function newToken_(obj) { const t = Utilities.getUuid(); CacheService.getScriptCache().put('t_' + t, JSON.stringify(obj), 21600); return t; }
function sess_(token) {
  const v = token && CacheService.getScriptCache().get('t_' + token);
  if (!v) throw new Error('انتهت الجلسة، يرجى الدخول مجدداً');
  return JSON.parse(v);
}
function admin_(token) { const s = sess_(token); if (s.role !== 'admin') throw new Error('غير مصرح'); return s; }
function canTouch_(s, schoolId) { if (s.role !== 'admin' && s.schoolId !== schoolId) throw new Error('غير مصرح'); }
function withLock_(fn) { const l = LockService.getScriptLock(); l.waitLock(20000); try { return fn(); } finally { l.releaseLock(); } }

/* ---------- تحويل القرارات ---------- */
function decisions_() { return rows_(SH.DEC).map(({ r, row }) => Object.assign(JSON.parse(r[12] || '{}'), { id: String(r[0]), schoolId: String(r[1]), _row: row })); }
function evidence_() { return rows_(SH.EV).map(({ r, row }) => Object.assign(JSON.parse(r[9] || '{}'), { id: String(r[0]), decisionId: String(r[1]), schoolId: String(r[2]), _row: row })); }
const clean_ = o => { const c = Object.assign({}, o); delete c._row; return c; };
function decRow_(d) {
  const sc = schools_().find(s => s.id === d.schoolId) || {};
  const has = d.pre !== '' && d.pre != null && d.post !== '' && d.post != null;
  return [d.id, d.schoolId, sc.name || '', d.title || '', d.type || '', d.stage || 0, has ? d.pre : '', has ? d.post : '', has ? d.post - d.pre : '',
    d.nominate ? 'نعم' : '', d.approved ? 'نعم' : '', d.updated, JSON.stringify(clean_(d))];
}

/* ======================= دوال الواجهة ======================= */
function getPublicSettings() { const s = getSettings_(); return { title: s.title, slogan: s.slogan, year: s.year, ticker: s.ticker || [], types: s.types || [] }; }
/* بيانات صفحة الدخول في طلب واحد، ومحفوظة مؤقتاً لتسريع فتح الموقع */
function getStart() {
  const C = CacheService.getScriptCache(), hit = C.get('start3');
  if (hit) return JSON.parse(hit);
  const out = { pub: getPublicSettings(), schools: listSchools(), v: SERVER_VERSION };
  C.put('start3', JSON.stringify(out), 21600);
  return out;
}
function clearStart_() { CacheService.getScriptCache().remove('start3'); }
function listSchools() { ensureSchools_(); return schools_().filter(s => s.active).map(s => ({ id: s.id, name: s.name })); }
/* تُضاف مدارس الفريق تلقائياً إن نقص منها شيء (دون الحاجة لتشغيل addSchools يدوياً) */
function ensureSchools_() {
  const have = new Set(schools_().map(s => String(s.name).trim()));
  if (SCHOOL_LIST.some(([n]) => !have.has(n))) addSchools();
}

/* الأرقام العربية (٠١٢…) تُقبل كأرقام إنجليزية */
const enDigits_ = v => String(v == null ? '' : v).replace(/[\u0660-\u0669]/g, ch => ch.charCodeAt(0) - 0x660).replace(/[\u06F0-\u06F9]/g, ch => ch.charCodeAt(0) - 0x6F0);
function schoolLogin(id, code) {
  const s = schools_().find(x => x.id === String(id) && x.active);
  if (!s || enDigits_(code).trim().toUpperCase() !== enDigits_(s.code).trim().toUpperCase()) throw new Error('الرمز غير صحيح');
  return { token: newToken_({ role: 'school', schoolId: s.id }), school: { id: s.id, name: s.name } };
}
function adminLogin(code) {
  if (enDigits_(code).trim() !== enDigits_(getSettings_().adminCode).trim()) throw new Error('رمز المشرفة غير صحيح');
  return { token: newToken_({ role: 'admin' }) };
}

function getSchoolData(token) {
  const { schoolId } = sess_(token), s = schools_().find(x => x.id === schoolId);
  return {
    school: { id: s.id, name: s.name },
    decisions: decisions_().filter(d => d.schoolId === schoolId).map(clean_),
    evidence: evidence_().filter(e => e.schoolId === schoolId).map(clean_)
  };
}

function saveDecision(token, d) {
  const s = sess_(token);
  return withLock_(() => {
    const sh = sheet_(SH.DEC), old = d.id && decisions_().find(x => x.id === d.id);
    if (old) {
      canTouch_(s, old.schoolId);
      d.schoolId = old.schoolId;
      if (s.role === 'school') { d.approved = old.approved; d.supFeedback = old.supFeedback; d.supNote = old.supNote; } // حقول المشرفة لا تعدّلها المدرسة
      d.created = old.created; d.updated = now_();
      sh.getRange(old._row, 1, 1, 13).setValues([decRow_(d)]);
    } else {
      if (s.role !== 'school') throw new Error('الإضافة من حساب المدرسة');
      d.id = uid_(); d.schoolId = s.schoolId; d.created = d.updated = now_(); d.approved = false; d.supFeedback = ''; d.supNote = '';
      sh.appendRow(decRow_(d));
    }
    return d;
  });
}

function deleteDecision(token, id) {
  const s = sess_(token);
  return withLock_(() => {
    const d = decisions_().find(x => x.id === id); if (!d) return true;
    canTouch_(s, d.schoolId);
    evidence_().filter(e => e.decisionId === id).reverse().forEach(e => { trashFile_(e.fileId); sheet_(SH.EV).deleteRow(e._row); });
    sheet_(SH.DEC).deleteRow(d._row);
    return true;
  });
}

function schoolFolder_(schoolId) {
  const root = DriveApp.getFolderById(getSettings_().folderId);
  const it = root.getFoldersByName(schoolId);
  return it.hasNext() ? it.next() : root.createFolder(schoolId);
}
function trashFile_(id) { if (id) try { DriveApp.getFileById(id).setTrashed(true); } catch (e) {} }

function addEvidence(token, e) {
  const s = sess_(token);
  const d = decisions_().find(x => x.id === e.decisionId);
  if (!d) throw new Error('احفظي القرار أولاً');
  canTouch_(s, d.schoolId);
  const ev = { id: uid_(), by: s.role, decisionId: d.id, schoolId: d.schoolId, stage: +e.stage, title: e.title, kind: e.kind, url: e.url || '', fileName: e.fileName || '', note: e.note || '', date: now_().slice(0, 10) };
  if (e.fileData) {
    const blob = Utilities.newBlob(Utilities.base64Decode(e.fileData), e.mime, e.fileName);
    const f = schoolFolder_(d.schoolId).createFile(blob);
    f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); // للعرض بالرابط فقط
    ev.fileId = f.getId(); ev.url = f.getUrl();
    if (/^image\//.test(e.mime)) ev.thumb = 'https://drive.google.com/thumbnail?id=' + f.getId() + '&sz=w400';
  }
  const sc = schools_().find(x => x.id === d.schoolId) || {};
  withLock_(() => sheet_(SH.EV).appendRow([ev.id, ev.decisionId, ev.schoolId, sc.name || '', STAGE_NAMES[ev.stage - 1], ev.title, ev.kind, ev.url, ev.date, JSON.stringify(ev)]));
  return ev;
}

function deleteEvidence(token, id) {
  const s = sess_(token);
  return withLock_(() => {
    const e = evidence_().find(x => x.id === id); if (!e) return true;
    canTouch_(s, e.schoolId); if (s.role === 'school' && e.by === 'admin') throw new Error('لا يمكن حذف ما أضافته المشرفة'); trashFile_(e.fileId); sheet_(SH.EV).deleteRow(e._row); return true;
  });
}

/* ======================= المشرفة ======================= */
function getAdminData(token) {
  admin_(token);
  const st = getSettings_(); delete st.folderId;
  return { settings: st, schools: schools_().map(s => ({ id: s.id, name: s.name, code: s.code, active: s.active })), decisions: decisions_().map(clean_), evidence: evidence_().map(clean_) };
}
function adminReview(token, id, r) {
  admin_(token);
  return withLock_(() => {
    const d = decisions_().find(x => x.id === id);
    d.supFeedback = r.supFeedback || ''; d.approved = !!r.approved; d.supNote = r.supNote || ''; d.updated = now_();
    sheet_(SH.DEC).getRange(d._row, 1, 1, 13).setValues([decRow_(d)]);
    return clean_(d);
  });
}
function adminSaveSchool(token, s) {
  admin_(token);
  withLock_(() => {
    const sh = sheet_(SH.SCHOOLS);
    if (s.id) { const x = schools_().find(y => y.id === s.id); sh.getRange(x.row, 2, 1, 3).setValues([[s.name, x.code, s.active !== false]]); }
    else sh.appendRow([uid_(), s.name, newCode_(), true]);
  });
  clearStart_();
  return getAdminData(token).schools;
}
/** رفع قائمة مدارس دفعة واحدة (الأسماء تُقرأ من Excel / PDF في المتصفح) */
function adminImportSchools(token, list) {
  admin_(token);
  let added = 0;
  withLock_(() => {
    const have = new Set(schools_().map(s => String(s.name).trim())), rows = [];
    (list || []).forEach(x => {
      const nm = String(x.name || '').trim();
      if (!nm || have.has(nm)) return;
      have.add(nm); rows.push([uid_(), nm, String(x.code || '').trim() || newCode_(), true]);
    });
    if (rows.length) sheet_(SH.SCHOOLS).getRange(sheet_(SH.SCHOOLS).getLastRow() + 1, 1, rows.length, 4).setValues(rows);
    added = rows.length;
  });
  clearStart_();
  return { added: added, schools: getAdminData(token).schools };
}
function adminNewCode(token, id) {
  admin_(token);
  const x = schools_().find(y => y.id === id), c = newCode_();
  sheet_(SH.SCHOOLS).getRange(x.row, 3).setValue(c);
  return c;
}
function adminSaveSettings(token, s) {
  admin_(token);
  ['title', 'slogan', 'year', 'adminCode'].forEach(k => s[k] != null && putSetting_(k, String(s[k])));
  ['types', 'ticker'].forEach(k => s[k] && putSetting_(k, s[k]));
  clearStart_();
  const st = getSettings_(); delete st.folderId; return st;
}
