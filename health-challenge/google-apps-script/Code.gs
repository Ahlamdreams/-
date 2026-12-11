/**
 * تحدّي الوعي الصحي — خادم Google Apps Script
 * يعرض صفحة المسابقة، ويربط الأجهزة المفتوحة على الرابط نفسه لتظهر الشاشة نفسها عليها.
 * لا يحفظ أي بيانات دائمة: الحالة المشتركة مؤقتة في ذاكرة Apps Script (CacheService).
 */
function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('تحدّي الوعي الصحي')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function clean_(v, n) { return String(v || '').replace(/[^A-Za-z0-9_-]/g, '').slice(0, n) || 'main'; }

/** كل جهاز يستدعيها كل ثانية تقريباً: يسجّل وجوده، ويرسل حالته إذا تغيّرت، ويستلم حالة الأجهزة الأخرى. */
function sync(game, me, pres) {
  game = clean_(game, 30); me = clean_(me, 24);
  var c = CacheService.getScriptCache(), P = 'hc_' + game + '_';
  c.put(P + 'hb_' + me, '1', 25);
  if (pres !== null && pres !== undefined) {
    pres = String(pres);
    if (pres.length > 20000) throw new Error('too large');
    c.put(P + 'pr_' + me, pres, 21600);
  }
  var ix = JSON.parse(c.get(P + 'ix') || '[]');
  if (ix.indexOf(me) < 0) {
    var lock = LockService.getScriptLock();
    lock.waitLock(8000);
    try {
      ix = JSON.parse(c.get(P + 'ix') || '[]');
      if (ix.indexOf(me) < 0) ix.push(me);
      var hb = c.getAll(ix.map(function (id) { return P + 'hb_' + id; }));
      ix = ix.filter(function (id) { return id === me || hb[P + 'hb_' + id]; });
      c.put(P + 'ix', JSON.stringify(ix), 21600);
    } finally { lock.releaseLock(); }
  }
  var keys = [];
  ix.forEach(function (id) { keys.push(P + 'hb_' + id, P + 'pr_' + id); });
  var all = c.getAll(keys), out = {};
  ix.forEach(function (id) { if (all[P + 'hb_' + id]) out[id] = all[P + 'pr_' + id] || '{}'; });
  return JSON.stringify(out);
}

/** عند إغلاق الصفحة: يُزال الجهاز من القائمة فوراً. */
function leave(game, me) {
  game = clean_(game, 30); me = clean_(me, 24);
  CacheService.getScriptCache().remove('hc_' + game + '_hb_' + me);
}
