/* توزيع المراقبة — يعمل بالكامل في المتصفح بدون إنترنت. البيانات ت\u064Fحفظ في localStorage. */
'use strict';

/* ============================ أدوات عامة ============================ */
const $ = s => document.querySelector(s);
const $$ = s => [...document.querySelectorAll(s)];
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const uid = () => Math.random().toString(36).slice(2, 9);
const DAYS = ['الأحد', 'الاثنين', 'الثلاثاء', 'الأربعاء', 'الخميس', 'الجمعة', 'السبت'];
const toast = (msg, ms = 2600) => { const t = $('#toast'); t.textContent = msg; t.classList.add('show'); clearTimeout(toast.h); toast.h = setTimeout(() => t.classList.remove('show'), ms); };
const shuffle = a => { for (let i = a.length - 1; i > 0; i--) { const j = Math.floor(Math.random() * (i + 1)); [a[i], a[j]] = [a[j], a[i]]; } return a; };

const toLatinDigits = s => String(s ?? '').replace(/[٠-٩]/g, d => '٠١٢٣٤٥٦٧٨٩'.indexOf(d)).replace(/[۰-۹]/g, d => '۰۱۲۳۴۵۶۷۸۹'.indexOf(d));
/* تطبيع عربي للمقارنة */
function norm(s) {
  return toLatinDigits(s).toLowerCase()
    .replace(/[\u064B-\u065F\u0670ـ]/g, '')
    .replace(/[أإآٱ]/g, 'ا').replace(/ة/g, 'ه').replace(/ى/g, 'ي').replace(/ؤ/g, 'و').replace(/ئ/g, 'ي')
    .replace(/[^\p{L}\p{N}\s]/gu, ' ').replace(/\s+/g, ' ').trim();
}
const normName = s => norm(stripTitle(s));

/* ---- التواريخ (نخزنها كنص YYYY-MM-DD) ---- */
const pad = n => String(n).padStart(2, '0');
const ymd = d => `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
const parseYMD = s => { const [y, m, d] = s.split('-').map(Number); return new Date(y, m - 1, d); };
const dayName = s => s ? DAYS[parseYMD(s).getDay()] : '';
const fmtDate = s => { if (!s) return ''; const [y, m, d] = s.split('-'); return `${+d}/${+m}/${y}`; };
function toYMD(v) {
  if (v == null || v === '') return '';
  if (v instanceof Date && !isNaN(v)) return ymd(new Date(v.getTime() + 12 * 3600e3));
  if (typeof v === 'number' && v > 30000 && v < 80000) { const d = new Date(Math.round((v - 25569) * 864e5)); return `${d.getUTCFullYear()}-${pad(d.getUTCMonth() + 1)}-${pad(d.getUTCDate())}`; }
  const s = toLatinDigits(v).trim();
  let m;
  if ((m = s.match(/(\d{4})[\/\-.](\d{1,2})[\/\-.](\d{1,2})/))) return `${m[1]}-${pad(m[2])}-${pad(m[3])}`;
  if ((m = s.match(/(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{2,4})/))) { let y = +m[3]; if (y < 100) y += 2000; return `${y}-${pad(m[2])}-${pad(m[1])}`; }
  return '';
}
const addDays = (s, n) => { const d = parseYMD(s); d.setDate(d.getDate() + n); return ymd(d); };

/* ============================ الحالة ============================ */
const KEY = 'exam-proctoring-v1';
const defaults = () => ({
  settings: {
    school: '', title: '', manager: '', banner: '',
    halls: Array.from({ length: 10 }, (_, i) => ({ name: 'قاعة ' + (i + 1), per: 2 })), perHall: 2,
    blockSame: true, blockNext: true, avoidExtra: 1, maxPer: 0, onePerDay: true, floorCounts: true, floorAuto: 0,
    weekend: [5, 6],
    blockMore: 1, freeAfter: true, skillOn: true, skillExtra: 1, subjQuota: {}, skillSubj: {}, classes: [],
  },
  teachers: [], exams: [], days: {}, excuses: {}, plan: null, correction: {},
});
let S = load();
function load() {
  try { const d = JSON.parse(localStorage.getItem(KEY)); if (d) { const def = defaults(); return { ...def, ...d, settings: { ...def.settings, ...d.settings } }; } } catch (e) { console.warn(e); }
  return defaults();
}
let saveTimer;
/* عند التشغيل من Google Apps Script ت\u064Fحفظ البيانات أيضا\u064B في ملف على Google Drive */
const GAS = typeof google !== 'undefined' && google.script && google.script.run;
let cloudTimer;
function cloudStatus(t) { const el = $('#cloud'); if (el) el.textContent = t; }
function save() {
  clearTimeout(saveTimer);
  saveTimer = setTimeout(() => { saveTimer = null; try { localStorage.setItem(KEY, JSON.stringify(S)); } catch (e) { if (!GAS) toast('⚠\uFE0F تعذ\u0651ر الحفظ: ' + e.message); } }, 200);
  if (GAS) {
    cloudStatus('⏳ جاري الحفظ…'); clearTimeout(cloudTimer);
    cloudTimer = setTimeout(() => (cloudTimer = null, google.script.run)
      .withSuccessHandler(() => cloudStatus('☁\uFE0F محفوظ في Google Drive'))
      .withFailureHandler(e => { cloudStatus('⚠\uFE0F لم ي\u064Fحفظ'); toast('⚠\uFE0F تعذ\u0651ر الحفظ في Google: ' + (e.message || e), 5000); })
      .saveData(JSON.stringify(S)), 1500);
  }
}
/* عند إغلاق الصفحة أو إخفائها: حفظ فوري لأي تعديل لم ي\u064Fحفظ بعد */
function flushSave() {
  if (saveTimer) { clearTimeout(saveTimer); saveTimer = null; try { localStorage.setItem(KEY, JSON.stringify(S)); } catch (e) { } }
  if (GAS && cloudTimer) { clearTimeout(cloudTimer); cloudTimer = null; google.script.run.withSuccessHandler(() => cloudStatus('☁\uFE0F محفوظ في Google Drive')).saveData(JSON.stringify(S)); }
}
addEventListener('pagehide', flushSave);
document.addEventListener('visibilitychange', () => { if (document.visibilityState === 'hidden') flushSave(); });
function cloudLoad() {
  cloudStatus('⏳ جاري تحميل البيانات…');
  google.script.run
    .withSuccessHandler(txt => {
      try { const d = txt && JSON.parse(txt); if (d && d.settings) { const def = defaults(); S = { ...def, ...d, settings: { ...def.settings, ...d.settings } }; } } catch (e) { console.warn(e); }
      cloudStatus('☁\uFE0F محفوظ في Google Drive'); renderSettings();
      const act = $('#tabs button.active'); if (act) renderTab(act.dataset.tab);
    })
    .withFailureHandler(e => { cloudStatus('⚠\uFE0F تعذ\u0651ر التحميل'); toast('⚠\uFE0F تعذ\u0651ر تحميل البيانات من Google: ' + (e.message || e), 6000); })
    .loadData();
}
const teacherById = id => S.teachers.find(t => t.id === id);

/* ============================ التبويبات ============================ */
$('#tabs').addEventListener('click', e => {
  const b = e.target.closest('button'); if (!b) return;
  $$('#tabs button').forEach(x => x.classList.toggle('active', x === b));
  $$('.tab').forEach(x => x.classList.toggle('active', x.id === 'tab-' + b.dataset.tab));
  renderTab(b.dataset.tab);
});
function renderTab(t) {
  ({ settings: renderSettings, teachers: renderTeachers, exams: renderExams, excuses: renderExcuses, plan: renderPlan, board: renderBoard, correct: renderCorrection, backup: () => { } })[t]?.();
}
function renderHeader() { $('#schoolLine').textContent = [S.settings.school, S.settings.title].filter(Boolean).join(' — ') || 'جدول مراقبة الامتحانات — بسهولة وعدالة'; }

/* ============================ الإعدادات ============================ */
function renderSettings() {
  const s = S.settings;
  $('#s_school').value = s.school; $('#s_title').value = s.title; $('#s_manager').value = s.manager; renderBanner();
  $('#s_hallsCount').value = s.halls.length; $('#s_perHall').value = s.perHall;
  $('#s_blockSame').checked = s.blockSame; $('#s_blockNext').checked = s.blockNext; $('#s_freeAfter').checked = s.freeAfter; $('#s_avoidExtra').value = s.avoidExtra; $('#s_blockMore').value = s.blockMore;
  $('#s_maxPer').value = s.maxPer; $('#s_onePerDay').checked = s.onePerDay; $('#s_floorCounts').checked = s.floorCounts; $('#s_floorAuto').value = s.floorAuto;
  renderClasses();
  $('#hallsList').innerHTML = s.halls.map((h, i) => `<div class="hall"><input data-hn="${i}" value="${esc(h.name)}">${h.cls ? `<span class="hcls">${esc(h.cls)}</span>` : ''}<select data-hp="${i}"><option value="1"${h.per == 1 ? ' selected' : ''}>1</option><option value="2"${h.per == 2 ? ' selected' : ''}>2</option></select></div>`).join('');
  renderSubjQuota(); renderDayPer();
  $('#weekendBox').innerHTML = DAYS.map((d, i) => `<label><input type="checkbox" data-wk="${i}"${s.weekend.includes(i) ? ' checked' : ''}> ${d}</label>`).join('');
  renderHeader();
}
const bindVal = (id, key, fn = v => v) => $(id).addEventListener('input', e => { S.settings[key] = fn(e.target.type === 'checkbox' ? e.target.checked : e.target.value); save(); renderHeader(); });
bindVal('#s_school', 'school'); bindVal('#s_title', 'title'); bindVal('#s_manager', 'manager');
function renderBanner() { const b = S.settings.banner; $('#bannerPrev').innerHTML = b ? `<img src="${b}" alt="الديباجة">` : '<span class="hint">لا توجد صورة — ستظهر بدلها أسماء المدرسة والعنوان.</span>'; $('#bannerDel').hidden = !b; }
$('#s_banner').addEventListener('change', async e => {
  const f = e.target.files[0]; e.target.value = ''; if (!f) return;
  const img = new Image(), url = URL.createObjectURL(f);
  img.onload = () => {
    const sc = Math.min(1, 1600 / img.width), cv = document.createElement('canvas');
    cv.width = Math.round(img.width * sc); cv.height = Math.round(img.height * sc);
    const g = cv.getContext('2d'); g.fillStyle = '#fff'; g.fillRect(0, 0, cv.width, cv.height); g.drawImage(img, 0, 0, cv.width, cv.height);
    S.settings.banner = cv.toDataURL('image/jpeg', 0.85); URL.revokeObjectURL(url); save(); renderBanner(); toast('✅ ستظهر الديباجة أعلى كل صفحة مطبوعة');
  };
  img.onerror = () => toast('⚠\uFE0F لم أستطع فتح الصورة'); img.src = url;
});
$('#bannerDel').onclick = () => { delete S.settings.banner; save(); renderBanner(); };
['blockSame', 'blockNext', 'onePerDay', 'floorCounts', 'freeAfter'].forEach(k => bindVal('#s_' + k, k));
bindVal('#s_avoidExtra', 'avoidExtra', Number); bindVal('#s_blockMore', 'blockMore', Number); bindVal('#s_maxPer', 'maxPer', Number); bindVal('#s_floorAuto', 'floorAuto', v => Math.max(0, +v || 0));
$('#s_hallsCount').addEventListener('change', e => {
  const n = Math.max(1, Math.min(80, +e.target.value || 1)), h = S.settings.halls;
  while (h.length < n) h.push({ name: 'قاعة ' + (h.length + 1), per: S.settings.perHall });
  h.length = n; save(); renderSettings();
});
/* الصفوف والفصول ← قاعات مرتبة: قاعة 1 خامس 1، قاعة 2 خامس 2 … ثم السادس */
function renderClasses() {
  const c = S.settings.classes || [];
  $('#clsList').innerHTML = c.map((r, i) => `<div class="clsrow"><input data-cg="${i}" value="${esc(r.g)}" list="gradeList" placeholder="الصف (مثل: خامس)"><label class="chk">عدد الفصول <input type="number" data-cc="${i}" min="1" max="30" value="${esc(r.n)}" style="width:70px"></label><button class="x" data-cdel="${i}" title="حذف">✖</button></div>`).join('')
    || '<p class="hint">لم ت\u064Fض\u064Eف صفوف بعد — القاعات بأسماء عامة.</p>';
  $('#clsTotal').textContent = c.length ? `المجموع: ${c.reduce((a, r) => a + (+r.n || 0), 0)} فصلا\u064B = ${c.reduce((a, r) => a + (+r.n || 0), 0)} قاعة` : '';
}
function buildHallsFromClasses() {
  const s = S.settings, old = s.halls, out = [];
  (s.classes || []).forEach(r => { for (let i = 1; i <= (+r.n || 0); i++) { const k = out.length; out.push({ name: 'قاعة ' + (k + 1), per: +r.per || old[k]?.per || s.perHall, cls: `${r.g.trim()} ${i}`, g: r.g.trim() }); } });
  if (out.length) { s.halls = out; S.plan = null; }
  save(); renderSettings();
}
$('#clsAdd').onclick = () => { const c = S.settings.classes ||= []; const nx = { 0: 'خامس', 1: 'سادس', 2: 'سابع', 3: 'ثامن', 4: 'تاسع', 5: 'عاشر' }[c.length] || ''; c.push({ g: nx, n: 6 }); buildHallsFromClasses(); };
$('#clsList').addEventListener('change', e => {
  const t = e.target, c = S.settings.classes;
  if (t.dataset.cg !== undefined) c[+t.dataset.cg].g = t.value.trim();
  else if (t.dataset.cc !== undefined) c[+t.dataset.cc].n = Math.max(1, Math.min(30, +t.value || 1));
  else if (t.dataset.cp !== undefined) { const r = c[+t.dataset.cp]; r.per = +t.value; S.settings.halls.forEach(h => { if (h.g === r.g.trim()) h.per = r.per; }); save(); renderSettings(); return; }
  else return;
  buildHallsFromClasses();
});
$('#clsList').addEventListener('click', e => { const b = e.target.closest('[data-cdel]'); if (!b) return; S.settings.classes.splice(+b.dataset.cdel, 1); buildHallsFromClasses(); });
const hallLabel = h => h ? (h.cls ? `${h.name} — ${h.cls}` : h.name) : '';
$('#s_perHall').addEventListener('change', e => { S.settings.perHall = +e.target.value; S.settings.halls.forEach(h => h.per = S.settings.perHall); save(); renderSettings(); });
$('#hallsList').addEventListener('input', e => {
  const t = e.target;
  if (t.dataset.hn) S.settings.halls[t.dataset.hn].name = t.value;
  if (t.dataset.hp) S.settings.halls[t.dataset.hp].per = +t.value;
  save();
});
$('#weekendBox').addEventListener('change', e => { S.settings.weekend = $$('[data-wk]').filter(x => x.checked).map(x => +x.dataset.wk); save(); });

/* ============================ المواد والصفوف ============================ */
function subjTokens(s) {
  const stop = new Set(['لغه', 'ماده', 'تربيه', 'مقرر', 'و']);
  return norm(s).split(' ').map(w => w.replace(/^(وال|بال|لل|ال)(?=..)/, '').replace(/يه$/, 'ي').replace(/ه$/, ''))
    .filter(w => w && !stop.has(w));
}
const splitList = s => String(s || '').split(/[,،\/+\n؛;]|\s-\s/).map(x => x.trim()).filter(Boolean);
function subjectMatch(teacherSubj, examSubj) {
  const e = subjTokens(examSubj); if (!e.length) return false;
  return splitList(teacherSubj).some(ts => {
    const t = subjTokens(ts); if (!t.length) return false;
    return t.every(w => e.includes(w)) || e.every(w => t.includes(w));
  });
}
const ORD = [['حادي عشر', 11], ['ثاني عشر', 12], ['اول', 1], ['ثاني', 2], ['ثالث', 3], ['رابع', 4], ['خامس', 5], ['سادس', 6], ['سابع', 7], ['ثامن', 8], ['تاسع', 9], ['عاشر', 10]];
function gradeNum(g) {
  const s = norm(g); if (!s) return null;
  const m = s.match(/\d+/); if (m) return +m[0];
  for (const [w, n] of ORD) if (s.includes(w)) return n;
  return null;
}
function gradeMatch(teacherGrades, examGrade) {
  const list = splitList(teacherGrades).concat(String(teacherGrades || '').match(/\d+/g) || []).map(gradeNum).filter(x => x != null);
  if (!list.length) return true;
  const g = gradeNum(examGrade); if (g == null) return true;
  return list.includes(g);
}

/* ============================ المعلمات ============================ */
function renderTeachers() {
  $('#tCount').textContent = S.teachers.length;
  $('#tTable').innerHTML = `<tr><th class="num">#</th><th>الاسم</th><th>المادة</th><th>الصفوف (اختياري)</th><th>مستثناة من المراقبة</th><th title="اتركيها فارغة للتوزيع التلقائي المتساوي">أيام مراقبة مخصصة</th><th>ملاحظات</th><th></th></tr>` +
    S.teachers.map((t, i) => `<tr data-id="${t.id}"><td class="num">${i + 1}</td>
      <td><input data-f="name" value="${esc(t.name)}"></td>
      <td><input data-f="subject" value="${esc(t.subject)}" list="subjList"></td>
      <td><input data-f="grades" value="${esc(t.grades)}" placeholder="مثل: 10، 11"></td>
      <td style="text-align:center"><input type="checkbox" data-f="exempt"${t.exempt ? ' checked' : ''}></td>
      <td><input type="number" min="0" max="30" data-f="quota" value="${esc(t.quota ?? '')}" placeholder="تلقائي" style="width:80px"></td>
      <td><input data-f="notes" value="${esc(t.notes)}"></td>
      <td><button class="x" data-del title="حذف">✖</button></td></tr>`).join('') +
    `<datalist id="subjList">${[...new Set(S.exams.map(e => e.subject).concat(S.teachers.map(t => t.subject)).filter(Boolean))].map(s => `<option value="${esc(s)}">`).join('')}</datalist>`;
}
$('#tTable').addEventListener('input', e => {
  const tr = e.target.closest('tr[data-id]'); if (!tr) return;
  const t = teacherById(tr.dataset.id), f = e.target.dataset.f;
  t[f] = e.target.type === 'checkbox' ? e.target.checked : e.target.value; save();
});
$('#tTable').addEventListener('click', e => {
  if (!e.target.closest('[data-del]')) return;
  const id = e.target.closest('tr').dataset.id;
  S.teachers = S.teachers.filter(t => t.id !== id); delete S.excuses[id]; save(); renderTeachers();
});
$('#tAdd').onclick = () => { S.teachers.push({ id: uid(), name: '', subject: '', grades: '', exempt: false, notes: '' }); save(); renderTeachers(); $('#tTable tr:last-child input').focus(); };
$('#tClear').onclick = () => { if (confirm('حذف كل المعلمات؟')) { S.teachers = []; S.excuses = {}; save(); renderTeachers(); } };
$('#tTemplate').onclick = () => {
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['اسم المعلمة', 'المادة', 'الصفوف'], ['فاطمة سالم الحارثية', 'رياضيات', '10، 11'], ['مريم علي البلوشية', 'لغة عربية', '']]), 'المعلمات');
  XLSX.writeFile(wb, 'نموذج-المعلمات.xlsx');
};

/* ---- استخراج الأسماء من الملفات ---- */
const SUBJ_RE = /رياض|عربي|لغه|انجليز|english|علوم|اسلام|قران|تربيه|اجتماع|دراسات|فنون|فني|موسيق|حاسوب|حاسب|تقنيه|مهارات|فيزياء|كيمياء|احياء|جغراف|تاريخ|حياتيه|رياده|math|science|بدنيه|هذا وطني|توجيه|اقتصاد|فلسف|علم نفس/;
const STOP_RE = /الصف|صف |حصه|الحصه|فسحه|فتره|الفتره|جدول|مدرسه|المدرسه|الماده|ماده|الشعبه|شعبه|اليوم|الاحد|الاثنين|الثلاثاء|الاربعاء|الخميس|الجمعه|السبت|عشر|العاشر|التاسع|الثامن|السابع|السادس|الخامس|الرابع|الثالث|الثاني|الاول|المجموع|الاجمالي|نصاب|عدد|توقيع|ملاحظات|الاسم|المعلمه|المعلمات|المعلم|الاستاذه|وزاره|محافظه|مديريه|العام الدراسي|الفصل|التاريخ|المشرفه|المديره|مساعد|اخصائي|مختبر|مصادر|ساحه|قاعه|مكتب|نشاط|طابور|انصراف|مناوبه|احتياط|اختبار|امتحان|شعار|برنامج|رقم|الوقت|من |الى /;
function stripTitle(s) { return String(s ?? '').replace(/^\s*(أ\s*[\.\/]|ا\s*[\.\/]|الأستاذة|الاستاذة|الأستاذ|الاستاذ|المعلمة|المعلم|أستاذة|استاذة|م\s*\/|د\s*\.)\s*/, '').trim(); }
function looksLikeName(raw) {
  const s = stripTitle(raw);
  if (!s || s.length < 5 || s.length > 45 || /[0-9٠-٩]/.test(s) || /[a-z]/i.test(s)) return false;
  if (!/^[\u0600-ۿ\s'ـ]+$/.test(s)) return false;
  const n = norm(s), words = n.split(' ');
  if (words.length < 2 || words.length > 6 || words.some(w => w.length < 2 && w !== 'بن')) return false;
  if (SUBJ_RE.test(n) || STOP_RE.test(' ' + n + ' ')) return false;
  return true;
}
function guessSubject(txt) { const t = toLatinDigits(txt).replace(/[0-9]+\s*[\/\\-]?\s*[0-9]*/g, '').replace(/\s+/g, ' ').trim(), n = norm(t); return SUBJ_RE.test(n) && n.split(' ').length <= 4 ? t : ''; }

/* يقرأ أي ملف ويعيد قائمة أوراق: [{name, aoa}] */
async function readAny(file) {
  const buf = new Uint8Array(await file.arrayBuffer()), ext = file.name.split('.').pop().toLowerCase();
  if (ext === 'pdf' || (buf[0] === 0x25 && buf[1] === 0x50)) return await readPDF(buf);
  if (ext === 'docx') return readDocx(buf);
  if (/^(png|jpe?g|webp|bmp|gif|tiff?)$/.test(ext) || (file.type || '').startsWith('image/')) {
    const url = URL.createObjectURL(file);
    try {
      const img = await new Promise((ok, fail) => { const i = new Image(); i.onload = () => ok(i); i.onerror = () => fail(new Error('تعذ\u0651ر فتح الصورة. جر\u0651بي صورة PNG أو JPG')); i.src = url; });
      // تكبير الصور الصغيرة يحس\u0651ن القراءة
      const k = Math.max(1, Math.min(3, 2400 / Math.max(img.width, img.height)));
      const cv = document.createElement('canvas'); cv.width = img.width * k; cv.height = img.height * k;
      const g = cv.getContext('2d'); g.fillStyle = '#fff'; g.fillRect(0, 0, cv.width, cv.height); g.drawImage(img, 0, 0, cv.width, cv.height);
      return [await ocrToSheet(cv)];
    } finally { URL.revokeObjectURL(url); }
  }
  if (['xlsx', 'xls', 'ods', 'xlsm'].includes(ext) || (buf[0] === 0x50 && buf[1] === 0x4B) || (buf[0] === 0xD0 && buf[1] === 0xCF)) {
    const wb = XLSX.read(buf, { type: 'array', cellDates: true });
    return wb.SheetNames.map(name => ({ name, aoa: XLSX.utils.sheet_to_json(wb.Sheets[name], { header: 1, raw: true, defval: '' }) }));
  }
  return [{ name: '', aoa: parseText(new TextDecoder('utf-8').decode(buf)) }];
}
function parseText(text) {
  text = text.replace(/^\uFEFF/, '');
  const first = text.split('\n')[0];
  const sep = first.includes('\t') ? '\t' : (first.split(';').length > first.split(',').length ? ';' : ',');
  const rows = []; let row = [], cell = '', q = false;
  for (let i = 0; i < text.length; i++) {
    const c = text[i];
    if (q) { if (c === '"') { if (text[i + 1] === '"') { cell += '"'; i++; } else q = false; } else cell += c; }
    else if (c === '"' && !cell) q = true;
    else if (c === sep) { row.push(cell); cell = ''; }
    else if (c === '\n') { row.push(cell); rows.push(row); row = []; cell = ''; }
    else if (c !== '\r') cell += c;
  }
  if (cell || row.length) { row.push(cell); rows.push(row); }
  return rows;
}
async function readPDF(buf) {
  if (!window.pdfjsLib) throw new Error('مكتبة PDF غير محم\u0651لة');
  pdfjsLib.GlobalWorkerOptions.workerSrc = window.PDF_WORKER || 'lib/pdf.worker.min.js';
  const pdf = await pdfjsLib.getDocument({ data: buf, isEvalSupported: false }).promise;
  const aoa = [], boxes = [], pos = []; // boxes: كل خانة نص مع موقعها في الصفحة
  for (let p = 1; p <= pdf.numPages; p++) {
    const page = await pdf.getPage(p), H = page.view[3] - page.view[1];
    const tc = await page.getTextContent();
    const lines = {};
    tc.items.forEach(it => { if (!it.str.trim()) return; const y = Math.round(it.transform[5] / 3); (lines[y] = lines[y] || []).push(it); });
    Object.keys(lines).sort((a, b) => b - a).forEach(y => {
      const items = lines[y].sort((a, b) => b.transform[4] - a.transform[4]);
      // العناصر مرتبة من اليمين لليسار؛ الفجوة الصغيرة = نفس الكلمة، المتوسطة = مسافة، الكبيرة = خانة جديدة
      const cells = []; let cur = null;
      items.forEach(it => {
        const x = it.transform[4], w = it.width || 0, fs = Math.abs(it.transform[0]) || 10;
        const gap = cur ? cur.left - (x + w) : Infinity;
        if (gap < fs * 1.2) { cur.text += (gap > fs * 0.18 ? ' ' : '') + it.str; cur.left = x; }
        else { cur = { text: it.str, left: x, right: x + w, y: it.transform[5], h: fs, page: p, top: (it.transform[5]) / H }; cells.push(cur); }
      });
      cells.forEach(c => { c.text = c.text.normalize('NFKC').replace(/\s+/g, ' ').trim(); boxes.push(c); });
      aoa.push(cells.map(c => c.text)); pos.push(cells);
    });
  }
  // PDF ممسوح ضوئيا\u064B (صور بدون نص) ← قراءة الصور بالتعرف الضوئي
  if (boxes.length < 5) {
    const out = { name: 'PDF', aoa: [], boxes: [], pos: [] };
    for (let p = 1; p <= Math.min(pdf.numPages, 6); p++) {
      const page = await pdf.getPage(p), vp = page.getViewport({ scale: 2.5 });
      const cv = document.createElement('canvas'); cv.width = vp.width; cv.height = vp.height;
      await page.render({ canvasContext: cv.getContext('2d'), viewport: vp }).promise;
      const r = await ocrToSheet(cv, `صفحة ${p} من ${Math.min(pdf.numPages, 6)}`, p);
      out.aoa.push(...r.aoa); out.boxes.push(...r.boxes); out.pos.push(...r.pos);
    }
    return [out];
  }
  return [{ name: 'PDF', aoa, boxes, pos }];
}

/* ============ قراءة الصور (التعرف الضوئي على الحروف) ============ */
const TESS = 'https://cdn.jsdelivr.net/npm/tesseract.js@5.1.1/dist/';
function loadScript(src) {
  return new Promise((ok, fail) => { const e = document.createElement('script'); e.src = src; e.onload = ok; e.onerror = () => fail(new Error('تعذ\u0651ر تحميل أداة قراءة الصور — تأكدي من الاتصال بالإنترنت')); document.head.appendChild(e); });
}
let ocrWorker = null;
async function getOcr(label) {
  if (!window.Tesseract) { toast('⏳ تحميل أداة قراءة الصور (مرة واحدة)…', 60000); await loadScript(TESS + 'tesseract.min.js'); }
  ocrWorker = ocrWorker || await Tesseract.createWorker(window.OCR_LANGS || ['ara'], 1, {
    workerPath: TESS + 'worker.min.js', corePath: 'https://cdn.jsdelivr.net/npm/tesseract.js-core@5.1.1',
    logger: m => { if (/load|initializ/.test(m.status)) toast('⏳ تجهيز قراءة الصور… ' + Math.round((m.progress || 0) * 100) + '%', 60000); },
  });
  return ocrWorker;
}
/* خطوط الجدول: صفوف/أعمدة فيها خط داكن طويل */
function findLines(dark, W, H, horiz) {
  const len = horiz ? W : H, cnt = horiz ? H : W, min = Math.max(40, len * 0.18), marks = [];
  for (let i = 0; i < cnt; i++) {
    let run = 0, gap = 0, max = 0;
    for (let j = 0; j < len; j++) {
      const d = horiz ? dark[i * W + j] : dark[j * W + i];
      if (d) { run += 1 + gap; gap = 0; } else if (run && gap < 3) gap++; else { max = Math.max(max, run); run = 0; gap = 0; }
    }
    marks.push(Math.max(max, run) >= min);
  }
  const lines = []; let st = -1;
  marks.forEach((m, i) => { if (m && st < 0) st = i; if ((!m || i === marks.length - 1) && st >= 0) { lines.push(Math.round((st + i) / 2)); st = -1; } });
  return lines;
}
/* قراءة جزء من الصورة بعد تكبيره (وتحويله لأبيض وأسود عند الحاجة) */
async function readCrop(w, cv, [x0, y0, x1, y1], targetH, bw) {
  const k = Math.max(1, targetH / (y1 - y0)), cc = document.createElement('canvas');
  cc.width = Math.round((x1 - x0) * k + 24); cc.height = Math.round((y1 - y0) * k + 24);
  const g = cc.getContext('2d'); g.fillStyle = '#fff'; g.fillRect(0, 0, cc.width, cc.height);
  g.imageSmoothingQuality = 'high'; g.drawImage(cv, x0, y0, x1 - x0, y1 - y0, 12, 12, (x1 - x0) * k, (y1 - y0) * k);
  if (bw) { const im = g.getImageData(0, 0, cc.width, cc.height), d = im.data; for (let i = 0; i < d.length; i += 4) { const v = d[i] * 0.3 + d[i + 1] * 0.59 + d[i + 2] * 0.11 < 140 ? 0 : 255; d[i] = d[i + 1] = d[i + 2] = v; } g.putImageData(im, 0, 0); }
  const { data } = await w.recognize(cc);
  return data.text.replace(/[|_\[\]{}]/g, ' ').normalize('NFKC').replace(/\s+/g, ' ').trim();
}
/* تعديل ميلان الصورة (تصوير بالجوال): نجرب زوايا ونختار التي تجعل السطور أفقية تماما\u064B */
function deskew(cv) {
  const k = Math.min(1, 800 / Math.max(cv.width, cv.height)), w = Math.round(cv.width * k), h = Math.round(cv.height * k);
  const sm = document.createElement('canvas'); sm.width = w; sm.height = h; sm.getContext('2d').drawImage(cv, 0, 0, w, h);
  const d = sm.getContext('2d').getImageData(0, 0, w, h).data, pts = [];
  for (let y = 0; y < h; y++) for (let x = 0; x < w; x++) { const i = (y * w + x) * 4; if (d[i] * 0.3 + d[i + 1] * 0.59 + d[i + 2] * 0.11 < 150) pts.push(x, y); }
  if (pts.length < 200) return cv;
  let best = 0, bs = -1;
  for (let a = -8; a <= 8.001; a += 0.2) {
    const t = Math.tan(a * Math.PI / 180), hist = new Float64Array(h * 2 + 2);
    for (let i = 0; i < pts.length; i += 2) { const yy = Math.round(pts[i + 1] - pts[i] * t) + h; if (yy >= 0 && yy < hist.length) hist[yy]++; }
    let sc = 0; for (const v of hist) sc += v * v;
    if (sc > bs) { bs = sc; best = a; }
  }
  if (Math.abs(best) < 0.15) return cv;
  const r = best * Math.PI / 180, out = document.createElement('canvas');
  out.width = cv.width; out.height = cv.height;
  const g = out.getContext('2d'); g.fillStyle = '#fff'; g.fillRect(0, 0, out.width, out.height);
  g.translate(out.width / 2, out.height / 2); g.rotate(-r); g.drawImage(cv, -cv.width / 2, -cv.height / 2);
  return out;
}
async function ocrToSheet(cv0, label = '', page = 1) {
  const cv = deskew(cv0), w = await getOcr(label), W = cv.width, H = cv.height, ctx = cv.getContext('2d');
  const px = ctx.getImageData(0, 0, W, H).data, dark = new Uint8Array(W * H);
  for (let i = 0; i < W * H; i++) dark[i] = (px[i * 4] * 0.3 + px[i * 4 + 1] * 0.59 + px[i * 4 + 2] * 0.11) < 150 ? 1 : 0;
  const hs = findLines(dark, W, H, true), vs = findLines(dark, W, H, false);
  const aoa = [], boxes = [], pos = [];
  if (hs.length >= 3 && vs.length >= 3) {
    // جدول بخطوط واضحة: نقرأ كل خانة وحدها
    await w.setParameters({ tessedit_pageseg_mode: '6' });
    const xs = [...vs].sort((a, b) => b - a); // من اليمين لليسار
    const total = (hs.length - 1) * (xs.length - 1); let done = 0;
    for (let r = 0; r < hs.length - 1; r++) {
      const y0 = hs[r] + 3, y1 = hs[r + 1] - 3; if (y1 - y0 < 10) { done += xs.length - 1; continue; }
      const cells = [];
      for (let c = 0; c < xs.length - 1; c++) {
        const x1 = xs[c] - 3, x0 = xs[c + 1] + 3; done++;
        if (x1 - x0 < 10) continue;
        let ink = 0; for (let y = y0; y < y1; y += 2) for (let x = x0; x < x1; x += 2) ink += dark[y * W + x];
        const box = { text: '', left: x0, right: x1, y: H - y1, h: y1 - y0, page, top: 1 - y0 / H };
        box.crop = [x0, y0, x1, y1];
        if (ink > 6) {
          toast(`⏳ قراءة الصورة ${label}… ${Math.round(done / total * 100)}%`, 60000);
          box.text = await readCrop(w, cv, box.crop, 60);
        }
        cells.push(box); if (box.text) boxes.push(box);
      }
      if (cells.some(c => c.text)) { aoa.push(cells.map(c => c.text)); pos.push(cells); }
    }
    // خانات التاريخ: نعيد قراءتها مكب\u0651رة وبالأرقام فقط (الأرقام العربية الصغيرة ت\u064Fقرأ خطأ\u064B كثيرا\u064B)
    let dc = -1;
    await w.setParameters({ tessedit_char_whitelist: '0123456789٠١٢٣٤٥٦٧٨٩/-.', tessedit_pageseg_mode: '7' });
    for (let r = 0; r < aoa.length; r++) {
      if (isExamHeader(aoa[r])) { dc = aoa[r].findIndex(c => /تاريخ/.test(norm(c))); continue; }
      const bx = dc >= 0 && pos[r][dc]; if (!bx || !bx.crop || !bx.text || plausible(toYMD(bx.text))) continue;
      toast(`⏳ قراءة التواريخ ${label}…`, 60000);
      for (const hgt of [110, 80]) { const t = await readCrop(w, cv, bx.crop, hgt, true); if (plausible(toYMD(t))) { bx.text = aoa[r][dc] = t; break; } }
    }
    await w.setParameters({ tessedit_char_whitelist: '', tessedit_pageseg_mode: '6' });
  } else {
    // بدون خطوط واضحة (مثلا\u064B صورة مائلة من الجوال): نمسح الخطوط الطويلة ثم نقرأ الصورة كلها
    const img = ctx.getImageData(0, 0, W, H), d = img.data, wipe = i => { d[i * 4] = d[i * 4 + 1] = d[i * 4 + 2] = 255; };
    for (let y = 0; y < H; y++) { let st = -1; for (let x = 0; x <= W; x++) { const k = x < W && dark[y * W + x]; if (k && st < 0) st = x; if (!k && st >= 0) { if (x - st > 50) for (let i = st; i < x; i++) wipe(y * W + i); st = -1; } } }
    for (let x = 0; x < W; x++) { let st = -1; for (let y = 0; y <= H; y++) { const k = y < H && dark[y * W + x]; if (k && st < 0) st = y; if (!k && st >= 0) { if (y - st > 50) for (let i = st; i < y; i++) wipe(i * W + x); st = -1; } } }
    const clean = document.createElement('canvas'); clean.width = W; clean.height = H; clean.getContext('2d').putImageData(img, 0, 0);
    await w.setParameters({ tessedit_pageseg_mode: '6' });
    toast(`⏳ قراءة الصورة ${label}…`, 60000);
    const { data } = await w.recognize(clean);
    for (const line of data.lines || []) {
      const words = (line.words || []).filter(x => x.text.trim() && x.confidence > 20).sort((a, b) => b.bbox.x0 - a.bbox.x0);
      if (!words.length) continue;
      const lh = Math.max(8, line.bbox.y1 - line.bbox.y0), cells = []; let cur = null;
      for (const x of words) {
        const gap = cur ? cur.left - x.bbox.x1 : Infinity;
        if (gap < lh * 0.9) { cur.text += ' ' + x.text; cur.left = x.bbox.x0; }
        else { cur = { text: x.text, left: x.bbox.x0, right: x.bbox.x1, y: H - line.bbox.y1, h: lh, page, top: 1 - line.bbox.y0 / H }; cells.push(cur); }
      }
      cells.forEach(c => { c.text = c.text.replace(/[|_\[\]{}]/g, ' ').normalize('NFKC').replace(/\s+/g, ' ').trim(); boxes.push(c); });
      aoa.push(cells.map(c => c.text)); pos.push(cells);
    }
  }
  toast('✅ تمت قراءة الصورة — راجعي النتيجة', 4000);
  return { name: 'صورة', aoa, boxes, pos };
}
function readDocx(buf) {
  const cfb = XLSX.CFB.read(buf, { type: 'array' });
  const f = XLSX.CFB.find(cfb, 'word/document.xml') || XLSX.CFB.find(cfb, '/word/document.xml');
  if (!f) throw new Error('لم أجد محتوى ملف Word');
  const xml = new TextDecoder('utf-8').decode(f.content);
  const txt = x => x.replace(/<w:tab\/>/g, ' ').replace(/<\/w:p>/g, '\n').replace(/<[^>]+>/g, '').replace(/&amp;/g, '&').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'");
  const aoa = [];
  // صفوف الجداول
  (xml.match(/<w:tr[ >][\s\S]*?<\/w:tr>/g) || []).forEach(tr => aoa.push((tr.match(/<w:tc[ >][\s\S]*?<\/w:tc>/g) || []).map(tc => txt(tc).trim())));
  // الفقرات خارج الجداول
  txt(xml.replace(/<w:tbl[ >][\s\S]*?<\/w:tbl>/g, '')).split('\n').forEach(l => { if (l.trim()) aoa.push([l.trim()]); });
  return [{ name: 'Word', aoa }];
}

/* استخراج المرشحات من الأوراق */
/* رمز الشعبة مثل 10/2 أو 10-2 أو ١٠/٢ ← رقم الصف */
function classGrade(txt) {
  const t = toLatinDigits(txt); if (/\d:\d/.test(t) || /\d[\/\\\-.]\d{1,2}[\/\\\-.]\d{2,4}/.test(t)) return null; // وقت مثل 11:00 أو تاريخ مثل 11/20/2026
  const m = t.match(/(?:^|[^\d])(1[0-2]|[1-9])\s*[\/\\]\s*\d{1,2}(?:[^\d]|$)/);
  if (m) return +m[1];
  const n = norm(txt);
  return /(^|\s)(الصف|صف)\s/.test(' ' + n) || (n.split(' ').length <= 3 && /عشر|عاشر|تاسع|ثامن|سابع|سادس|خامس|رابع|ثالث/.test(n)) ? gradeNum(n) : null;
}
function splitNameSubject(p) {
  /* "فاطمة سالم الحارثية رياضيات" ← اسم + مادة في نفس الخانة */
  if (looksLikeName(p)) return { name: p, subj: '' };
  const w = stripTitle(p).split(/\s+/);
  for (let k = w.length - 1; k >= 2; k--) {
    const a = w.slice(0, k).join(' '), b = w.slice(k).join(' ');
    if (looksLikeName(a) && guessSubject(b)) return { name: a, subj: guessSubject(b) };
    const a2 = w.slice(w.length - k).join(' '), b2 = w.slice(0, w.length - k).join(' ');
    if (looksLikeName(a2) && guessSubject(b2)) return { name: a2, subj: guessSubject(b2) };
  }
  return null;
}
function extractTeachers(sheets) {
  const found = new Map(); // normName -> {name, subj:{}, grades:{}, count}
  const add = (name, subj, grade, w = 1) => {
    const clean = stripTitle(name).replace(/\s+/g, ' ').trim(); if (!looksLikeName(clean)) return;
    const k = norm(clean); const o = found.get(k) || { name: clean, subj: {}, grades: {}, count: 0 };
    o.count++;
    if (subj) { const sk = subj.trim(); o.subj[sk] = (o.subj[sk] || 0) + w; }
    if (grade) o.grades[grade] = (o.grades[grade] || 0) + 1;
    found.set(k, o);
  };
  for (const { aoa, boxes } of sheets) {
    // هل يوجد عمود عنوانه "الاسم" أو "المعلمة"؟
    let hdrRow = -1, nameCol = -1, subjCol = -1;
    for (let r = 0; r < Math.min(12, aoa.length) && hdrRow < 0; r++) {
      const row = aoa[r].map(c => norm(c));
      const nc = row.findIndex(c => /^(ال)?اسم|المعلم|الاستاذ|اسم المعلم/.test(c) && c.length < 25);
      if (nc >= 0) { hdrRow = r; nameCol = nc; subjCol = row.findIndex((c, j) => j !== nc && /ماده|تخصص|المقرر/.test(c) && c.length < 20); }
    }
    if (hdrRow >= 0) {
      for (const row of aoa.slice(hdrRow + 1)) add(String(row[nameCol] ?? ''), subjCol >= 0 ? String(row[subjCol] ?? '').trim() : '', null, 3);
    }
    // مسح كل الخانات (الجدول المدرسي: الاسم داخل خانة مع المادة أحيانا\u064B)
    for (const row of aoa) {
      const rowSubj = row.map(c => guessSubject(String(c ?? ''))).find(Boolean) || '';
      for (const c of row) {
        if (c instanceof Date || typeof c === 'number') continue;
        const txt = String(c ?? ''), g = classGrade(txt);
        const parts = txt.split(/\n|[-–—:|،,\/()]|\s{2,}/).map(x => x.trim()).filter(Boolean);
        const subj = parts.map(guessSubject).find(Boolean);
        parts.forEach(p => { const r = splitNameSubject(p); if (r) add(r.name, r.subj || subj || rowSubj, g, r.subj || subj ? 2 : 1); });
      }
    }
    if (!boxes) continue;
    // PDF: نربط الاسم بالمادة المكتوبة فوقه أو تحته في نفس الخانة
    const subjBoxes = boxes.filter(b => guessSubject(b.text));
    const gradeBoxes = boxes.filter(b => classGrade(b.text));
    const near = (b, list) => {
      let best = null, bd = Infinity;
      for (const o of list) {
        if (o === b || o.page !== b.page) continue;
        const dy = Math.abs(o.y - b.y), lineH = Math.max(b.h, o.h);
        if (dy < lineH * 0.5 || dy > lineH * 3) continue; // نفس السطر عولج سابقا\u064B
        const overlap = Math.min(b.right, o.right) - Math.max(b.left, o.left);
        const cx = Math.abs((b.left + b.right) - (o.left + o.right)) / 2;
        if (overlap <= 0 && cx > lineH * 2) continue;
        const d = dy + cx * 0.5; if (d < bd) { bd = d; best = o; }
      }
      return best;
    };
    const pages = [...new Set(boxes.map(b => b.page))];
    for (const pg of pages) {
      const pb = boxes.filter(b => b.page === pg);
      // جدول معلمة واحدة: اسمها في أعلى الصفحة ومادتها هي الأكثر تكرارا\u064B في الصفحة
      const cnt = {};
      pb.forEach(b => { const s = guessSubject(b.text); if (s) cnt[norm(s)] = (cnt[norm(s)] || { s, n: 0 }), cnt[norm(s)].n++; });
      const tops = Object.values(cnt).sort((a, b) => b.n - a.n), totalS = tops.reduce((a, b) => a + b.n, 0);
      const pageSubj = tops[0] && tops[0].n >= 3 && tops[0].n >= totalS * 0.6 ? tops[0].s : '';
      const pageGrades = pb.map(b => classGrade(b.text)).filter(Boolean);
      const headerNames = [];
      for (const b of pb) {
        const parts = b.text.split(/[-–—:|،,\/()]|\s{2,}/).map(x => x.trim()).filter(Boolean);
        for (const p of parts) {
          const r = splitNameSubject(p); if (!r) continue;
          // إذا كانت المادة في نفس الخانة أو نفس السطر فقد عولجت؛ وإلا نبحث فوق/تحت
          const sameLine = r.subj || subjBoxes.some(o => o.page === b.page && Math.abs(o.y - b.y) < Math.max(o.h, b.h) * 0.5);
          const sb = sameLine ? null : near(b, subjBoxes), gb = near(b, gradeBoxes);
          if (sb) add(r.name, guessSubject(sb.text), gb ? classGrade(gb.text) : classGrade(sb.text), 3);
          if (b.top > 0.8) headerNames.push(r.name);
        }
      }
      // جدول صف: رقم الصف في أعلى الصفحة ← ي\u064Fضاف لكل معلمة في الصفحة
      const hdrGrade = pb.filter(b => b.top > 0.8).map(b => classGrade(b.text)).find(Boolean);
      if (hdrGrade && !pageSubj) pb.forEach(b => b.text.split(/[-–—:|،,\/()]|\s{2,}/).forEach(p => { const r = splitNameSubject(p.trim()); if (r) add(r.name, '', hdrGrade, 0); }));
      const uniq = [...new Set(headerNames.map(norm))];
      if (pageSubj && uniq.length === 1) {
        const nm = headerNames.find(n => norm(n) === uniq[0]);
        add(nm, pageSubj, null, 5);
        pageGrades.forEach(g => add(nm, '', g, 0));
      }
    }
  }
  return [...found.values()].map(o => ({
    name: o.name, count: o.count,
    subject: Object.entries(o.subj).sort((a, b) => b[1] - a[1])[0]?.[0] || '',
    grades: Object.keys(o.grades).map(Number).sort((a, b) => a - b).join('، '),
  })).sort((a, b) => b.count - a.count || a.name.localeCompare(b.name, 'ar'));
}
function showCandidates(list) {
  // معلمات موجودات بدون مادة: نكمل مادتهن وصفوفهن تلقائيا\u064B
  let filled = 0;
  for (const c of list) {
    const t = S.teachers.find(t => normName(t.name) === norm(c.name)); if (!t) continue;
    if (!t.subject && c.subject) { t.subject = c.subject; filled++; }
    if (!t.grades && c.grades) t.grades = c.grades;
  }
  if (filled) { save(); renderTeachers(); }
  const existing = new Set(S.teachers.map(t => normName(t.name)));
  const fresh = list.filter(c => !existing.has(norm(c.name)));
  if (!list.length) { $('#tCandidates').innerHTML = `<div class="warn">لم أستطع العثور على أسماء في هذا الملف. جر\u0651بي ملف Excel أو الصقي الأسماء في المربع.</div>`; return; }
  const withSubj = fresh.filter(c => c.subject).length;
  const noSubjNote = fresh.length && withSubj < fresh.length / 2
    ? `<div class="warn">⚠\uFE0F هذا الملف لا يحتوي على مواد المعلمات (مثل «الجدول العام» أو قائمة أسماء فقط). لقراءة الاسم الكامل مع المادة ارفعي <b>«جدول المعلمات»</b> من برنامج الجداول (صفحة لكل معلمة، فيها اسمها في الأعلى ومادتها في الخانات).</div>` : '';
  $('#tCandidates').innerHTML = `<div class="ok">وجدت <b>${list.length}</b> اسما\u064B (${list.length - fresh.length} موجود مسبقا\u064B${filled ? `، وأكملت مادة ${filled} منهن` : ''}). عرفت مادة <b>${withSubj}</b> من ${fresh.length}. راجعي القائمة: أزيلي علامة ✔ عن أي شيء ليس اسم معلمة، ويمكنك تعديل الاسم والمادة والصفوف.</div>${noSubjNote}
    <div class="row wrap" style="margin-top:6px"><button class="btn sm ghost" id="cAll">تحديد الكل</button><button class="btn sm ghost" id="cNone">إلغاء الكل</button></div>
    <div class="tablewrap" style="max-height:420px"><table class="tbl"><tr><th></th><th>الاسم</th><th>المادة</th><th>الصفوف</th><th>مرات الظهور</th></tr>
    ${fresh.map((c, i) => `<tr><td><input type="checkbox" data-ci="${i}" checked></td><td><input data-cn="${i}" value="${esc(c.name)}"></td><td><input data-cs="${i}" value="${esc(c.subject)}" placeholder="المادة"${c.subject ? '' : ' style="border-color:#f59e0b"'}></td><td><input data-cg="${i}" value="${esc(c.grades)}" placeholder="مثل 10، 11" style="max-width:110px"></td><td class="num">${c.count}</td></tr>`).join('')}
    </table></div>
    <button class="btn" id="cAdd">➕ إضافة المحدد إلى القائمة</button> <button class="btn ghost" id="cCancel">إلغاء</button>`;
  $('#cAll').onclick = () => $$('[data-ci]').forEach(x => x.checked = true);
  $('#cNone').onclick = () => $$('[data-ci]').forEach(x => x.checked = false);
  $('#cCancel').onclick = () => $('#tCandidates').innerHTML = '';
  $('#cAdd').onclick = () => {
    let n = 0;
    $$('[data-ci]').filter(x => x.checked).forEach(x => {
      const i = x.dataset.ci, name = $(`[data-cn="${i}"]`).value.trim(), subject = $(`[data-cs="${i}"]`).value.trim(), grades = $(`[data-cg="${i}"]`).value.trim();
      if (name && !S.teachers.some(t => normName(t.name) === norm(name))) { S.teachers.push({ id: uid(), name, subject, grades, exempt: false, notes: '' }); n++; }
    });
    save(); $('#tCandidates').innerHTML = ''; renderTeachers(); toast(`تمت إضافة ${n} معلمة`);
  };
}
$('#tFile').addEventListener('change', async e => {
  try {
    let sheets = [];
    for (const f of e.target.files) sheets = sheets.concat(await readAny(f));
    showCandidates(extractTeachers(sheets));
  } catch (err) { console.error(err); toast('⚠\uFE0F تعذ\u0651رت قراءة الملف: ' + err.message, 5000); }
  e.target.value = '';
});
$('#tPasteBtn').onclick = () => {
  const lines = $('#tPaste').value.split('\n').map(l => l.trim()).filter(Boolean);
  // كل سطر: اسم [فاصل مادة]
  const list = [];
  for (const l of lines) {
    const parts = l.split(/\t|[-–—،,:|]/).map(x => x.trim()).filter(Boolean);
    const name = parts.find(p => looksLikeName(p)) || (parts[0] && !guessSubject(parts[0]) ? stripTitle(parts[0]) : '');
    if (name) list.push({ grades: '', name: stripTitle(name), subject: parts.map(guessSubject).find(Boolean) || parts.find(p => p !== name && !/\d/.test(p)) || '', count: 1 });
  }
  if (!list.length) return toast('لم أجد أسماء');
  showCandidates(list);
};

/* ============================ الامتحانات ============================ */
function examDates() { return [...new Set(S.exams.map(e => e.date).filter(Boolean))].sort(); }
function sessions() {
  const m = new Map();
  for (const e of S.exams) {
    if (!e.date) continue;
    const k = e.date + '|' + (e.period || '1');
    if (!m.has(k)) m.set(k, { key: k, date: e.date, period: e.period || '1', exams: [] });
    m.get(k).exams.push(e);
  }
  return [...m.values()].sort((a, b) => a.key.localeCompare(b.key, 'en', { numeric: true }));
}
const periodsOn = date => new Set(S.exams.filter(e => e.date === date).map(e => e.period || '1')).size;
const dayCfg = date => (S.days[date] = S.days[date] || { halls: '', floor: '' });

let lastAdded = null;
function renderExams() {
  S.exams.sort((a, b) => (a.date || '9').localeCompare(b.date || '9') || String(a.period).localeCompare(String(b.period)) || String(a.grade).localeCompare(String(b.grade), 'ar', { numeric: true }));
  $('#eTable').innerHTML = `<tr><th class="num">#</th><th>التاريخ</th><th>اليوم</th><th>الفترة</th><th>الصف</th><th>المادة</th><th>الوقت</th><th></th></tr>` +
    S.exams.map((e, i) => `<tr data-id="${e.id}"><td class="num">${i + 1}</td>
      <td><input type="date" data-f="date" value="${esc(e.date)}"></td><td>${dayName(e.date)}</td>
      <td><select data-f="period">${[1, 2, 3].map(p => `<option${String(e.period || 1) === String(p) ? ' selected' : ''}>${p}</option>`).join('')}</select></td>
      <td><input data-f="grade" value="${esc(e.grade)}"></td><td><input data-f="subject" value="${esc(e.subject)}"></td>
      <td><input data-f="time" value="${esc(e.time)}" placeholder="8:00 - 10:00"></td>
      <td style="white-space:nowrap"><button class="x" data-dup title="تكرار السطر" style="color:var(--pri)">⧉</button><button class="x" data-del title="حذف">✖</button></td></tr>`).join('') +
    (S.exams.length ? '' : `<tr><td colspan="8" style="text-align:center;padding:24px" class="hint">لا توجد امتحانات بعد — اختاري طريقة من الأعلى: صورة، PDF، Excel، لصق، أو كتابة يدوية.</td></tr>`) +
    `<datalist id="gradeList">${[...new Set(S.exams.map(e => e.grade).concat(['الخامس', 'السادس', 'السابع', 'الثامن', 'التاسع', 'العاشر', 'الحادي عشر', 'الثاني عشر']).filter(Boolean))].map(g => `<option value="${esc(g)}">`).join('')}</datalist>` +
    `<datalist id="subjList2">${[...new Set(S.exams.map(e => e.subject).concat(S.teachers.map(t => t.subject), ['اللغة العربية', 'الرياضيات', 'العلوم', 'اللغة الانجليزية', 'التربية الاسلامية', 'الدراسات الاجتماعية']).filter(Boolean))].map(g => `<option value="${esc(g)}">`).join('')}</datalist>`;
  $$('#eTable tr[data-id] input[data-f=grade]').forEach(i => i.setAttribute('list', 'gradeList'));
  $$('#eTable tr[data-id] input[data-f=subject]').forEach(i => i.setAttribute('list', 'subjList2'));
  if (lastAdded) { const tr = $(`#eTable tr[data-id="${lastAdded}"]`); if (tr) { tr.classList.add('new'); tr.scrollIntoView({ block: 'nearest' }); } lastAdded = null; }
  if (!$('#qDate').value) { const d = examDates(); $('#qDate').value = d.length ? d[d.length - 1] : ''; }
  const teacherNames = S.teachers.map(t => `<option value="${esc(t.name)}">`).join('');
  $('#dTable').innerHTML = `<tr><th>التاريخ</th><th>اليوم</th><th>المواد</th><th style="width:110px">عدد القاعات</th><th>مراقبات الدور</th></tr>` +
    examDates().map(d => {
      const c = dayCfg(d), ex = S.exams.filter(e => e.date === d);
      return `<tr data-d="${d}"><td>${fmtDate(d)}</td><td>${dayName(d)}</td><td>${ex.map(e => `<span class="tag">${esc(e.grade)} ${esc(e.subject)}</span>`).join('')}</td>
      <td><input type="number" min="0" max="${S.settings.halls.length}" data-df="halls" value="${esc(c.halls)}" placeholder="${S.settings.halls.length}"></td>
      <td><input data-df="floor" list="tNames" value="${esc(c.floor)}" placeholder="اكتبي الأسماء وافصلي بفاصلة"></td></tr>`;
    }).join('') + `<datalist id="tNames">${teacherNames}</datalist>`;
}
$('#eTable').addEventListener('change', e => {
  const tr = e.target.closest('tr[data-id]'); if (!tr) return;
  const ex = S.exams.find(x => x.id === tr.dataset.id); ex[e.target.dataset.f] = e.target.value; save();
  if (['date', 'period'].includes(e.target.dataset.f)) renderExams();
});
$('#eTable').addEventListener('click', e => {
  if (e.target.closest('[data-dup]')) {
    const ex = S.exams.find(x => x.id === e.target.closest('tr').dataset.id);
    const copy = { ...ex, id: uid(), subject: '' }; S.exams.push(copy); lastAdded = copy.id; save(); renderExams();
    $(`#eTable tr[data-id="${copy.id}"] input[data-f=subject]`)?.focus(); return;
  }
  if (!e.target.closest('[data-del]')) return;
  S.exams = S.exams.filter(x => x.id !== e.target.closest('tr').dataset.id); save(); renderExams();
});
$('#dTable').addEventListener('input', e => { const tr = e.target.closest('tr[data-d]'); if (!tr) return; dayCfg(tr.dataset.d)[e.target.dataset.df] = e.target.value; save(); });
$('#quickAdd').addEventListener('submit', e => {
  e.preventDefault();
  const date = $('#qDate').value, subject = $('#qSubject').value.trim();
  if (!date) return toast('اختاري التاريخ'), $('#qDate').focus();
  if (!subject) return toast('اكتبي المادة'), $('#qSubject').focus();
  const ex = { id: uid(), date, period: $('#qPeriod').value, grade: $('#qGrade').value.trim(), subject, time: orderTime($('#qTime').value) };
  S.exams.push(ex); lastAdded = ex.id; save(); renderExams();
  $('#qSubject').value = ''; $('#qSubject').focus(); // نبقي التاريخ والصف والوقت لإضافة التالي بسرعة
  toast(`✅ أ\u064Fضيف: ${dayName(date)} ${fmtDate(date)} — ${ex.grade ? ex.grade + ' — ' : ''}${subject}`);
});
$('#mType').onclick = () => { const q = $('#quickAdd'); q.scrollIntoView({ behavior: 'smooth', block: 'center' }); q.classList.remove('flash'); void q.offsetWidth; q.classList.add('flash'); ($('#qDate').value ? $('#qSubject') : $('#qDate')).focus(); };
$('#mPaste').onclick = () => { $('#pasteBox').hidden = !$('#pasteBox').hidden; if (!$('#pasteBox').hidden) $('#ePaste').focus(); };
$('#eClear').onclick = () => { if (confirm('حذف كل الامتحانات؟')) { S.exams = []; S.days = {}; save(); renderExams(); } };
$('#eTemplate').onclick = () => {
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['التاريخ', 'الفترة', 'الصف', 'المادة', 'الوقت'], ['2026-12-20', 1, 'العاشر', 'رياضيات', '8:00 - 10:00'], ['2026-12-20', 1, 'الحادي عشر', 'لغة عربية', '8:00 - 10:30'], ['2026-12-21', 1, 'العاشر', 'علوم', '8:00 - 10:00']]), 'الامتحانات');
  XLSX.writeFile(wb, 'نموذج-جدول-الامتحانات.xlsx');
};

/* قراءة جدول الامتحانات من مصفوفة */
/* PDF/صورة: نضع كل خانة تحت عنوان العمود الذي يقع فوقها (لأن الخانات الفارغة لا تظهر في النص) */
function isExamHeader(row) {
  const n = row.map(c => c instanceof Date ? '' : norm(c));
  return n.some(c => /تاريخ/.test(c) && c.length < 20) || (n.some(c => /ماده|مواد|المقرر/.test(c)) && n.some(c => /صف|يوم/.test(c)));
}
function alignToHeader(sheet) {
  const { aoa, pos } = sheet; if (!pos) return aoa;
  const out = []; let H = null;
  for (let r = 0; r < aoa.length; r++) {
    if (isExamHeader(aoa[r])) { H = pos[r]; out.push(aoa[r]); continue; }
    if (!H || !pos[r]) { out.push(aoa[r]); continue; }
    const row = Array(H.length).fill('');
    pos[r].forEach(c => {
      let best = 0, bv = -Infinity;
      H.forEach((h, j) => { const ov = Math.min(c.right, h.right) - Math.max(c.left, h.left); const v = ov > 0 ? ov : -Math.abs((c.left + c.right) - (h.left + h.right)) / 2; if (v > bv) { bv = v; best = j; } });
      row[best] = row[best] ? row[best] + ' ' + c.text : c.text;
    });
    // سطر عنوان عريض (مثل «جدول الصف السادس») يبقى كما هو
    out.push(pos[r].length === 1 && pos[r][0].right - pos[r][0].left > (H[0].right - H[H.length - 1].left) * 0.6 ? [pos[r][0].text] : row);
  }
  return out;
}
const CANON = ['اللغة العربية', 'الرياضيات', 'العلوم', 'اللغة الإنجليزية', 'التربية الإسلامية', 'الدراسات الاجتماعية', 'تقنية المعلومات', 'الفنون البصرية', 'الفنون الموسيقية', 'التربية البدنية والصحية', 'المهارات الحياتية', 'هذا وطني', 'الفيزياء', 'الكيمياء', 'الأحياء', 'الجغرافيا', 'التاريخ', 'الرياضيات المتقدمة', 'الرياضيات الأساسية', 'العلوم والبيئة', 'علوم الأرض والبيئة', 'التربية الفنية', 'التربية الموسيقية', 'الحاسوب', 'القرآن الكريم'];
function bigrams(s) { const t = norm(s).replace(/(^|\s)ال/g, '$1').replace(/\s+/g, ' '); const b = []; for (let i = 0; i < t.length - 1; i++) b.push(t.slice(i, i + 2)); return b; }
function dice(a, b) { const A = bigrams(a), B = bigrams(b); if (!A.length || !B.length) return 0; const m = {}; A.forEach(x => m[x] = (m[x] || 0) + 1); let n = 0; B.forEach(x => { if (m[x] > 0) { n++; m[x]--; } }); return 2 * n / (A.length + B.length); }
/* اسم مادة مقروء من صورة بأخطاء ← أقرب مادة معروفة */
function canonSubject(t) {
  const pool = [...new Set(CANON.concat(S.teachers.map(x => x.subject), S.exams.map(x => x.subject)).filter(Boolean))];
  let best = '', bs = 0; for (const c of pool) { const v = dice(t, c); if (v > bs) { bs = v; best = c; } }
  return bs >= 0.45 ? best : '';
}
function cleanDuration(t) {
  const n = norm(t); if (/\d/.test(toLatinDigits(t)) && /\d{1,2}[:.]\d{2}/.test(toLatinDigits(t))) return t;
  if (/نصف/.test(n)) return 'ساعة ونصف';
  if (/ساعت|ساعتين/.test(n)) return 'ساعتان';
  if (/ربع/.test(n)) return 'ساعة وربع';
  if (/ساع/.test(n)) return 'ساعة';
  return /دقيق/.test(n) ? t : '';
}
function parseExams(aoa, ocr) {
  const viaHeader = parseExamsHeader(aoa, ocr).filter(e => e.date || e._day >= 0);
  let list = viaHeader.length ? viaHeader : parseExamsLoose(aoa);
  if (ocr) list = list.map(e => ({ ...e, subject: canonSubject(e.subject) || (guessSubject(e.subject) ? e.subject.replace(/[A-Za-z!<>?@#$%^*]+/g, '').replace(/\s+/g, ' ').trim() : ''), time: cleanDuration(e.time) })).filter(e => e.subject);
  return list;
}
/* بدون عناوين واضحة: أي سطر فيه تاريخ + اسم مادة */
function parseExamsLoose(aoa) {
  const out = []; let lastDate = '';
  const dayRe = new RegExp('(^|\\s)(' + DAYS.map(norm).join('|') + ')(\\s|$)', 'g');
  for (const row of aoa) {
    const cells = row.map(c => c instanceof Date ? c : String(c ?? '').trim());
    const di = cells.findIndex(c => toYMD(c)); if (di >= 0) lastDate = toYMD(cells[di]);
    if (!lastDate) continue;
    const time = orderTime(cells.map(c => toLatinDigits(c).match(/\d{1,2}[:.]\d{2}\s*[-–]\s*\d{1,2}[:.]\d{2}/)).find(Boolean)?.[0] || '');
    const grade = cells.map(c => /صف|عاشر|عشر|تاسع|ثامن|سابع|سادس|خامس|رابع/.test(norm(c)) && String(c).length < 25 ? String(c) : '').find(Boolean) || '';
    cells.forEach(c => {
      if (c instanceof Date || typeof c === 'number') return;
      // نحذف التاريخ واسم اليوم والوقت من الخانة ونبقي المادة
      let t = toLatinDigits(c).replace(/\d{1,4}\s*[\/\-.]\s*\d{1,2}\s*[\/\-.]\s*\d{1,4}/g, ' ').replace(/\d{1,2}[:.]\d{2}/g, ' ');
      if (t === grade) return;
      const sj = guessSubject(t) || guessSubject(norm(t).replace(dayRe, ' '));
      if (sj && !out.some(e => e.date === lastDate && norm(e.subject) === norm(sj) && e.grade === grade)) out.push({ id: uid(), date: lastDate, period: '1', grade, subject: sj.replace(/^(يوم|اليوم)\s+/, ''), time });
    });
  }
  return out;
}
const dayIdxOf = v => { const n = ' ' + norm(v) + ' '; return DAYS.findIndex(d => n.includes(' ' + norm(d) + ' ') || n.includes(' ' + norm(d).replace(/^ال/, '') + ' ')); };
const plausible = d => { if (!d) return false; const [y, m, dd] = d.split('-').map(Number); return y >= 2020 && y <= 2040 && m >= 1 && m <= 12 && dd >= 1 && dd <= 31; };
const isHoliday = row => row.some(c => /اجاز|عطل/.test(norm(c)));
/* عنوان الجدول (فوق العناوين): الصف والفترة */
function titleInfo(rows) {
  const t = rows.map(r => r.join(' ')).join(' '), n = norm(t);
  const hasGrade = /الصف|صف |خامس|سادس|سابع|ثامن|تاسع|عاشر|عشر/.test(n);
  let grade = '';
  if (hasGrade) { const g = gradeNum(n.replace(/.*?(الصف|صف)\s*/, '')) ?? gradeNum(n); if (g) grade = GRADE_NAMES[g] || String(g); }
  return { grade, period: /مسائ/.test(n) ? '2' : /صباح/.test(n) ? '1' : '' };
}
const GRADE_NAMES = { 1: 'الأول', 2: 'الثاني', 3: 'الثالث', 4: 'الرابع', 5: 'الخامس', 6: 'السادس', 7: 'السابع', 8: 'الثامن', 9: 'التاسع', 10: 'العاشر', 11: 'الحادي عشر', 12: 'الثاني عشر' };
/* تواريخ ناقصة أو مقروءة خطأ\u064B ← نحسبها من أسماء الأيام وترتيبها */
function resolveDates(list, start, ocr) {
  // تاريخ لا يطابق اسم اليوم: من صورة ← خطأ قراءة فنحذفه؛ من ملف مكتوب ← نثق بالتاريخ
  list.forEach(e => { if (!plausible(e.date) || (ocr && e._day >= 0 && parseYMD(e.date).getDay() !== e._day)) e.date = ''; });
  const nextWith = (from, day, back) => { let d = from; for (let i = 0; i < 14; i++) { if (parseYMD(d).getDay() === day) return d; d = addDays(d, back ? -1 : 1); } return ''; };
  if (start && !list.some(e => e.date)) { const i = list.findIndex(e => e._day >= 0); if (i >= 0) list[i].date = nextWith(start, list[i]._day); }
  for (let i = 1; i < list.length; i++) { const e = list[i], p = list[i - 1]; if (!e.date && p.date && e._day >= 0) e.date = parseYMD(p.date).getDay() === e._day && e._seq === p._seq ? p.date : nextWith(addDays(p.date, parseYMD(p.date).getDay() === e._day ? 0 : 1), e._day); }
  for (let i = list.length - 2; i >= 0; i--) { const e = list[i], n = list[i + 1]; if (!e.date && n.date && e._day >= 0) e.date = parseYMD(n.date).getDay() === e._day ? n.date : nextWith(addDays(n.date, -1), e._day, true); }
  return list;
}
function parseExamsHeader(aoa, ocr) {
  aoa = aoa.filter(r => r && r.some(c => String(c ?? '').trim()));
  const out = [], hrs = aoa.map((r, i) => i < 400 && isExamHeader(r) ? i : -1).filter(i => i >= 0);
  hrs.forEach((hr, si) => {
    const end = si + 1 < hrs.length ? hrs[si + 1] : aoa.length, H = aoa[hr].map(c => (c instanceof Date ? '' : norm(c)));
    // عنوان الجدول: حتى 3 أسطر فوق العناوين (بدون تواريخ)
    const prevEnd = si ? hrs[si - 1] + 1 : 0, title = aoa.slice(Math.max(prevEnd, hr - 3), hr).filter(r => !r.some(c => plausible(toYMD(c))));
    const T = titleInfo(title);
    const col = re => H.findIndex(c => re.test(c) && c.length < 30);
    const cD = col(/تاريخ/), cG = col(/صف|مستوي|شعب/), cP = col(/فتره|جلسه|حصه/), cT = col(/وقت|زمن|موعد|الساعه|المده/), cDay = col(/^(ال)?يوم$/);
    let cS = col(/ماده|مواد|المقرر/); if (cS < 0) cS = col(/^(ال)?(امتحان|اختبار)$/);
    let last = null, seq = 0;
    const rows = aoa.slice(hr + 1, end);
    const base = row => {
      const raw = cD >= 0 ? toYMD(row[cD]) : '', dayI = dayIdxOf(cDay >= 0 ? row[cDay] : row.join(' '));
      // خانة تاريخ ويوم فارغتان = خلايا مدموجة ← نفس يوم السطر السابق
      if (!raw && dayI < 0 && last && !String(cD >= 0 ? row[cD] ?? '' : '').trim()) return { date: last.date, _day: last._day, _seq: last._seq };
      const r = { date: plausible(raw) ? raw : '', _day: dayI, _seq: ++seq }; last = r; return r;
    };
    const period = row => String(cP >= 0 && gradeNum(row[cP]) ? gradeNum(row[cP]) : (cP >= 0 && /مسائ/.test(norm(row[cP])) ? 2 : T.period || 1));
    if (cS >= 0) {
      for (const row of rows) {
        if (isHoliday(row)) { last = null; continue; }
        const b = base(row), subj = String(row[cS] ?? '').trim(); if (!subj) continue;
        subj.split(/\n/).map(x => x.trim()).filter(Boolean).forEach(sj => out.push({ id: uid(), ...b, period: period(row), grade: cG >= 0 ? String(row[cG] ?? '').trim() : T.grade, subject: sj, time: cT >= 0 ? fmtTime(row[cT]) : '' }));
      }
    } else {
      // شكل مصفوفة: الأعمدة الأخرى = الصفوف الدراسية
      const skip = new Set([cD, cP, cT, cDay].filter(x => x >= 0));
      let gradeCols = aoa[hr].map((c, j) => [j, String(c ?? '').trim()]).filter(([j, c]) => !skip.has(j) && c);
      // نكتفي بالأعمدة التي عنوانها صف دراسي (ي\u064Fسقط عمودا\u064B مثل «اليوم» إذا ق\u064Fرئ خطأ\u064B من صورة)
      if (gradeCols.some(([, c]) => gradeNum(c) != null)) gradeCols = gradeCols.filter(([, c]) => gradeNum(c) != null);
      for (const row of rows) {
        if (isHoliday(row)) { last = null; continue; }
        const b = base(row);
        gradeCols.forEach(([j, g]) => { const subj = String(row[j] ?? '').trim(); if (subj && !/^[-–—x×]$/.test(subj) && !toYMD(subj) && dayIdxOf(subj) < 0) out.push({ id: uid(), ...b, period: period(row), grade: g, subject: subj, time: cT >= 0 ? fmtTime(row[cT]) : '' }); });
      }
    }
  });
  return resolveDates(out, null, ocr);
}
/* الوقت قد ي\u064Fقرأ معكوسا\u064B من اليمين (9:30 - 8:00) ← نرتبه من الأصغر للأكبر */
function orderTime(t) {
  const m = String(t || '').match(/(\d{1,2})[:.](\d{2})\s*[-–]\s*(\d{1,2})[:.](\d{2})/); if (!m) return String(t || '').trim();
  const a = `${+m[1]}:${m[2]}`, b = `${+m[3]}:${m[4]}`;
  return (+m[1] * 60 + +m[2]) <= (+m[3] * 60 + +m[4]) ? `${a} - ${b}` : `${b} - ${a}`;
}
function fmtTime(v) {
  if (v instanceof Date) return `${v.getHours()}:${pad(v.getMinutes())}`;
  if (typeof v === 'number' && v < 1) { const m = Math.round(v * 1440); return `${Math.floor(m / 60)}:${pad(m % 60)}`; }
  return orderTime(toLatinDigits(v ?? ''));
}
function fillTimes(list) {
  // وقت مقروء جزئيا\u064B ← نأخذ الوقت الكامل الأكثر تكرارا\u064B في نفس اليوم
  const okT = t => /^\d{1,2}:\d{2} - \d{1,2}:\d{2}$/.test(t);
  list.forEach(e => {
    if (okT(e.time) || /ساع|دقيق/.test(e.time)) return;
    const same = list.filter(x => x.date === e.date && okT(x.time)).map(x => x.time);
    if (!e.time && new Set(same).size !== 1) return; // فارغ: نملؤه فقط إذا كان لليوم وقت واحد
    const pick = same.sort((a, b) => same.filter(v => v === b).length - same.filter(v => v === a).length)[0];
    if (pick) e.time = pick;
  });
}
/* نافذة مراجعة قبل الإضافة: اختيار الصفوف والفترات، تعديل، وتاريخ أول امتحان إذا لم ت\u064Fقرأ التواريخ */
let IMP = null;
function importExams(list) {
  if (!list.length) return toast('⚠\uFE0F لم أستطع قراءة امتحانات من الملف. جر\u0651بي صورة أوضح، أو الكتابة اليدوية.', 6000);
  fillTimes(list);
  list.forEach(e => { e._on = true; if (e._day == null || e._day < 0) e._day = e.date ? parseYMD(e.date).getDay() : -1; });
  IMP = { list, grades: {}, periods: {} };
  [...new Set(list.map(e => e.grade || ''))].forEach(g => IMP.grades[g] = true);
  [...new Set(list.map(e => e.period || '1'))].forEach(p => IMP.periods[p] = true);
  renderImport(); $('#imp').hidden = false; document.body.style.overflow = 'hidden';
}
function impVisible(e) { return IMP.grades[e.grade || ''] !== false && IMP.periods[e.period || '1'] !== false; }
function renderImport() {
  const L = IMP.list, missing = L.filter(e => !e.date).length, chosen = L.filter(e => e._on && impVisible(e));
  const chip = (obj, k, label) => `<label class="chipx"><input type="checkbox" data-${obj}="${esc(k)}"${IMP[obj][k] !== false ? ' checked' : ''}> ${esc(label)} <small>(${L.filter(e => (obj === 'grades' ? e.grade || '' : e.period || '1') === k).length})</small></label>`;
  $('#impBody').innerHTML = `
    <div class="imp-filters">
      <div><b>الصفوف:</b> ${Object.keys(IMP.grades).filter(g => L.some(e => (e.grade || '') === g)).map(g => chip('grades', g, g || 'بدون صف')).join('')}</div>
      ${Object.keys(IMP.periods).length > 1 ? `<div><b>الفترة:</b> ${Object.keys(IMP.periods).map(p => chip('periods', p, p === '2' ? 'المسائية (2)' : p === '1' ? 'الصباحية (1)' : 'الفترة ' + p)).join('')}</div>` : ''}
      <div class="row wrap"><b>الصف للسطور المحددة:</b><input id="impGrade" list="gradeList" placeholder="مثل: الخامس" style="width:140px"><button class="btn sm" id="impGradeBtn">تطبيق</button><button class="btn sm ghost" id="impCopyBtn" title="مثلا\u064B: نفس الجدول للخامس والسادس">➕ نسخة لصف آخر</button>
        <b style="margin-inline-start:12px">الفترة:</b><select id="impPer"><option value="">—</option><option>1</option><option>2</option><option>3</option></select><button class="btn sm" id="impPerBtn">تطبيق</button></div>
    </div>
    ${missing ? `<div class="warn">📅 لم أستطع قراءة <b>${missing}</b> تاريخ${missing > 2 ? 'ا\u064B' : ''} من الملف. اكتبي <b>تاريخ أول امتحان</b> وسأحسب الباقي من أسماء الأيام:
      <input type="date" id="impStart"> <button class="btn sm" id="impStartBtn">احسبي التواريخ</button></div>` : ''}
    <div class="tablewrap" style="max-height:48vh"><table class="tbl"><tr><th><input type="checkbox" id="impAll" checked></th><th>التاريخ</th><th>اليوم</th><th>الفترة</th><th>الصف</th><th>المادة</th><th>الوقت/المدة</th></tr>
    ${L.map((e, i) => impVisible(e) ? `<tr data-i="${i}"${e._on ? '' : ' style="opacity:.45"'}><td><input type="checkbox" data-on${e._on ? ' checked' : ''}></td>
      <td><input type="date" data-f="date" value="${esc(e.date)}"${e.date ? '' : ' style="border-color:#f59e0b"'}></td><td>${e.date ? dayName(e.date) : (e._day >= 0 ? DAYS[e._day] + ' ؟' : '—')}</td>
      <td><select data-f="period">${[1, 2, 3].map(p => `<option${String(e.period || 1) === String(p) ? ' selected' : ''}>${p}</option>`).join('')}</select></td>
      <td><input data-f="grade" list="gradeList" value="${esc(e.grade)}"></td><td><input data-f="subject" list="subjList2" value="${esc(e.subject)}"></td><td><input data-f="time" value="${esc(e.time)}"></td></tr>` : '').join('')}
    </table></div>`;
  $('#impCount').textContent = chosen.length;
  $('#impReplace').hidden = !S.exams.length;
}
$('#impBody').addEventListener('change', e => {
  const t = e.target, L = IMP.list;
  if (t.dataset.grades !== undefined) { IMP.grades[t.dataset.grades] = t.checked; return renderImport(); }
  if (t.dataset.periods !== undefined) { IMP.periods[t.dataset.periods] = t.checked; return renderImport(); }
  if (t.id === 'impAll') { L.filter(impVisible).forEach(x => x._on = t.checked); return renderImport(); }
  const tr = t.closest('tr[data-i]'); if (!tr) return;
  const ex = L[+tr.dataset.i];
  if (t.dataset.on !== undefined) ex._on = t.checked; else if (t.dataset.f) { ex[t.dataset.f] = t.value; if (t.dataset.f === 'date' && t.value) ex._day = parseYMD(t.value).getDay(); }
  if (t.dataset.f === 'grade' || t.dataset.f === 'period') { IMP.grades[ex.grade || ''] ??= true; IMP.periods[ex.period || '1'] ??= true; }
  renderImport();
});
$('#impBody').addEventListener('click', e => {
  const L = IMP.list, sel = () => L.filter(x => x._on && impVisible(x));
  if (e.target.id === 'impStartBtn') {
    const st = $('#impStart').value; if (!st) return toast('اختاري التاريخ');
    L.forEach(x => { if (x._autoDate) x.date = ''; });
    const before = new Set(L.filter(x => x.date).map(x => x.id));
    resolveDates(L, st, true); L.forEach(x => { if (x.date && !before.has(x.id)) x._autoDate = true; });
    renderImport(); toast('✅ ح\u064Fسبت التواريخ — تأكدي منها');
  }
  if (e.target.id === 'impGradeBtn') { const g = $('#impGrade').value.trim(); sel().forEach(x => x.grade = g); IMP.grades[g] = true; renderImport(); }
  if (e.target.id === 'impCopyBtn') {
    const g = $('#impGrade').value.trim(); if (!g) return toast('اكتبي اسم الصف أولا\u064B (مثل: السادس)');
    const add = sel().filter(x => (x.grade || '') !== g).map(x => ({ ...x, id: uid(), grade: g }));
    if (!add.length) return; L.push(...add); L.sort((a, b) => (a.date || '~').localeCompare(b.date || '~') || (a.grade || '').localeCompare(b.grade || '', 'ar'));
    IMP.grades[g] = true; renderImport(); toast(`✅ أ\u064Fضيفت ${add.length} مادة للصف ${g}`);
  }
  if (e.target.id === 'impPerBtn') { const p = $('#impPer').value; if (!p) return; sel().forEach(x => x.period = p); IMP.periods[p] = true; renderImport(); }
});
function closeImport() { $('#imp').hidden = true; document.body.style.overflow = ''; IMP = null; }
function finishImport(replace) {
  const pick = IMP.list.filter(e => e._on && impVisible(e));
  const bad = pick.filter(e => !e.date || !e.subject.trim());
  if (bad.length) return toast(`⚠\uFE0F ${bad.length} سطر بدون تاريخ أو مادة — أكمليها أو أزيلي علامتها`, 5000);
  if (!pick.length) return toast('لم تختاري أي امتحان');
  if (replace) { S.exams = []; S.plan = null; }
  pick.forEach(e => S.exams.push({ id: uid(), date: e.date, period: String(e.period || '1'), grade: (e.grade || '').trim(), subject: e.subject.trim(), time: orderTime(e.time) }));
  save(); closeImport(); renderExams();
  toast(`✅ أ\u064Fضيف ${pick.length} امتحانا\u064B في ${new Set(pick.map(e => e.date)).size} يوما\u064B`, 4000);
}
$$('.eIn').forEach(inp => inp.addEventListener('change', async e => {
  const f = e.target.files[0]; if (!f) return;
  toast('⏳ جاري قراءة الملف…', 60000);
  try {
    const sheets = await readAny(f);
    const list = sheets.flatMap(s => parseExams(alignToHeader(s), s.name === 'صورة'));
    toast('✅ تمت القراءة — راجعي واختاري ما تريدين إضافته', 4000);
    importExams(list);
  }
  catch (err) { console.error(err); toast('⚠\uFE0F ' + err.message, 5000); }
  e.target.value = '';
}));
$('#ePasteBtn').onclick = () => importExams(parseExams(parseText($('#ePaste').value)));
$('#impAdd').onclick = () => finishImport(false);
$('#impReplace').onclick = () => { if (confirm('سي\u064Fحذف جدول الامتحانات الحالي وي\u064Fستبدل بهذا. متابعة؟')) finishImport(true); };
$('#impCancel').onclick = closeImport;

/* ============================ القيود ============================ */
/* لكل معلمة وتاريخ: 'ex' عذر، 'blk' ممنوع (مادتها)، 'soft' ي\u064Fفض\u0651ل الإبعاد، '' متاح */
function buildConstraints() {
  const dates = examDates(), s = S.settings, C = {};
  for (const t of S.teachers) {
    const m = C[t.id] = {};
    (S.excuses[t.id] || []).forEach(d => m[d] = 'ex');
    if (!t.subject) continue;
    const own = [...new Set(S.exams.filter(e => subjectMatch(t.subject, e.subject) && gradeMatch(t.grades, e.grade)).map(e => e.date))];
    for (const d of own) {
      const i = dates.indexOf(d); if (i < 0) continue;
      const mark = (j, v) => { const dd = dates[j]; if (!dd || m[dd] === 'ex' || m[dd] === 'blk' || (m[dd] === 'blk2' && v !== 'blk')) return; m[dd] = v; };
      if (s.blockSame) mark(i, 'blk'); else mark(i, 'soft');
      if (s.blockNext) mark(i + 1, 'blk'); else mark(i + 1, 'soft');
      if (s.blockNext) for (let k = 2; k <= 1 + (+s.blockMore || 0); k++) mark(i + k, 'blk2');
      for (let k = 2; k <= 1 + (+s.blockMore || 0) + (+s.avoidExtra || 0); k++) mark(i + k, 'soft');
    }
    // تفريغها بعد امتحان مادتها: ت\u064Fفض\u0651ل مراقباتها في الأيام التي قبل امتحانها
    if (s.freeAfter && own.length) {
      const last = Math.max(...own.map(d => dates.indexOf(d)));
      for (let j = last + 1; j < dates.length; j++) if (!m[dates[j]]) m[dates[j]] = 'late';
    }
  }
  return C;
}
function floorNamesOn(date) { return splitList(dayCfg(date).floor); }
function floorTeacherIds(date) {
  const names = floorNamesOn(date).map(normName);
  return S.teachers.filter(t => names.includes(normName(t.name))).map(t => t.id);
}

/* ============================ الأعذار ============================ */
function renderExcuses() {
  const dates = examDates(), C = buildConstraints(), q = norm($('#xSearch').value);
  if (!dates.length || !S.teachers.length) { $('#xTable').innerHTML = '<tr><td>أضيفي المعلمات وجدول الامتحانات أولا\u064B.</td></tr>'; return; }
  $('#xTable').innerHTML = `<tr><th>المعلمة</th>${dates.map(d => `<th>${dayName(d)}<br><small>${fmtDate(d)}</small></th>`).join('')}</tr>` +
    S.teachers.filter(t => !q || norm(t.name).includes(q)).map(t => `<tr data-id="${t.id}"><td>${esc(t.name)} <small class="hint">${esc(t.subject)}</small>${t.exempt ? ' <span class="tag">مستثناة</span>' : ''}</td>` +
      dates.map(d => { const v = C[t.id][d] || ''; return `<td class="c ${v}" data-d="${d}" title="${v === 'ex' ? 'عذر' : v === 'blk' ? 'يوم مادتها/تصحيح' : v === 'soft' ? 'ي\u064Fفض\u0651ل الإبعاد' : v === 'late' ? 'بعد امتحان مادتها — ي\u064Fفض\u0651ل تفريغها' : v === 'blk2' ? 'يوم تفريغ إضافي بعد امتحانها' : 'متاحة'}">${{ ex: '🚫', blk: '📘', blk2: '📗', soft: '⏳', late: '·' }[v] || ''}</td>`; }).join('') + '</tr>').join('');
}
$('#xSearch').addEventListener('input', renderExcuses);
$('#xTable').addEventListener('click', e => {
  const td = e.target.closest('td.c'); if (!td) return;
  const id = td.closest('tr').dataset.id, d = td.dataset.d, list = S.excuses[id] = S.excuses[id] || [];
  const i = list.indexOf(d); if (i >= 0) list.splice(i, 1); else list.push(d);
  save(); renderExcuses();
});

/* ============================ أيام المراقبة حسب المادة ============================ */
const SKILL_RE = /فن|بصري|موسيق|بدني|رياضيه$|الرياضه|تقني|معلومات|حاسوب|حاسب|مهارات|حياتي|تشكيل|اقتصاد منزلي/;
const subjKey = t => (t.subject || '').trim() || 'بدون مادة';
function isSkill(subj) { const o = S.settings.skillSubj?.[subj]; return o != null ? o : subj !== 'بدون مادة' && SKILL_RE.test(norm(subj)); }
function autoFloorOf(x) {
  const s = S.settings;
  return !floorNamesOn(x.date).length && s.floorAuto > 0 && (x.period === [...new Set(S.exams.filter(e => e.date === x.date).map(e => e.period || '1'))].sort()[0]) ? +s.floorAuto : 0;
}
/* عدد الأيام المستهدف لكل معلمة: مخصص للمعلمة ← مخصص للمادة ← المواد المهارية (المعدل + زيادة) ← الباقي بالتساوي */
function planTargets() {
  const s = S.settings, pool = S.teachers.filter(t => !t.exempt && t.name.trim()), sess = sessions();
  let N = sess.reduce((a, x) => a + hallsFor(x.date).reduce((b, h) => b + (+h.per || 1), 0) + autoFloorOf(x), 0);
  if (s.floorCounts) for (const d of examDates()) N += floorTeacherIds(d).filter(id => pool.some(t => t.id === id)).length;
  const q = {}, kind = {};
  pool.forEach(t => { const v = +t.quota > 0 ? +t.quota : +(s.subjQuota?.[subjKey(t)]) > 0 ? +s.subjQuota[subjKey(t)] : 0; if (v) { q[t.id] = v; kind[t.id] = +t.quota > 0 ? 'teacher' : 'subject'; } });
  const rest = pool.filter(t => !q[t.id]), F = Object.values(q).reduce((a, b) => a + b, 0);
  const avgAll = rest.length ? Math.max(0, N - F) / rest.length : 0;
  const skills = s.skillOn ? rest.filter(t => isSkill(subjKey(t))) : [];
  if (skills.length && skills.length < rest.length) {
    const sq = Math.max(1, Math.round(avgAll) + (+s.skillExtra || 0));
    skills.forEach(t => { q[t.id] = sq; kind[t.id] = 'skill'; });
  }
  const regular = rest.filter(t => !q[t.id]), F2 = Object.values(q).reduce((a, b) => a + b, 0);
  return { N, q, kind, avg: regular.length ? Math.max(0, N - F2) / regular.length : 0, pool };
}
/* عدد المراقبات لكل امتحان: خيار واحد — «مراقبتان في» صف أو أكثر، والباقي مراقبة واحدة */
function dayGroups(d) {
  const H = hallsFor0(d), gs = [];
  H.forEach(h => { const k = h.g || '*'; if (!gs.includes(k)) gs.push(k); });
  return gs;
}
function renderDayPer() {
  const box = $('#dayPerBox'); if (!box) return;
  const dates = examDates();
  if (!dates.length) { box.innerHTML = '<p class="hint">أضيفي جدول الامتحانات أولا\u064B لتظهر هنا الأيام وموادها.</p>'; return; }
  box.innerHTML = dates.map(d => {
    const ex = S.exams.filter(e => e.date === d), H = hallsFor(d), tot = H.reduce((a, h) => a + (+h.per || 1), 0), G = dayGroups(d);
    const two = H.filter(h => +h.per === 2).length;
    const rows = G.map(g => {
      const hs = H.filter(h => (h.g || '*') === g), sb = g === '*' ? '' : [...new Set(ex.filter(e => gradeNum(e.grade) === gradeNum(g)).map(e => e.subject))].join('، ');
      return `<div class="dp-g"><span class="dp-gl">${g === '*' ? 'القاعات' : esc(g)}${sb ? ` <small>— ${esc(sb)}</small>` : ''}</span>
        <div class="seg chips2">${hs.map(h => `<label class="${+h.per === 2 ? 'on' : ''}" title="${esc(h.name)}"><input type="checkbox" data-hall="${esc(h.name)}"${+h.per === 2 ? ' checked' : ''}>${esc(h.cls || h.name)}</label>`).join('')}</div>
        <span class="dp-q"><button class="btn sm ghost" data-gall="${esc(g)}" data-v="1">الكل مراقبتان</button><button class="btn sm ghost" data-gall="${esc(g)}" data-v="0">الكل مراقبة</button></span></div>`;
    }).join('');
    return `<div class="dp" data-d="${d}"><div class="dp-h"><b>${dayName(d)} ${fmtDate(d)}</b> — <b class="dp-s">${[...new Set(ex.map(e => e.subject))].map(esc).join(' ، ')}</b>
      <span class="dp-t">مراقبتان في <b>${two}</b> من ${H.length} قاعة — المجموع <b>${tot}</b> مراقبة</span></div>${rows}</div>`;
  }).join('');
}
function setTwo(d, fn) {
  const c = dayCfg(d), H = hallsFor(d);
  const set = new Set(H.filter(h => +h.per === 2).map(h => h.name));
  fn(set, H); c.twoHalls = [...set]; delete c.two; delete c.per;
  save(); renderDayPer(); renderSubjQuota();
}
$('#dayPerBox').addEventListener('change', e => {
  const t = e.target; if (t.dataset.hall === undefined) return;
  setTwo(t.closest('.dp').dataset.d, set => t.checked ? set.add(t.dataset.hall) : set.delete(t.dataset.hall));
});
$('#dayPerBox').addEventListener('click', e => {
  const b = e.target.closest('[data-gall]'); if (!b) return;
  setTwo(b.closest('.dp').dataset.d, (set, H) => H.filter(h => (h.g || '*') === b.dataset.gall).forEach(h => b.dataset.v === '1' ? set.add(h.name) : set.delete(h.name)));
});
document.addEventListener('click', e => {
  const b = e.target.closest('[data-allper]'); if (!b) return;
  examDates().forEach(d => { const c = dayCfg(d); c.twoHalls = b.dataset.allper === '2' ? hallsFor0(d).map(h => h.name) : []; delete c.two; delete c.per; }); save(); renderDayPer(); renderSubjQuota();
});
function renderSubjQuota() {
  const s = S.settings, box = $('#sqBox'); if (!box) return;
  $('#s_skillOn').checked = !!s.skillOn; $('#s_skillExtra').value = s.skillExtra;
  if (!S.teachers.length) { box.innerHTML = '<p class="hint">أضيفي المعلمات أولا\u064B لتظهر هنا موادهن.</p>'; return; }
  const T = planTargets(), L = S.plan ? computeLoads() : null, groups = {};
  S.teachers.filter(t => !t.exempt && t.name.trim()).forEach(t => (groups[subjKey(t)] ??= []).push(t));
  const names = Object.keys(groups).sort((a, b) => isSkill(b) - isSkill(a) || a.localeCompare(b, 'ar'));
  box.innerHTML = `<div class="tablewrap" style="max-height:none"><table class="tbl sq"><tr><th>المادة</th><th>المعلمات</th><th>مادة مهارية</th><th>أيام مخصصة<br><small>(فارغ = تلقائي)</small></th><th>المتوقع لكل معلمة</th><th>بعد التوزيع الحالي</th></tr>
    ${names.map(g => {
      const list = groups[g], exp = [...new Set(list.map(t => T.q[t.id] ?? null))], ex = exp.map(v => v == null ? (Math.floor(T.avg) === Math.ceil(T.avg) ? T.avg : Math.floor(T.avg) + ' أو ' + Math.ceil(T.avg)) : v).join(' / ');
      const act = L ? [...new Set(list.map(t => L[t.id].total))].sort((a, b) => a - b) : [];
      return `<tr${isSkill(g) ? ' class="skill"' : ''}><td><b>${esc(g)}</b></td><td class="c">${list.length}</td>
        <td class="c"><input type="checkbox" data-sk="${esc(g)}"${isSkill(g) ? ' checked' : ''}></td>
        <td><input type="number" min="0" max="30" data-sq="${esc(g)}" value="${esc(s.subjQuota?.[g] || '')}" placeholder="تلقائي" style="width:90px"></td>
        <td class="c">${ex} ${list.some(t => T.kind[t.id] === 'teacher') ? '<small class="hint">(بعضهن مخصص فرديا\u064B)</small>' : ''}</td>
        <td class="c">${L ? (act.length > 1 ? act[0] + ' إلى ' + act[act.length - 1] : act[0]) : '<span class="hint">—</span>'}</td></tr>`;
    }).join('')}</table></div>
    <p class="hint">المجموع المطلوب لكل الامتحانات: <b>${T.N}</b> مراقبة. بعد أي تغيير اضغطي «🎲 وز\u0651عي» من جديد.</p>`;
}
$('#s_skillOn').addEventListener('change', e => { S.settings.skillOn = e.target.checked; save(); renderSubjQuota(); });
$('#s_skillExtra').addEventListener('change', e => { S.settings.skillExtra = Math.max(0, +e.target.value || 0); save(); renderSubjQuota(); });
$('#sqBox').addEventListener('change', e => {
  const t = e.target, s = S.settings;
  if (t.dataset.sk !== undefined) { s.skillSubj = s.skillSubj || {}; s.skillSubj[t.dataset.sk] = t.checked; }
  else if (t.dataset.sq !== undefined) { s.subjQuota = s.subjQuota || {}; const v = Math.max(0, +t.value || 0); if (v) s.subjQuota[t.dataset.sq] = v; else delete s.subjQuota[t.dataset.sq]; }
  else return;
  save(); setTimeout(renderSubjQuota, 0);
});

/* ============================ خوارزمية التوزيع ============================ */
function hallsFor(date) {
  const c = dayCfg(date);
  if (Array.isArray(c.twoHalls)) return hallsFor0(date).map(h => ({ ...h, per: c.twoHalls.includes(h.name) ? 2 : 1 }));
  if (Array.isArray(c.two)) return hallsFor0(date).map(h => ({ ...h, per: c.two.includes(h.g || '*') ? 2 : 1 }));
  const dp = +c.per || 0; // من إصدارات سابقة
  return dp ? hallsFor0(date).map(h => ({ ...h, per: dp })) : hallsFor0(date);
}
/* المراقبات الظاهرة فعلا\u064B لكل قاعة (بعد تغيير العدد إلى مراقبة واحدة ت\u064Fهمل الخانة الثانية) */
const visHalls = (x, p) => hallsFor(x.date).map((h, i) => ((p && p.halls[i]) || []).slice(0, +h.per || 1));
function hallsFor0(date) {
  const all = S.settings.halls, cfg = dayCfg(date).halls;
  if (cfg !== '' && cfg != null) return all.slice(0, Math.min(+cfg, all.length));
  // قاعات مرتبطة بالصفوف: نأخذ فقط قاعات الصفوف التي عندها امتحان في هذا اليوم
  if (all.some(h => h.g)) {
    const gs = new Set(S.exams.filter(e => e.date === date).map(e => gradeNum(e.grade)).filter(x => x != null));
    if (gs.size) { const f = all.filter(h => !h.g || gs.has(gradeNum(h.g))); if (f.length) return f; }
  }
  return all;
}
const PEN = { blk2: 6, soft: 2, late: 1 };
/* بصمة كل ما يؤثر في التوزيع: إذا تغي\u0651رت بعد التوزيع ننب\u0651ه لإعادة التوزيع */
function planSig() {
  const { school, title, manager, banner, ...st } = S.settings;
  return JSON.stringify([st, S.days, S.exams.map(e => [e.date, e.period, e.grade, e.subject]), S.teachers.map(t => [t.id, t.subject, t.grades, t.exempt, t.quota]), S.excuses]);
}
function staleNote() {
  return S.plan && S.planSig && S.planSig !== planSig() ? `<div class="warn">🔄 غي\u0651رت\u0650 الإعدادات أو الأعذار أو الامتحانات بعد آخر توزيع. اضغطي <b>«🎲 وز\u0651عي»</b> ليرجع التوزيع حسب اختياراتك الجديدة.</div>` : '';
}
function distribute() {
  const s = S.settings, sess = sessions(), C = buildConstraints();
  const pool = S.teachers.filter(t => !t.exempt && t.name.trim());
  if (!sess.length) return toast('أدخلي جدول الامتحانات أولا\u064B');
  if (!pool.length) return toast('أضيفي المعلمات أولا\u064B');

  const load = Object.fromEntries(pool.map(t => [t.id, 0]));
  const byDate = Object.fromEntries(pool.map(t => [t.id, new Set()]));
  const plan = {};
  // مراقبات الدور المكتوبات يدويا\u064B
  const floorOf = {};
  for (const d of examDates()) {
    floorOf[d] = floorTeacherIds(d);
    if (s.floorCounts) floorOf[d].forEach(id => { if (id in load) { load[id]++; byDate[id].add(d); } });
  }
  const need = {}, assigned = {};
  for (const x of sess) {
    const autoFloor = autoFloorOf(x);
    x.autoFloor = autoFloor;
    need[x.key] = hallsFor(x.date).reduce((a, h) => a + (+h.per || 1), 0) + autoFloor;
    assigned[x.key] = [];
  }
  let relax = false;
  const eligible = (tid, x) => {
    const c = C[tid]?.[x.date];
    if (c === 'ex' || c === 'blk' || (c === 'blk2' && !relax)) return false;
    if (floorOf[x.date].includes(tid)) return false;
    if (assigned[x.key].includes(tid)) return false;
    if (s.onePerDay && byDate[tid].has(x.date)) return false;
    return true;
  };
  const cap = s.maxPer > 0 ? s.maxPer : Infinity;
  const totalNeed = () => Object.values(need).reduce((a, b) => a + b, 0);
  // نصيب مخصص لبعض المعلمات (مثلا\u064B المواد المهارية أكثر): ي\u064Fعطى أولا\u064B ثم يوز\u064E\u0651ع الباقي بالتساوي على البقية
  const TG = planTargets(), quotaOf = t => TG.q[t.id] || 0, fixed = new Set(pool.filter(quotaOf).map(t => t.id));
  const capOf = id => fixed.has(id) ? quotaOf(teacherById(id)) : cap;
  const free = pool.filter(t => !fixed.has(t.id));
  // جولات: الجولة r تعطي كل معلمة نصيبها رقم r قبل أن تأخذ أي معلمة النصيب r+1
  for (const grp of [pool.filter(t => fixed.has(t.id)), free]) for (let r = 1; totalNeed() > 0 && r <= Math.min(Math.max(0, ...grp.map(t => capOf(t.id))), 60); r++) {
    let progress = true;
    while (progress && totalNeed() > 0) {
      progress = false;
      // الأكثر تقييدا\u064B أولا\u064B (أقل عدد أيام متاحة)، ثم عشوائي
      const order = shuffle(grp.filter(t => load[t.id] < r && load[t.id] < capOf(t.id))).map(t => ({ t, opts: sess.filter(x => need[x.key] > 0 && eligible(t.id, x)).length }))
        .sort((a, b) => a.opts - b.opts).map(o => o.t);
      for (const t of order) {
        if (load[t.id] >= r) continue;
        const opts = sess.filter(x => need[x.key] > 0 && eligible(t.id, x));
        if (!opts.length) continue;
        // الأقل عقوبة، ثم الأكثر حاجة نسبة\u064B إلى عدد المتاحات له
        const supply = x => pool.filter(o => load[o.id] < capOf(o.id) && eligible(o.id, x)).length || 1;
        const pen = x => PEN[C[t.id]?.[x.date]] || 0;
        const best = shuffle(opts).map(x => ({ x, p: pen(x), q: need[x.key] / supply(x) })).sort((a, b) => a.p - b.p || b.q - a.q)[0].x;
        assigned[best.key].push(t.id); need[best.key]--; load[t.id]++; byDate[t.id].add(best.date); progress = true;
        if (!totalNeed()) break;
      }
    }
  }
  // موازنة: نقل مراقبة من صاحبة النصيب الأعلى إلى صاحبة النصيب الأقل متى أمكن
  for (let iter = 0; iter < 500; iter++) {
    const sorted = [...free].sort((a, b) => load[a.id] - load[b.id]);
    let moved = false;
    for (const lo of sorted) {
      for (const hi of [...sorted].reverse()) {
        if (load[hi.id] - load[lo.id] < 2) break;
        const x = sess.find(x => assigned[x.key].includes(hi.id) && eligible(lo.id, x) && !PEN[C[lo.id]?.[x.date]])
          || sess.find(x => assigned[x.key].includes(hi.id) && eligible(lo.id, x));
        if (!x) continue;
        const a = assigned[x.key]; a[a.indexOf(hi.id)] = lo.id;
        load[hi.id]--; load[lo.id]++; if (!sess.some(y => y.date === x.date && assigned[y.key].includes(hi.id))) byDate[hi.id].delete(x.date); byDate[lo.id].add(x.date);
        moved = true; break;
      }
      if (moved) break;
    }
    if (!moved) {
      // نقل على مرحلتين: الأقل تأخذ من الوسطى، والوسطى تأخذ من الأعلى
      outer: for (const lo of sorted) for (const x of sess) {
        if (!eligible(lo.id, x)) continue;
        for (const mid of assigned[x.key]) {
          if (fixed.has(mid) || load[mid] !== load[lo.id] + 1) continue;
          for (const y of sess) {
            const hiId = assigned[y.key].find(h => !fixed.has(h) && load[h] - load[lo.id] >= 2);
            if (y.date === x.date || !hiId) continue;
            if (!eligible(mid, y)) continue;
            const ax = assigned[x.key], ay = assigned[y.key];
            ax[ax.indexOf(mid)] = lo.id; ay[ay.indexOf(hiId)] = mid;
            load[lo.id]++; load[hiId]--;
            byDate[lo.id].add(x.date); byDate[mid].add(y.date);
            if (!sess.some(z => z.date === x.date && assigned[z.key].includes(mid))) byDate[mid].delete(x.date);
            if (!sess.some(z => z.date === y.date && assigned[z.key].includes(hiId))) byDate[hiId].delete(y.date);
            moved = true; break outer;
          }
        }
      }
    }
    if (!moved) break;
  }
  // إذا بقيت خانات فارغة بسبب أيام التفريغ الإضافية: نستعين بأقل المعلمات نصيبا\u064B
  let relaxed = 0;
  if (totalNeed() > 0) {
    relax = true;
    for (const x of sess) while (need[x.key] > 0) {
      const c = pool.filter(t => load[t.id] < capOf(t.id) && eligible(t.id, x)).sort((a, b) => load[a.id] - load[b.id])[0];
      if (!c) break;
      assigned[x.key].push(c.id); need[x.key]--; load[c.id]++; byDate[c.id].add(x.date); if (C[c.id]?.[x.date] === 'blk2') relaxed++;
    }
    relax = false;
  }
  // تبديل بين معلمتين (دون تغيير العدد) إذا جعل كل واحدة أقرب إلى أيام ما قبل امتحانها
  const pn = (id, d) => PEN[C[id]?.[d]] || 0, onDate = (id, d) => sess.some(z => z.date === d && assigned[z.key].includes(id));
  const okAt = (id, y) => { const c = C[id]?.[y.date]; return c !== 'ex' && c !== 'blk' && c !== 'blk2' && !floorOf[y.date].includes(id) && !onDate(id, y.date); };
  for (let pass = 0; pass < 40; pass++) {
    let improved = false;
    for (const x of sess) for (const y of sess) {
      if (x.date === y.date) continue;
      for (const a of [...assigned[x.key]]) {
        if (!pn(a, x.date)) continue;
        for (const b of [...assigned[y.key]]) {
          if (a === b || !assigned[x.key].includes(a)) continue;
          const gain = pn(a, x.date) + pn(b, y.date) - pn(a, y.date) - pn(b, x.date);
          if (gain <= 0 || !okAt(a, y) || !okAt(b, x)) continue;
          const ax = assigned[x.key], ay = assigned[y.key];
          ax[ax.indexOf(a)] = b; ay[ay.indexOf(b)] = a; improved = true; break;
        }
      }
    }
    if (!improved) break;
  }
  // توزيع المعي\u0651نات على القاعات
  // المعلمة لا تتكرر في نفس القاعة: مطابقة بين الخانات والمعلمات تتجنب القاعات التي راقبت فيها سابقا\u064B
  const usedHall = {};
  for (const x of sess) {
    const ids = shuffle(assigned[x.key]);
    const floor = ids.splice(0, Math.min(x.autoFloor, ids.length));
    const H = hallsFor(x.date), slots = [];
    H.forEach((h, i) => { for (let k = 0; k < (+h.per || 1); k++) slots.push([i, h.name]); });
    const ok = (id, sl) => !(usedHall[id] && usedHall[id].has(sl[1]));
    const slotOf = new Array(slots.length).fill(-1); // slot -> index in ids
    const tryAssign = (u, seen) => {
      for (let v = 0; v < slots.length; v++) {
        if (seen[v] || !ok(ids[u], slots[v])) continue; seen[v] = 1;
        if (slotOf[v] < 0 || tryAssign(slotOf[v], seen)) { slotOf[v] = u; return true; }
      }
      return false;
    };
    ids.forEach((_, u) => tryAssign(u, {}));
    const placed = new Set(slotOf.filter(u => u >= 0)), rest = ids.map((_, u) => u).filter(u => !placed.has(u));
    slots.forEach((_, v) => { if (slotOf[v] < 0 && rest.length) slotOf[v] = rest.shift(); });
    const halls = H.map(h => Array(+h.per || 1).fill(''));
    const cnt = H.map(() => 0);
    slots.forEach((sl, v) => { const id = slotOf[v] >= 0 ? ids[slotOf[v]] : ''; halls[sl[0]][cnt[sl[0]]++] = id; if (id) (usedHall[id] ||= new Set()).add(sl[1]); });
    plan[x.key] = { halls, floor };
  }
  S.plan = plan; S.planSig = planSig(); save();
  const missing = totalNeed();
  toast((missing ? `⚠\uFE0F تم التوزيع لكن بقيت ${missing} خانة فارغة — راجعي التنبيهات` : '✅ تم التوزيع بنجاح') + (relaxed ? ` — لم يكف\u0650 العدد فراقبت ${relaxed} معلمة في يوم تفريغها الإضافي` : ''), relaxed ? 7000 : 4000);
  renderPlan(); if ($('#tab-board').classList.contains('active')) renderBoard(); renderSubjQuota();
}
$('#distBtn').onclick = () => { if (S.plan && Object.keys(S.plan).length && !confirm('سي\u064Fعاد التوزيع من جديد وست\u064Fمسح التعديلات اليدوية. متابعة؟')) return; distribute(); };

/* حساب الأنصبة من الخطة الحالية (بعد التعديل اليدوي) */
function computeLoads() {
  const L = Object.fromEntries(S.teachers.map(t => [t.id, { halls: [], floor: [] }]));
  for (const x of sessions()) {
    const p = S.plan?.[x.key]; if (!p) continue;
    visHalls(x, p).forEach((h, hi) => h.forEach(id => id && L[id] && L[id].halls.push({ date: x.date, period: x.period, hall: hallLabel(hallsFor(x.date)[hi]) })));
    (p.floor || []).forEach(id => L[id] && L[id].floor.push({ date: x.date, period: x.period }));
  }
  for (const d of examDates()) floorTeacherIds(d).forEach(id => L[id] && L[id].floor.push({ date: d, period: '', manual: true }));
  for (const id in L) L[id].total = L[id].halls.length + (S.settings.floorCounts ? L[id].floor.length : 0);
  return L;
}
function planIssues() {
  const C = buildConstraints(), out = [], bad = new Set(), hallSeen = {};
  for (const x of sessions()) {
    const p = S.plan?.[x.key]; if (!p) { out.push(`${dayName(x.date)} ${fmtDate(x.date)}: لم ي\u064Fوز\u064E\u0651ع بعد (اضغطي وز\u0651عي)`); continue; }
    const seen = {}, floors = floorTeacherIds(x.date);
    visHalls(x, p).forEach((h, hi) => h.forEach((id, k) => {
      const where = `${dayName(x.date)} ${fmtDate(x.date)} — ${hallsFor(x.date)[hi]?.name || 'قاعة'}`;
      if (!id) { out.push(`${where}: خانة فارغة`); return; }
      const t = teacherById(id), c = C[id]?.[x.date];
      if (!t) return;
      if (c === 'ex') { out.push(`${where}: ${t.name} عندها عذر`); bad.add(x.key + hi + k); }
      if (c === 'blk') { out.push(`${where}: ${t.name} يوم مادتها/تصحيح`); bad.add(x.key + hi + k); }
      if (floors.includes(id)) { out.push(`${where}: ${t.name} مراقبة دور في نفس اليوم`); bad.add(x.key + hi + k); }
      if (seen[id]) { out.push(`${where}: ${t.name} مكررة في نفس الفترة`); bad.add(x.key + hi + k); }
      seen[id] = 1;
      const hk = id + '|' + (hallsFor(x.date)[hi]?.name || hi);
      if (hallSeen[hk]) { out.push(`${where}: ${t.name} راقبت في هذه القاعة من قبل (${hallSeen[hk]})`); bad.add(x.key + hi + k); }
      else hallSeen[hk] = `${dayName(x.date)} ${fmtDate(x.date)}`;
    }));
  }
  return { out, bad };
}

/* ============================ عرض التوزيع ============================ */
function examsLine(x) { return x.exams.map(e => `${e.grade ? esc(e.grade) + ': ' : ''}${esc(e.subject)}${e.time ? ` (${esc(e.time)})` : ''}`).join(' • '); }
function sessLabel(x) { return `${dayName(x.date)} ${fmtDate(x.date)}${periodsOn(x.date) > 1 ? ' — الفترة ' + x.period : ''}`; }
function teacherOptions(sel, L) {
  return `<option value="">— فارغة —</option>` + [...S.teachers].filter(t => !t.exempt || t.id === sel).sort((a, b) => a.name.localeCompare(b.name, 'ar'))
    .map(t => `<option value="${t.id}"${t.id === sel ? ' selected' : ''}>${esc(t.name)} (${L[t.id]?.total ?? 0})</option>`).join('');
}
function renderPlan() {
  const sess = sessions();
  if (!S.plan) { $('#pDays').innerHTML = `<div class="card"><p>اضغطي <b>«وز\u0651عي المراقبة»</b> لإنشاء الجدول. يمكنك بعدها تعديل أي خانة يدويا\u064B.</p></div>`; $('#pLoads').innerHTML = ''; $('#pWarnings').innerHTML = ''; return; }
  const L = computeLoads(), { out, bad } = planIssues();
  $('#pWarnings').innerHTML = staleNote() + (out.length ? `<div class="warn"><b>⚠\uFE0F تنبيهات (${out.length}):</b><ul>${out.slice(0, 30).map(w => `<li>${esc(w)}</li>`).join('')}${out.length > 30 ? '<li>…</li>' : ''}</ul></div>` : `<div class="ok">✅ التوزيع سليم: لا تعارضات.</div>`);
  $('#pDays').innerHTML = sess.map(x => {
    const p = S.plan[x.key] || { halls: [], floor: [] }, halls = hallsFor(x.date), maxPer = Math.max(1, ...halls.map(h => +h.per || 1));
    const floorTxt = floorNamesOn(x.date).concat((p.floor || []).map(id => teacherById(id)?.name || '')).filter(Boolean);
    return `<div class="card day" data-k="${x.key}">
      <div class="head"><h2>📅 ${sessLabel(x)}</h2><button class="btn sm ghost" data-print="${x.key}">🖨\uFE0F طباعة هذا اليوم / PDF</button></div>
      <div class="exams">${examsLine(x)}</div>
      <div class="tablewrap" style="max-height:none"><table class="tbl"><tr><th class="num">#</th><th>القاعة</th>${halls.some(h => h.cls) ? '<th>الصف</th>' : ''}${Array.from({ length: maxPer }, (_, i) => `<th>المراقبة ${maxPer > 1 ? (i ? 'الثانية' : 'الأولى') : ''}</th>`).join('')}</tr>
      ${halls.map((h, hi) => `<tr><td class="num">${hi + 1}</td><td>${esc(h.name)}</td>${halls.some(h => h.cls) ? `<td>${esc(h.cls || '')}</td>` : ''}${Array.from({ length: maxPer }, (_, k) => k < (+h.per || 1) ? `<td class="${bad.has(x.key + hi + k) ? 'bad' : ''}"><select data-h="${hi}" data-p="${k}">${teacherOptions(p.halls[hi]?.[k] || '', L)}</select></td>` : '<td>—</td>').join('')}</tr>`).join('')}
      </table></div>
      <p><b>مراقبات الدور:</b> ${floorTxt.length ? floorTxt.map(n => `<span class="tag on">${esc(n)}</span>`).join(' ') : '<span class="hint">لا يوجد (ت\u064Fكتب في تبويب جدول الامتحانات)</span>'}</p>
    </div>`;
  }).join('');
  // الأنصبة
  const rows = S.teachers.filter(t => !t.exempt).map(t => ({ t, l: L[t.id] })).sort((a, b) => b.l.total - a.l.total || a.t.name.localeCompare(b.t.name, 'ar'));
  const tot = rows.map(r => r.l.total), mx = Math.max(0, ...tot), mn = Math.min(...tot, Infinity);
  $('#pLoads').innerHTML = `<p class="hint">أعلى نصيب: <b>${mx}</b> — أقل نصيب: <b>${isFinite(mn) ? mn : 0}</b>. (الفرق الطبيعي بسبب الأعذار وأيام المواد لا يتجاوز 1 غالبا\u064B)</p>
    <div class="tablewrap"><table class="tbl"><tr><th class="num">#</th><th>المعلمة</th><th>المادة</th><th>العدد</th><th>الأيام</th></tr>
    ${rows.map((r, i) => `<tr><td class="num">${i + 1}</td><td>${esc(r.t.name)}</td><td>${esc(r.t.subject)}</td><td class="${r.l.total === mx && mx - mn > 1 ? 'load-hi' : r.l.total === mn && mx - mn > 1 ? 'load-lo' : ''}">${r.l.total}</td>
      <td>${r.l.halls.map(h => `<span class="tag">${dayName(h.date)} ${fmtDate(h.date)} · ${esc(h.hall)}</span>`).join('')}${r.l.floor.map(f => `<span class="tag on">${dayName(f.date)} ${fmtDate(f.date)} · دور</span>`).join('')}</td></tr>`).join('')}</table></div>`;
}
$('#pDays').addEventListener('change', e => {
  const sel = e.target.closest('select[data-h]'); if (!sel) return;
  const k = sel.closest('[data-k]').dataset.k, p = S.plan[k];
  p.halls[+sel.dataset.h][+sel.dataset.p] = sel.value; save(); renderPlan();
});
$('#pDays').addEventListener('click', e => { const b = e.target.closest('[data-print]'); if (b) printSessions([b.dataset.print]); });
$('#pAllBtn').onclick = () => { if (!S.plan) return toast('وز\u0651عي أولا\u064B'); printSessions(sessions().map(x => x.key)); };
$('#pTeachBtn').onclick = () => { if (!S.plan) return toast('وز\u0651عي أولا\u064B'); printTeachers(); };

/* ============================ كشاف التوزيع ============================ */
function hallShort(n) { const m = String(n || '').match(/\d+/); return m ? 'ق' + m[0] : String(n || '').slice(0, 6); }
function renderBoard() {
  const box = $('#bBoard'), sess = sessions();
  if (!sess.length || !S.teachers.length) { box.innerHTML = '<p class="hint">أضيفي المعلمات وجدول الامتحانات أولا\u064B.</p>'; return; }
  if (!S.plan) { box.innerHTML = '<p>اضغطي <b>«🎲 وز\u0651عي تلقائيا\u064B»</b> أولا\u064B، ثم عد\u0651لي التظليل كما تريدين.</p>'; return; }
  const scroll = box.querySelector('.tablewrap'), sx = scroll ? [scroll.scrollLeft, scroll.scrollTop] : null;
  const C = buildConstraints(), L = computeLoads(), TG = planTargets();
  const teachers = S.teachers.filter(t => !t.exempt && t.name.trim());
  const groups = {}; teachers.forEach(t => (groups[t.subject.trim() || 'بدون مادة'] ??= []).push(t));
  const gNames = Object.keys(groups).sort((a, b) => (a === 'بدون مادة') - (b === 'بدون مادة') || a.localeCompare(b, 'ar'));
  const head = sess.map(x => {
    const p = S.plan[x.key] || { halls: [] }, need = hallsFor(x.date).reduce((a, h) => a + (+h.per || 1), 0), got = visHalls(x, p).flat().filter(Boolean).length;
    return `<th class="bday"><div>${dayName(x.date)}</div><small>${fmtDate(x.date)}${periodsOn(x.date) > 1 ? ' · ف' + x.period : ''}</small>
      <div class="bex">${x.exams.map(e => esc(e.subject)).filter((v, i, a) => a.indexOf(v) === i).join('<br>')}</div><span class="cnt ${got < need ? 'need' : 'full'}">${got}/${need}</span></th>`;
  }).join('');
  const cell = (t, x) => {
    const p = S.plan[x.key] || { halls: [], floor: [] }, hi = visHalls(x, p).findIndex(h => h.includes(t.id)), c = C[t.id]?.[x.date] || '';
    const manualFloor = floorTeacherIds(x.date).includes(t.id);
    if (hi >= 0) return `<td class="bc on" data-t="${t.id}" data-k="${x.key}" title="${esc(hallLabel(hallsFor(x.date)[hi]))} — اضغطي للإزالة">${esc(hallShort(hallsFor(x.date)[hi]?.name))}</td>`;
    if ((p.floor || []).includes(t.id)) return `<td class="bc fl" data-t="${t.id}" data-k="${x.key}" title="مراقبة دور — اضغطي للإزالة">دور</td>`;
    if (manualFloor) return `<td class="bc fl fixed" title="مراقبة دور (من تبويب الامتحانات)">دور</td>`;
    return `<td class="bc ${c}" data-t="${t.id}" data-k="${x.key}" title="${c === 'ex' ? 'عذر' : c === 'blk' ? 'يوم مادتها / اليوم التالي' : c === 'soft' ? 'ي\u064Fفض\u0651ل إبعادها (تصحيح)' : c === 'late' ? 'بعد امتحان مادتها — ي\u064Fفض\u0651ل تفريغها' : c === 'blk2' ? 'يوم تفريغ إضافي بعد امتحانها' : 'اضغطي للإضافة'}">${{ ex: '🚫', blk: '📘', blk2: '📗', soft: '⏳', late: '·' }[c] || ''}</td>`;
  };
  const cols = sess.length + 3;
  box.innerHTML = staleNote() + `<div class="tablewrap board"><table class="tbl btbl"><thead><tr><th class="bname">المعلمة</th>${head}<th>المجموع</th><th>أيام مخصصة</th></tr></thead><tbody>
    ${gNames.map(g => {
      const list = groups[g].sort((a, b) => a.name.localeCompare(b.name, 'ar')), sk = isSkill(g);
      return `<tr class="grp"><td class="bname"><b>${esc(g)}</b> <small>(${list.length})</small>${sk ? ' <span class="tag on">مهارية</span>' : ''}</td><td colspan="${cols - 2}"></td><td><input type="number" min="0" max="30" data-gq="${esc(g)}" value="${esc(S.settings.subjQuota?.[g] || '')}" placeholder="${sk && TG.kind[list[0].id] === 'skill' ? 'تلقائي ' + TG.q[list[0].id] : 'تلقائي'}" title="عدد أيام المراقبة لكل معلمات هذه المادة"></td></tr>` +
        list.map(t => { const tot = L[t.id]?.total ?? 0, q = TG.q[t.id] || 0;
          return `<tr><td class="bname">${esc(t.name)}</td>${sess.map(x => cell(t, x)).join('')}<td class="btot${q && tot !== q ? ' off' : ''}">${tot}${q ? `<small>/${q}</small>` : ''}</td><td><input type="number" min="0" max="30" data-q="${t.id}" value="${esc(+t.quota > 0 ? t.quota : '')}" placeholder="${q ? 'تلقائي ' + q : 'تلقائي'}"></td></tr>`; }).join('');
    }).join('')}</tbody></table></div>`;
  if (sx) { const w = box.querySelector('.tablewrap'); w.scrollLeft = sx[0]; w.scrollTop = sx[1]; }
}
$('#bBoard').addEventListener('click', e => {
  const td = e.target.closest('td.bc[data-t]'); if (!td) return;
  const tid = td.dataset.t, x = sessions().find(s => s.key === td.dataset.k), p = S.plan[x.key] ||= { halls: hallsFor(x.date).map(h => Array(+h.per || 1).fill('')), floor: [] };
  const t = teacherById(tid);
  const hi = visHalls(x, p).findIndex(h => h.includes(tid));
  if (hi >= 0) { const h = p.halls[hi]; h[h.indexOf(tid)] = ''; }
  else if ((p.floor || []).includes(tid)) p.floor = p.floor.filter(i => i !== tid);
  else {
    const halls = hallsFor(x.date);
    while (p.halls.length < halls.length) p.halls.push([]);
    const usedBy = new Set(sessions().filter(z => z.key !== x.key).flatMap(z => visHalls(z, S.plan[z.key]).map((a, i) => a.includes(tid) ? hallsFor(z.date)[i]?.name : null)).filter(Boolean));
    let slot = null, slot2 = null; halls.forEach((h, i) => { for (let k = 0; k < (+h.per || 1); k++) if (!p.halls[i][k]) { if (!slot && !usedBy.has(h.name)) slot = [i, k]; if (!slot2) slot2 = [i, k]; } });
    slot = slot || slot2;
    if (!slot) return toast('هذا اليوم مكتمل ✋ اضغطي أولا\u064B على معلمة مظللة في نفس العمود لإزالتها، ثم اضغطي على البديلة.', 5000);
    const c = buildConstraints()[tid]?.[x.date];
    if (c === 'ex' && !confirm(`${t.name} عندها عذر في هذا اليوم. إضافتها رغم ذلك؟`)) return;
    if (c === 'blk2' && !confirm(`هذا من أيام تفريغ ${t.name} بعد امتحان مادتها. إضافتها رغم ذلك؟`)) return;
    if (c === 'blk' && !confirm(`هذا يوم امتحان مادة ${t.name} أو اليوم التالي له. إضافتها رغم ذلك؟`)) return;
    p.halls[slot[0]][slot[1]] = tid;
  }
  save(); renderBoard();
});
$('#bBoard').addEventListener('change', e => {
  const t = e.target, v = t.value === '' ? '' : Math.max(0, +t.value || 0);
  if (t.dataset.q) { teacherById(t.dataset.q).quota = v; }
  else if (t.dataset.gq !== undefined) { const sq = S.settings.subjQuota ||= {}; if (v) sq[t.dataset.gq] = v; else delete sq[t.dataset.gq]; }
  else return;
  save(); setTimeout(renderBoard, 0); toast('ح\u064Fفظ. اضغطي «🎲 وز\u0651عي تلقائيا\u064B» ليطب\u0651ق التوزيع الأيام المخصصة.', 4000);
});
$('#bDist').onclick = () => $('#distBtn').click();
$('#bPrint').onclick = () => { if (!S.plan) return toast('وز\u0651عي أولا\u064B'); printTeachers(); };

/* ============================ الطباعة ============================ */
function printHead(sub) {
  const s = S.settings;
  return `<div class="ph">${s.banner ? `<img class="pbanner" src="${s.banner}" alt="">` : s.school ? `<div class="s">${esc(s.school)}</div>` : ''}${s.title ? `<div class="t">${esc(s.title)}</div>` : ''}<div class="d">${sub}</div></div>`;
}
function printFoot() {
  const s = S.settings;
  return `<div class="pfoot"><span></span><span>مديرة المدرسة: ${s.manager ? esc(s.manager) : '................................'}<br><br>التوقيع: ................................</span></div>`;
}
function doPrint(html, title) {
  $('#print').innerHTML = html;
  const old = document.title; document.title = title || old;
  setTimeout(() => { window.print(); document.title = old; }, 50);
}
function printSessions(keys) {
  const all = sessions().filter(x => keys.includes(x.key));
  const html = all.map(x => {
    const p = S.plan?.[x.key] || { halls: [], floor: [] }, halls = hallsFor(x.date), maxPer = Math.max(1, ...halls.map(h => +h.per || 1));
    const floor = floorNamesOn(x.date).concat((p.floor || []).map(id => teacherById(id)?.name || '')).filter(Boolean);
    const small = (maxPer > 1 ? ' two' : '') + (halls.length > 22 || (maxPer > 1 && halls.length > 16) ? ' tiny' : halls.length > 14 || maxPer > 1 ? ' small' : '');
    return `<div class="pg">${printHead('جدول المراقبة اليومي — ' + sessLabel(x))}
      <div class="pex">${examsLine(x)}</div>
      <div class="pbody"><table class="pt${small}"><tr><th>م</th><th>القاعة</th>${halls.some(h => h.cls) ? '<th>الصف</th>' : ''}${Array.from({ length: maxPer }, (_, i) => `<th>${maxPer > 1 ? (i ? 'المراقبة الثانية' : 'المراقبة الأولى') : 'المراقبة'}</th><th>التوقيع</th>`).join('')}</tr>
      ${halls.map((h, hi) => `<tr><td>${hi + 1}</td><td>${esc(h.name)}</td>${halls.some(h => h.cls) ? `<td class="cls">${esc(h.cls || '')}</td>` : ''}${Array.from({ length: maxPer }, (_, k) => k < (+h.per || 1) ? `<td class="nm">${esc(teacherById(p.halls[hi]?.[k])?.name || '')}</td><td class="sig"></td>` : '<td>—</td><td class="sig"></td>').join('')}</tr>`).join('')}
      </table></div>
      <div class="pfloor"><b>مراقبات الدور:</b> ${floor.length ? floor.map(esc).join(' ، ') : '................................'}</div>
      ${printFoot()}</div>`;
  }).join('');
  doPrint(html, all.length === 1 ? `جدول المراقبة ${fmtDate(all[0].date).replace(/\//g, '-')}` : 'جدول المراقبة');
}
function printTeachers() {
  const L = computeLoads(), dates = examDates();
  const rows = S.teachers.filter(t => !t.exempt).sort((a, b) => a.name.localeCompare(b.name, 'ar'));
  const html = `<div class="pg land">${printHead('كشف مراقبة المعلمات')}
    <div class="pbody"><table class="pt small"><tr><th>م</th><th>المعلمة</th>${dates.map(d => `<th>${dayName(d)}<br>${fmtDate(d)}</th>`).join('')}<th>العدد</th><th>التوقيع</th></tr>
    ${rows.map((t, i) => `<tr><td>${i + 1}</td><td style="text-align:right">${esc(t.name)}</td>${dates.map(d => {
      const h = L[t.id].halls.filter(x => x.date === d).map(x => x.hall), f = L[t.id].floor.some(x => x.date === d);
      return `<td>${h.map(esc).join('<br>')}${f ? 'دور' : ''}</td>`;
    }).join('')}<td>${L[t.id].total}</td><td></td></tr>`).join('')}</table></div>${printFoot()}</div>`;
  doPrint(html, 'كشف مراقبة المعلمات');
}
$('#xlsxBtn').onclick = () => {
  if (!S.plan) return toast('وز\u0651عي أولا\u064B');
  const rows = [['التاريخ', 'اليوم', 'الفترة', 'القاعة', 'المراقبة الأولى', 'المراقبة الثانية', 'مراقبات الدور']];
  for (const x of sessions()) {
    const p = S.plan[x.key]; if (!p) continue;
    const floor = floorNamesOn(x.date).concat((p.floor || []).map(id => teacherById(id)?.name || '')).filter(Boolean).join('، ');
    hallsFor(x.date).forEach((h, hi) => rows.push([fmtDate(x.date), dayName(x.date), x.period, hallLabel(h), teacherById(p.halls[hi]?.[0])?.name || '', ((+h.per || 1) > 1 && teacherById(p.halls[hi]?.[1])?.name) || '', hi ? '' : floor]));
  }
  const L = computeLoads();
  const r2 = [['المعلمة', 'المادة', 'عدد المراقبات', 'الأيام']].concat(S.teachers.filter(t => !t.exempt).map(t => [t.name, t.subject, L[t.id].total, L[t.id].halls.map(h => `${dayName(h.date)} ${fmtDate(h.date)} (${h.hall})`).concat(L[t.id].floor.map(f => `${dayName(f.date)} ${fmtDate(f.date)} (دور)`)).join(' | ')]));
  const wb = XLSX.utils.book_new();
  const ws1 = XLSX.utils.aoa_to_sheet(rows), ws2 = XLSX.utils.aoa_to_sheet(r2);
  ws1['!views'] = ws2['!views'] = [{ RTL: true }];
  XLSX.utils.book_append_sheet(wb, ws1, 'جدول المراقبة'); XLSX.utils.book_append_sheet(wb, ws2, 'نصيب المعلمات');
  XLSX.writeFile(wb, 'جدول-المراقبة.xlsx');
};

/* ============================ التصحيح ============================ */
function correctionItems() {
  const m = new Map();
  for (const e of S.exams) {
    if (!e.subject) continue;
    const k = norm(e.subject) + '|' + norm(e.grade);
    if (!m.has(k) || (e.date && e.date < m.get(k).date)) m.set(k, { key: k, subject: e.subject, grade: e.grade, date: e.date });
  }
  return [...m.values()].sort((a, b) => (a.date || '').localeCompare(b.date || ''));
}
function autoCorrectors(it) { return S.teachers.filter(t => t.subject && subjectMatch(t.subject, it.subject) && gradeMatch(t.grades, it.grade)).map(t => t.name).join('، '); }
function workDays(from, to) {
  if (!from || !to || to < from) return null;
  let n = 0; for (let d = from; d < to;) { d = addDays(d, 1); if (!S.settings.weekend.includes(parseYMD(d).getDay())) n++; }
  return n;
}
const daysTxt = n => n == null ? '' : n === 0 ? 'نفس اليوم' : n === 1 ? 'يوم واحد' : n === 2 ? 'يومان' : n <= 10 ? `${n} أيام` : `${n} يوما\u064B`;
function renderCorrection() {
  const items = correctionItems();
  if (!items.length) { $('#cTable').innerHTML = '<tr><td>أدخلي جدول الامتحانات أولا\u064B.</td></tr>'; $('#cStatsSubj').innerHTML = $('#cStatsTeach').innerHTML = ''; return; }
  $('#cTable').innerHTML = `<tr><th>المادة</th><th>الصف</th><th>تاريخ الامتحان</th><th>بداية التصحيح</th><th>انتهاء التصحيح</th><th>المدة (أيام دوام)</th><th>المصححات</th><th>ملاحظات</th></tr>` +
    items.map(it => {
      const c = S.correction[it.key] || {}, start = c.start || it.date, n = workDays(start, c.end);
      return `<tr data-k="${esc(it.key)}"><td><b>${esc(it.subject)}</b></td><td>${esc(it.grade)}</td><td>${dayName(it.date)} ${fmtDate(it.date)}</td>
        <td><input type="date" data-cf="start" value="${esc(start)}"></td><td><input type="date" data-cf="end" value="${esc(c.end || '')}"></td>
        <td><b>${c.end ? (n == null ? '⚠\uFE0F تاريخ غير صحيح' : daysTxt(n)) : '<span class="hint">جاري…</span>'}</b></td>
        <td><input data-cf="by" value="${esc(c.by ?? autoCorrectors(it))}"></td><td><input data-cf="notes" value="${esc(c.notes || '')}"></td></tr>`;
    }).join('');
  renderCorrStats();
}
function corrStats() {
  const items = correctionItems().map(it => { const c = S.correction[it.key] || {}; return { ...it, by: c.by ?? autoCorrectors(it), n: workDays(c.start || it.date, c.end) }; });
  const done = items.filter(x => x.n != null).sort((a, b) => a.n - b.n);
  const tmap = {};
  done.forEach(x => splitList(x.by).forEach(name => { (tmap[name] = tmap[name] || []).push(x.n); }));
  const teach = Object.entries(tmap).map(([name, arr]) => ({ name, n: arr.reduce((a, b) => a + b, 0) / arr.length, cnt: arr.length })).sort((a, b) => a.n - b.n);
  return { items, done, teach };
}
function rankHTML(list, label, val) {
  if (!list.length) return '<p class="hint">لا توجد بيانات بعد — سج\u0651لي تواريخ انتهاء التصحيح.</p>';
  const mx = Math.max(1, ...list.map(x => x.n));
  return list.map((x, i) => `<div class="rank"><span class="medal">${['🥇', '🥈', '🥉'][i] || i + 1}</span><span>${label(x)}</span>
    <div class="bar" style="width:${Math.max(3, (x.n / mx) * 100)}%" title="${val(x)}"></div><span class="v">${val(x)}</span></div>`).join('');
}
function renderCorrStats() {
  const { items, done, teach } = corrStats();
  const avg = done.length ? (done.reduce((a, b) => a + b.n, 0) / done.length) : 0;
  $('#cStatsSubj').innerHTML = `<p class="hint">أنجز ${done.length} من ${items.length} — متوسط المدة: <b>${avg.toFixed(1)}</b> يوم</p>` +
    rankHTML(done, x => `${esc(x.subject)} <small class="hint">${esc(x.grade)}</small>`, x => daysTxt(x.n));
  $('#cStatsTeach').innerHTML = `<p class="hint">متوسط أيام التصحيح لكل معلمة (حسب المواد التي صححتها)</p>` +
    rankHTML(teach, x => `${esc(x.name)} <small class="hint">(${x.cnt} مادة)</small>`, x => (Math.round(x.n * 10) / 10) + ' يوم');
}
$('#cTable').addEventListener('change', e => {
  const tr = e.target.closest('tr[data-k]'); if (!tr) return;
  const c = S.correction[tr.dataset.k] = S.correction[tr.dataset.k] || {};
  c[e.target.dataset.cf] = e.target.value; save(); renderCorrection();
});
$('#cPrint').onclick = () => {
  const { items, done, teach } = corrStats();
  const html = `<div class="pg">${printHead('إحصائية إنجاز التصحيح')}
    <table class="pt small"><tr><th>الترتيب</th><th>المادة</th><th>الصف</th><th>تاريخ الامتحان</th><th>انتهاء التصحيح</th><th>المدة</th><th>المصححات</th></tr>
    ${done.map((x, i) => `<tr><td>${i + 1}</td><td>${esc(x.subject)}</td><td>${esc(x.grade)}</td><td>${fmtDate(x.date)}</td><td>${fmtDate(S.correction[x.key]?.end)}</td><td>${daysTxt(x.n)}</td><td>${esc(x.by)}</td></tr>`).join('')}
    ${items.filter(x => x.n == null).map(x => `<tr><td>—</td><td>${esc(x.subject)}</td><td>${esc(x.grade)}</td><td>${fmtDate(x.date)}</td><td>لم ينته\u0650</td><td></td><td>${esc(x.by)}</td></tr>`).join('')}
    </table>
    <h3 style="margin-top:18px">الأسرع إنجازا\u064B من المعلمات</h3>
    <table class="pt small"><tr><th>الترتيب</th><th>المعلمة</th><th>عدد المواد</th><th>متوسط المدة (يوم)</th></tr>
    ${teach.map((x, i) => `<tr><td>${i + 1}</td><td>${esc(x.name)}</td><td>${x.cnt}</td><td>${Math.round(x.n * 10) / 10}</td></tr>`).join('')}</table>
    ${printFoot()}</div>`;
  doPrint(html, 'إحصائية التصحيح');
};

/* ============================ الحفظ ============================ */
$('#bExport').onclick = () => {
  const a = document.createElement('a');
  a.href = URL.createObjectURL(new Blob([JSON.stringify(S, null, 1)], { type: 'application/json' }));
  a.download = `نسخة-توزيع-المراقبة-${ymd(new Date())}.json`; a.click();
};
$('#bImport').addEventListener('change', async e => {
  try { const d = JSON.parse(await e.target.files[0].text()); if (!d.settings || !d.teachers) throw new Error('ملف غير صالح'); S = { ...defaults(), ...d, settings: { ...defaults().settings, ...d.settings } }; save(); renderSettings(); toast('✅ تم الاسترجاع'); }
  catch (err) { toast('⚠\uFE0F ' + err.message); }
  e.target.value = '';
});
$('#bReset').onclick = () => { if (confirm('مسح كل البيانات نهائيا\u064B؟ (ي\u064Fنصح بتنزيل نسخة احتياطية أولا\u064B)')) { S = defaults(); save(); renderSettings(); toast('تم المسح'); } };

/* ============================ بيانات تجريبية ============================ */
$('#demoBtn').onclick = () => {
  if ((S.teachers.length || S.exams.length) && !confirm('سيتم استبدال البيانات الحالية ببيانات تجريبية. متابعة؟')) return;
  const first = ['فاطمة', 'مريم', 'عائشة', 'خديجة', 'زينب', 'سارة', 'نورة', 'هدى', 'أسماء', 'منى', 'ليلى', 'شيخة', 'بدرية', 'سلمى', 'رحمة', 'أمل', 'حنان', 'وفاء', 'سعاد', 'ريم', 'جميلة', 'خلود', 'إيمان', 'نوال', 'هند', 'عزة', 'موزة', 'ثريا'];
  const fam = ['الحارثية', 'البلوشية', 'السعدية', 'الهنائية', 'العبرية', 'الكندية', 'الراشدية', 'المعمرية', 'الشكيلية', 'الفارسية'];
  const fathers = ['سالم', 'علي', 'محمد', 'سعيد', 'خلفان', 'حمد', 'ناصر'];
  const subj = ['رياضيات', 'لغة عربية', 'لغة إنجليزية', 'علوم', 'تربية إسلامية', 'دراسات اجتماعية', 'فيزياء', 'كيمياء', 'أحياء', 'تقنية المعلومات'];
  S = defaults();
  S.settings.school = 'مدرسة النموذجية للتعليم الأساسي'; S.settings.title = 'امتحانات نهاية الفصل الدراسي الأول';
  S.settings.halls = Array.from({ length: 8 }, (_, i) => ({ name: 'قاعة ' + (i + 1), per: i < 6 ? 2 : 1 }));
  S.teachers = first.map((f, i) => ({ id: uid(), name: `${f} ${fathers[i % fathers.length]} ${fam[i % fam.length]}`, subject: subj[i % subj.length], grades: '', exempt: false, notes: '' }));
  const base = parseYMD(ymd(new Date())); base.setDate(base.getDate() + ((7 - base.getDay()) % 7 || 7)); // الأحد القادم
  const dates = []; for (let d = new Date(base); dates.length < 8; d.setDate(d.getDate() + 1)) if (![5, 6].includes(d.getDay())) dates.push(ymd(d));
  const plan = [['رياضيات', 'لغة إنجليزية'], ['لغة عربية', 'علوم'], ['تربية إسلامية', 'رياضيات'], ['علوم', 'لغة عربية'], ['دراسات اجتماعية', 'فيزياء'], ['لغة إنجليزية', 'كيمياء'], ['تقنية المعلومات', 'أحياء'], ['فيزياء', 'تربية إسلامية']];
  dates.forEach((d, i) => { S.exams.push({ id: uid(), date: d, period: '1', grade: 'العاشر', subject: plan[i][0], time: '8:00 - 10:00' }, { id: uid(), date: d, period: '1', grade: 'الحادي عشر', subject: plan[i][1], time: '8:00 - 10:30' }); });
  S.days[dates[0]] = { halls: '', floor: S.teachers[27].name };
  S.excuses[S.teachers[3].id] = [dates[2], dates[3]];
  save(); renderSettings(); toast('تم تحميل بيانات تجريبية — انتقلي إلى «التوزيع» واضغطي وز\u0651عي');
};

/* ============================ البدء ============================ */
renderSettings();
if (GAS) cloudLoad();
if (!GAS) { try { localStorage.setItem(KEY + '-t', '1'); localStorage.removeItem(KEY + '-t'); } catch (e) { toast('هذا المتصفح لا يحفظ البيانات (نافذة خاصة؟). نز\u0651لي نسخة احتياطية قبل الإغلاق.', 6000); } }
window.APP_READY = true;
