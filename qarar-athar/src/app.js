/* =====================================================================
   من القرار إلى الأثر
   يعمل بوضعين:
   1) داخل Google Apps Script: تُستدعى دوال Code.gs عبر google.script.run
   2) خارجه (فتح الملف مباشرة): وضع تجريبي يحفظ في المتصفح (localStorage)
   ===================================================================== */
/* تخزين آمن: إذا منع المتصفح الوصول لذاكرته (مثل التضمين داخل Google Sites) نستخدم ذاكرة مؤقتة بدل التوقف */
function safeStore(t){ try{ const st=window[t], k='__qa'; st.setItem(k,'1'); st.removeItem(k); return st; }
  catch(e){ const m={}; return {getItem:k=>k in m?m[k]:null, setItem:(k,v)=>{m[k]=String(v)}, removeItem:k=>{delete m[k]}}; } }
const SS=safeStore('sessionStorage'), LS=safeStore('localStorage');
/* إن حدث خطأ يُعرض بدل صفحة فارغة */
function showFatal(e){ const app=document.getElementById('app'); if(!app||app.innerHTML.trim()) return;
  app.innerHTML='<div class="wrap"><div class="card" style="max-width:640px;margin:30px auto;text-align:center"><h3>تعذّر تشغيل الصفحة</h3><p class="sub">'+String((e&&(e.message||e.reason&&e.reason.message||e.reason))||e).replace(/</g,'&lt;')+'</p><button class="btn" onclick="location.reload()">إعادة المحاولة</button></div></div>'; }
window.addEventListener('error',showFatal); window.addEventListener('unhandledrejection',showFatal);
const IS_GAS = typeof google !== 'undefined' && google.script && google.script.run;

/* عناصر القرار (تُكتب كلها في صفحة واحدة) */
const STAGES = [ {k:1,n:'القرار'}, {k:2,n:'المبرر'}, {k:3,n:'الممارسة'}, {k:4,n:'الأثر'} ];
const EV_KINDS = {img:['صورة','🖼️'], pdf:['ملف','📄'], link:['رابط','🔗'], canva:['تصميم Canva','🎨'], drive:['Google Drive','📁'], data:['نتائج','📊'], video:['فيديو','🎬']};
/* اقتراحات جاهزة بضغطة واحدة (من وثيقة المبادرة) */
const TITLE_HINT = {
  'تحسين التحصيل الدراسي':'تشكيل فريق لتحسين التحصيل الدراسي',
  'مجتمعات التعلم المهنية':'تفعيل مجتمعات التعلم المهنية',
  'الزيارات الصفية وجولات التعلم':'تنفيذ زيارات صفية وجولات تعلم',
  'الحصص العلاجية':'تخصيص حصص علاجية للطلبة الذين يواجهون صعوبات تعلم',
  'الخطط العلاجية والإثرائية':'متابعة تنفيذ الخطط العلاجية والإثرائية',
  'توزيع الأدوار والمسؤوليات':'إعادة توزيع الأدوار والمسؤوليات لدعم العملية التعليمية'
};
const WHY_HINTS = ['تدني مستوى الطلبة في القراءة','ضعف التحصيل في الرياضيات','نتائج التقويم الذاتي','نتائج الاختبارات التشخيصية','تباين الممارسات التدريسية','ضعف متابعة الخطط العلاجية'];
const DO_HINTS  = ['جولات تعلم أسبوعية','زيارات صفية مع تغذية راجعة','لقاءات تخصصية للمعلمين','تبادل الزيارات بين المعلمين','حصص علاجية أسبوعية','تطبيق استراتيجيات تدريس متفق عليها','خطط فردية للطلبة','متابعة شهرية للخطط'];

/* ---------- اكتمال الخطوات ---------- */
const hasPP = d => d.pre!=='' && d.pre!=null && d.post!=='' && d.post!=null;
const practiceText = d => d.practice || (d.practices||[]).map(p=>p&&p.text).filter(Boolean).join('، ');
function stageDone(d){ return [ !!d.title, !!d.problem, !!practiceText(d), hasPP(d) || !!d.impactNotes ]; }
const doneCount = d => stageDone(d).filter(Boolean).length;
const pct = d => Math.round(doneCount(d)/4*100);
const delta = d => hasPP(d) ? Math.round((+d.post - +d.pre)*10)/10 : null;

/* =====================================================================
   طبقة الاتصال: نفس أسماء الدوال في Code.gs
   ===================================================================== */
function api(fn, ...args){
  if (IS_GAS) return new Promise((res,rej)=>google.script.run.withSuccessHandler(res).withFailureHandler(e=>rej(e&&e.message||e))[fn](...args));
  return new Promise((res,rej)=>{ try{ res(JSON.parse(JSON.stringify(Demo[fn](...args)))) }catch(e){ rej(e.message||e) } });
}

/* ---------- الوضع التجريبي ---------- */
const Demo = (()=>{
  const KEY='qarar_athar_demo_v4';
  const uid=()=>Math.random().toString(36).slice(2,10);
  const now=()=>new Date().toISOString();
  const code=()=>{ const L='ABCDEFGHJKLMNPQRSTUVWXYZ'; return L[Math.random()*24|0]+L[Math.random()*24|0]+'-'+(1000+Math.random()*9000|0) };
  function seed(){
    const types=['تحسين التحصيل الدراسي','مجتمعات التعلم المهنية','الزيارات الصفية وجولات التعلم','الحصص العلاجية','الخطط العلاجية والإثرائية','توزيع الأدوار والمسؤوليات','أخرى'];
    const schools=[
      {id:'s0',name:'مدرسة النور التجريبية للتعليم الأساسي',code:'12345',active:true},
      {id:'s1',name:'مدرسة الرواد للتعليم الأساسي',code:'RW-4821',active:true},
      {id:'s2',name:'مدرسة النهضة للتعليم الأساسي',code:'NH-7314',active:true},
      {id:'s3',name:'مدرسة الأمل للتعليم ما بعد الأساسي',code:'AM-2096',active:true},
      {id:'s4',name:'مدرسة الفجر للتعليم الأساسي',code:'FJ-5530',active:true},
      {id:'s5',name:'مدرسة المعرفة للتعليم الأساسي',code:'MR-8462',active:true},
      {id:'s6',name:'مدرسة السلام للتعليم الأساسي',code:'SL-1175',active:true}
    ];
    const P=a=>a.map(t=>({text:t}));
    const D=o=>Object.assign({id:uid(),practices:[],pre:'',post:'',created:now(),updated:now()},o);
    const decisions=[
      D({id:'d1',schoolId:'s1',type:types[2],title:'تفعيل الزيارات الصفية لمتابعة جودة التدريس',date:'2026-09-14',
        problem:'تدني مستوى الطلبة في مهارة القراءة (الصفوف 3–5).',practices:P(['جولات تعلم أسبوعية','زيارات صفية مع تغذية راجعة','ورشة استراتيجيات القراءة الجهرية']),
        impactNotes:'تحسن واضح في الطلاقة والفهم القرائي.',nominate:true,approved:true,supFeedback:'تجربة متميزة تستحق العرض في اللقاء الإشرافي القادم.'}),
      D({id:'d2',schoolId:'s1',type:types[1],title:'تفعيل مجتمعات التعلم المهنية',date:'2026-09-20',
        problem:'تباين ممارسات المعلمين التدريسية.',practices:P(['لقاءات تخصصية للمعلمين','تبادل الزيارات بين المعلمين'])}),
      D({id:'d3',schoolId:'s2',type:types[3],title:'تخصيص حصص علاجية لطلبة صعوبات التعلم',date:'2026-10-01',
        problem:'ارتفاع أعداد الطلبة دون المستوى في العمليات الحسابية.',practices:P(['حصص علاجية أسبوعية','ملف إنجاز لكل طالب']),
        indicator:'إتقان العمليات الحسابية',pre:35,post:62,students:38,impactNotes:'أثر مباشر وقابل للقياس خلال فصل واحد.',nominate:true}),
      D({id:'d4',schoolId:'s2',type:types[5],title:'إعادة توزيع الأدوار والمسؤوليات',date:'2026-09-08'}),
      D({id:'d5',schoolId:'s3',type:types[0],title:'تشكيل فريق لتحسين التحصيل الدراسي',date:'2026-09-10',
        problem:'انخفاض نتائج الصف العاشر في الرياضيات.',practices:P(['تحليل نتائج الفصل السابق','خطط فردية للطلبة']),indicator:'متوسط درجات الرياضيات',pre:58,post:66,students:96}),
      D({id:'d6',schoolId:'s4',type:types[4],title:'متابعة تنفيذ الخطط العلاجية والإثرائية',date:'2026-10-05',problem:'ضعف متابعة تنفيذ الخطط.',practices:P(['متابعة شهرية للخطط'])}),
      D({id:'d7',schoolId:'s5',type:types[2],title:'جولات تعلم لقياس تفاعل الطلبة',date:'2026-10-12'}),
      D({id:'d8',schoolId:'s4',type:types[0],title:'برنامج القراءة الصباحية',date:'2026-09-25',problem:'ضعف الطلاقة القرائية.',practices:P(['15 دقيقة قراءة يومياً']),
        indicator:'الطلاقة القرائية',pre:52,post:64,students:80})
    ];
    (function(){ let x=7; const rnd=()=>(x=(x*16807)%2147483647)/2147483647; const rows=[['اسم الطالبة','الصف','القبلي','البعدي']];
      for(let i=1;i<=124;i++){ const pre=Math.round(30+rnd()*50), g=Math.round(-4+rnd()*30); rows.push(['طالبة '+i,['3/1','4/1','5/1','5/2'][i%4],pre,Math.min(100,pre+g+(i%4===2?6:0))]); }
      const a=analyzeRows(rows,100,65); a.src='نتائج-القراءة.xlsx'; const d=decisions[0]; d.analysis=a; d.anaBasis='mastery'; d.pre=a.mPre; d.post=a.mPost; d.students=a.n; d.indicator='نسبة إتقان مهارات القراءة'; })();
    const E=o=>Object.assign({id:uid(),date:now().slice(0,10),note:''},o);
    const evidence=[
      E({decisionId:'d1',schoolId:'s1',stage:1,title:'محضر اجتماع اتخاذ القرار',kind:'pdf'}),
      E({decisionId:'d1',schoolId:'s1',stage:2,title:'جدول جولات التعلم',kind:'pdf',fileName:'جدول-الجولات.pdf'}),
      E({decisionId:'d1',schoolId:'s1',stage:2,title:'صور من زيارة صفية',kind:'img'}),
      E({decisionId:'d1',schoolId:'s1',stage:3,title:'نتائج الاختبار القبلي والبعدي',kind:'data',fileName:'نتائج-القراءة.xlsx'}),
      E({decisionId:'d2',schoolId:'s1',stage:2,title:'محضر لقاء تخصصي',kind:'pdf'}),
      E({decisionId:'d3',schoolId:'s2',stage:2,title:'الجدول العلاجي',kind:'pdf'}),
      E({decisionId:'d3',schoolId:'s2',stage:3,title:'تحليل الاختبار التشخيصي',kind:'data'}),
      E({decisionId:'d3',schoolId:'s2',stage:2,title:'فيديو حصة علاجية',kind:'video',url:'https://example.com'}),
      E({decisionId:'d5',schoolId:'s3',stage:2,title:'تحليل نتائج الفصل الأول',kind:'data'}),
      E({decisionId:'d6',schoolId:'s4',stage:2,title:'نموذج المتابعة الشهري',kind:'link',url:'https://example.com'}),
      E({decisionId:'d8',schoolId:'s4',stage:2,title:'صور القراءة الصباحية',kind:'img'})
    ];
    return {settings:{title:'من القرار إلى الأثر',slogan:'قرار فاعل، ممارسة متطورة، تعلم أفضل',year:'2026/2027',adminCode:'12345',types},schools,decisions,evidence};
  }
  let db; try{ db=JSON.parse(LS.getItem(KEY)) }catch(e){}
  if(!db) db=seed();
  const save=()=>{ try{LS.setItem(KEY,JSON.stringify(db))}catch(e){ throw 'مساحة التخزين التجريبية ممتلئة — احذفي بعض الصور' } };
  const sess=t=>{ if(t==='A') return {role:'admin'}; if(t&&t.startsWith('S:')) return {role:'school',schoolId:t.slice(2)}; throw 'انتهت الجلسة'; };
  const pub=()=>{const s=db.settings;return {title:s.title,slogan:s.slogan,year:s.year,types:s.types}};
  const needAdmin=t=>{ if(sess(t).role!=='admin') throw 'غير مصرح'; };
  const owns=(t,schoolId)=>{ const s=sess(t); if(s.role!=='admin' && s.schoolId!==schoolId) throw 'غير مصرح'; return s; };
  return {
    getPublicSettings:()=>pub(),
    getStart:()=>({v:3,pub:pub(),schools:db.schools.filter(s=>s.active).map(s=>({id:s.id,name:s.name}))}),
    listSchools:()=>db.schools.filter(s=>s.active).map(s=>({id:s.id,name:s.name})),
    schoolLogin:(id,c)=>{ const s=db.schools.find(x=>x.id===id&&x.active); if(!s||String(c).trim().toUpperCase()!==s.code.toUpperCase()) throw 'الرمز غير صحيح'; return {token:'S:'+s.id,school:{id:s.id,name:s.name}} },
    adminLogin:(c)=>{ if(String(c).trim()!==db.settings.adminCode) throw 'رمز المشرفة غير صحيح'; return {token:'A'} },
    getSchoolData:(t)=>{ const {schoolId}=sess(t); const s=db.schools.find(x=>x.id===schoolId);
      return {school:{id:s.id,name:s.name},decisions:db.decisions.filter(d=>d.schoolId===schoolId),evidence:db.evidence.filter(e=>e.schoolId===schoolId)} },
    saveDecision:(t,d)=>{ const s=sess(t); if(s.role==='school') d.schoolId=s.schoolId;
      const i=db.decisions.findIndex(x=>x.id===d.id);
      if(i>=0){ owns(t,db.decisions[i].schoolId); if(s.role==='school'){ d.approved=db.decisions[i].approved; d.supFeedback=db.decisions[i].supFeedback; d.supNote=db.decisions[i].supNote; } db.decisions[i]=Object.assign(db.decisions[i],d,{updated:now()}); }
      else { d.id=d.id||uid(); d.created=d.updated=now(); db.decisions.push(d); }
      save(); return db.decisions.find(x=>x.id===d.id) },
    deleteDecision:(t,id)=>{ const d=db.decisions.find(x=>x.id===id); if(!d) return true; owns(t,d.schoolId);
      db.decisions=db.decisions.filter(x=>x.id!==id); db.evidence=db.evidence.filter(e=>e.decisionId!==id); save(); return true },
    addEvidence:(t,e)=>{ const d=db.decisions.find(x=>x.id===e.decisionId); if(!d) throw 'احفظي القرار أولاً'; owns(t,d.schoolId);
      const ev={id:uid(),by:sess(t).role,decisionId:d.id,schoolId:d.schoolId,stage:e.stage,title:e.title,kind:e.kind,url:e.url||'',fileName:e.fileName||'',note:e.note||'',date:now().slice(0,10)};
      if(e.fileData && /^image\//.test(e.mime) && e.fileData.length<450000) ev.thumb='data:'+e.mime+';base64,'+e.fileData;
      db.evidence.push(ev); save(); return ev },
    deleteEvidence:(t,id)=>{ const e=db.evidence.find(x=>x.id===id); if(!e) return true; owns(t,e.schoolId); if(sess(t).role==='school'&&e.by==='admin') throw 'لا يمكن حذف ما أضافته المشرفة'; db.evidence=db.evidence.filter(x=>x.id!==id); save(); return true },
    getAdminData:(t)=>{ needAdmin(t); return {settings:Object.assign({},db.settings),schools:db.schools,decisions:db.decisions,evidence:db.evidence} },
    adminReview:(t,id,r)=>{ needAdmin(t); const d=db.decisions.find(x=>x.id===id); d.supFeedback=r.supFeedback||''; d.approved=!!r.approved; d.supNote=r.supNote||''; d.updated=now(); save(); return d },
    adminSaveSchool:(t,s)=>{ needAdmin(t);
      if(s.id){ const x=db.schools.find(y=>y.id===s.id); x.name=s.name; x.active=s.active!==false; }
      else db.schools.push({id:uid(),name:s.name,active:true,code:code()});
      save(); return db.schools },
    adminImportSchools:(t,list)=>{ needAdmin(t); const have=new Set(db.schools.map(s=>s.name.trim()));
      let n=0; list.forEach(x=>{ const nm=String(x.name||'').trim(); if(!nm||have.has(nm)) return; have.add(nm); n++;
        db.schools.push({id:uid(),name:nm,active:true,code:(x.code&&String(x.code).trim())||code()}); });
      save(); return {added:n,schools:db.schools} },
    adminNewCode:(t,id)=>{ needAdmin(t); const x=db.schools.find(y=>y.id===id); x.code=code(); save(); return x.code },
    adminSaveSettings:(t,s)=>{ needAdmin(t); Object.assign(db.settings,s); save(); return db.settings },
    _reset:()=>{ db=seed(); save(); },
    _demoCodes:()=>db.schools.slice(0,1).map(s=>[s.name,s.code]).concat([['المشرفة',db.settings.adminCode]])
  };
})();

/* =====================================================================
   الحالة والأدوات
   ===================================================================== */
const S = {role:null, token:null, school:null, data:null, pub:null, tab:'dash', loginMode:'school', ed:null, f:{}, imp:null};
const $ = s=>document.querySelector(s);
const h = v=>String(v==null?'':v).replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
/* تحويل الأرقام العربية (٠١٢…) إلى أرقام إنجليزية (012…) */
const enDigits = v=>String(v==null?'':v).replace(/[\u0660-\u0669]/g,c=>c.charCodeAt(0)-0x660).replace(/[\u06F0-\u06F9]/g,c=>c.charCodeAt(0)-0x6F0);
/* ما يُكتب في أي حقل يُحوَّل إلى أرقام إنجليزية مباشرة */
document.addEventListener('input',e=>{ const t=e.target; if(!t||!('value' in t)||t.type==='file') return; const v=t.value, n=enDigits(v); if(v!==n){ const p=t.selectionStart; t.value=n; try{ t.setSelectionRange(p,p); }catch(x){} } },true);
const fmtDate = s=>s?new Date(s).toLocaleDateString('ar-OM-u-nu-latn',{day:'numeric',month:'short',year:'numeric'}):'—';
function toast(m){ const t=document.createElement('div'); t.className='toast'; t.textContent=m; document.body.appendChild(t); setTimeout(()=>t.remove(),2600); }
function fail(e){ toast('⚠️ '+(e&&e.message||e)); }
function renderHeader(){
  if(S.pub){ $('#bTitle').textContent=S.pub.title; $('#bSlogan').textContent=S.pub.slogan; $('#bYear').textContent=S.pub.year; $('#hTitle').textContent=S.pub.title; $('#hSlogan').textContent=S.pub.slogan; $('#hYear').textContent=S.pub.year; document.title=S.pub.title; }
  $('#who').innerHTML = !S.role ? '' :
    `<span class="tag">${S.role==='admin'?'لوحة المشرفة':h(S.school.name)}</span><button class="btn sm light" onclick="logout()">خروج</button>`;
}

/* =====================================================================
   التحليل التلقائي لنتائج الطلبة (حسابات فقط — بدون ذكاء اصطناعي)
   يقرأ ملف Excel / CSV أو جدولاً ملصوقاً، ويحسب: المتوسطات، نسبة الإتقان،
   المتحسنين، توزيع المستويات، المقارنة حسب الصف، والطلبة دون حد الإتقان.
   ===================================================================== */
function toNum(v){
  if(v==null) return NaN; if(typeof v==='number') return v;
  var t=String(v).replace(/[٠-٩]/g,function(c){return '٠١٢٣٤٥٦٧٨٩'.indexOf(c)}).replace(/[٫,]/g,'.').replace(/[%٪\s]/g,'');
  return t===''?NaN:+t;
}
function r1(x){ return Math.round(x*10)/10; }
function parseText(text){
  var lines=String(text).replace(/\r/g,'').split('\n').filter(function(l){return l.trim()});
  var sample=lines.slice(0,5).join('\n');
  var del= sample.indexOf('\t')>=0?'\t' : (sample.split(';').length>sample.split(',').length?';':',');
  return lines.map(function(l){ return l.split(del).map(function(c){ return c.trim().replace(/^"|"$/g,''); }); });
}
function analyzeRows(rows, max, thr){
  rows=rows.filter(function(r){ return r && r.some(function(c){ return String(c==null?'':c).trim()!==''; }); });
  var isTxt=function(c){ var s=String(c==null?'':c).trim(); return s!=='' && isNaN(toNum(s)); };
  var hi=rows.findIndex(function(r){ return r.filter(isTxt).length>=2; }); if(hi>5) hi=-1;
  var head=hi>=0?rows[hi].map(function(c){return String(c==null?'':c).trim()}):[], body=rows.slice(hi+1);
  var find=function(re){ return head.findIndex(function(x){return re.test(x)}); };
  var pre=find(/قبل|pre|before/i), post=find(/بعد|post|after/i), nm=find(/اسم|name/i), cl=find(/صف|شعبة|فصل|class|grade/i);
  if(pre<0||post<0){
    var w=Math.max.apply(null,body.map(function(r){return r.length})), num=[];
    for(var c=0;c<w;c++){ if(c===nm||c===cl||/رقم|id|م$/i.test(head[c]||'')) continue;
      var k=body.filter(function(r){return !isNaN(toNum(r[c]))}).length; if(k>=body.length*0.6) num.push(c); }
    if(num.length>=2){ pre=num[num.length-2]; post=num[num.length-1]; }
  }
  if(pre<0||post<0) throw 'لم أجد عمودَي القياس القبلي والبعدي. اكتبي في رأس الجدول كلمتي «القبلي» و«البعدي».';
  var st=body.map(function(r){ return {name:nm>=0?String(r[nm]==null?'':r[nm]).trim():'', cls:cl>=0?String(r[cl]==null?'':r[cl]).trim():'', pre:toNum(r[pre]), post:toNum(r[post])}; })
             .filter(function(s){ return !isNaN(s.pre)&&!isNaN(s.post); });
  if(st.length<2) throw 'عدد الصفوف التي تحتوي درجات قليل جداً';
  var obs=Math.max.apply(null,st.map(function(s){return Math.max(s.pre,s.post)}));
  var note=''; max=+max||100; if(obs>max){ note='تم رفع الدرجة العظمى تلقائياً إلى '+obs; max=obs; }
  thr=+thr||65;
  var P=function(v){return v/max*100}, n=st.length, sum=function(a){return a.reduce(function(x,y){return x+y},0)};
  var avgPre=r1(sum(st.map(function(s){return P(s.pre)}))/n), avgPost=r1(sum(st.map(function(s){return P(s.post)}))/n);
  var improved=st.filter(function(s){return s.post>s.pre}).length, declined=st.filter(function(s){return s.post<s.pre}).length;
  var mPre=r1(st.filter(function(s){return P(s.pre)>=thr}).length/n*100), mPost=r1(st.filter(function(s){return P(s.post)>=thr}).length/n*100);
  var B=[[0,50,'أقل من 50٪'],[50,65,'50–64٪'],[65,75,'65–74٪'],[75,90,'75–89٪'],[90,1e9,'90٪ فأكثر']];
  var bands=B.map(function(b){ var f=function(v){ v=P(v); return v>=b[0]&&v<b[1]; }; return {l:b[2], pre:st.filter(function(s){return f(s.pre)}).length, post:st.filter(function(s){return f(s.post)}).length}; });
  var classes={}; st.forEach(function(s){ if(s.cls){ (classes[s.cls]=classes[s.cls]||[]).push(s); } });
  var byClass=Object.keys(classes).length>1?Object.keys(classes).sort().map(function(c){ var L=classes[c];
      return {c:c, n:L.length, pre:r1(sum(L.map(function(s){return P(s.pre)}))/L.length), post:r1(sum(L.map(function(s){return P(s.post)}))/L.length)}; }):[];
  var belowAll=st.filter(function(s){return P(s.post)<thr});
  var below=belowAll.slice(0,150).map(function(s){return s.name||('طالب/ة بدرجة '+s.post)});
  var top=st.slice().sort(function(a,b){return (b.post-b.pre)-(a.post-a.pre)}).slice(0,5).filter(function(s){return s.name}).map(function(s){return {name:s.name,gain:r1(P(s.post)-P(s.pre))}});
  var diff=r1(avgPost-avgPre);
  var txt='شمل القياس '+n+' طالباً/طالبة. '+(diff>=0?'ارتفع':'انخفض')+' متوسط الأداء من '+avgPre+'٪ إلى '+avgPost+'٪ ('+(diff>0?'+':'')+diff+' نقطة). '+
    'تحسّن أداء '+improved+' ('+Math.round(improved/n*100)+'٪)، وثبت '+(n-improved-declined)+'، وتراجع '+declined+'. '+
    'نسبة الإتقان ('+thr+'٪ فأكثر) '+(mPost>=mPre?'ارتفعت':'انخفضت')+' من '+mPre+'٪ إلى '+mPost+'٪. ';
  if(byClass.length){ var bc=byClass.slice().sort(function(a,b){return (b.post-b.pre)-(a.post-a.pre)})[0]; txt+='أعلى تحسن في الصف '+bc.c+' (+'+r1(bc.post-bc.pre)+' نقطة). '; }
  txt+= belowAll.length? ('ما زال '+belowAll.length+' دون حد الإتقان ويحتاجون إلى متابعة أو خطة علاجية.') : 'بلغ جميع الطلبة حد الإتقان.';
  return {n:n,max:max,thr:thr,avgPre:avgPre,avgPost:avgPost,diff:diff,improved:improved,declined:declined,same:n-improved-declined,mPre:mPre,mPost:mPost,
          bands:bands,byClass:byClass,below:below,belowCount:belowAll.length,top:top,text:txt,note:note,
          cols:{pre:head[pre]||'عمود '+(pre+1),post:head[post]||'عمود '+(post+1)}};
}
function extractPercents(text){
  var m=String(text).replace(/[٠-٩]/g,function(c){return '٠١٢٣٤٥٦٧٨٩'.indexOf(c)}).match(/\d+(?:[.٫]\d+)?\s*[%٪]/g);
  return m&&m.length>=2 ? [toNum(m[0]),toNum(m[1])] : null;
}
function anaView(a, ro){
  if(!a) return '';
  var mx=Math.max.apply(null,a.bands.map(function(b){return Math.max(b.pre,b.post)}).concat([1]));
  return `<div class="card ana-out"><div class="row"><h3 class="grow" style="margin:0">📈 نتيجة التحليل التلقائي</h3><span class="sub">${a.src?'المصدر: '+h(a.src)+' · ':''}الأعمدة: ${h(a.cols.pre)} / ${h(a.cols.post)}</span></div>
    <div class="mini"><div><b>${a.n}</b><span>طالباً/طالبة</span></div><div><b>${a.avgPre}٪ ← ${a.avgPost}٪</b><span>متوسط الأداء (${a.diff>0?'+':''}${a.diff})</span></div>
      <div><b>${a.improved} <small>(${Math.round(a.improved/a.n*100)}٪)</small></b><span>تحسّن أداؤهم</span></div><div><b>${a.mPre}٪ ← ${a.mPost}٪</b><span>نسبة الإتقان (${a.thr}٪ فأكثر)</span></div></div>
    <div class="grid g2">
      <div><h3 style="font-size:14px">توزيع المستويات <span class="sub">(فاتح: قبلي · داكن: بعدي)</span></h3><div class="pair">${a.bands.map(b=>`<span>${b.l}</span><span class="tr"><i style="width:${b.pre/mx*100}%" title="قبلي ${b.pre}"></i><i class="a" style="width:${b.post/mx*100}%" title="بعدي ${b.post}"></i></span>`).join('')}</div></div>
      <div>${a.byClass.length?`<h3 style="font-size:14px">حسب الصف</h3><table class="t"><tr><th>الصف</th><th>العدد</th><th>قبلي</th><th>بعدي</th><th>الفرق</th></tr>${a.byClass.map(c=>`<tr><td>${h(c.c)}</td><td>${c.n}</td><td>${c.pre}٪</td><td>${c.post}٪</td><td class="delta ${c.post<c.pre?'neg':''}">${c.post-c.pre>0?'+':''}${r1(c.post-c.pre)}</td></tr>`).join('')}</table>`
        :`<h3 style="font-size:14px">اتجاه التغير</h3><div class="pair"><span>تحسّن</span><span class="tr"><i class="a" style="width:${a.improved/a.n*100}%"></i></span><span>ثبات</span><span class="tr"><i style="width:${a.same/a.n*100}%"></i></span><span>تراجع</span><span class="tr"><i style="width:${a.declined/a.n*100}%;background:#e0a39c"></i></span></div>`}
        ${a.top.length?`<h3 style="font-size:14px;margin-top:12px">الأكثر تحسناً</h3><div class="names ok">${a.top.map(t=>`<span>${h(t.name)} +${t.gain}</span>`).join('')}</div>`:''}</div>
    </div>
    <div class="narr"><b>الخلاصة:</b> ${h(a.text)} ${a.note?`<span class="sub">(${h(a.note)})</span>`:''}
      ${ro?'':`<div style="margin-top:6px"><button class="btn sm ghost noro" onclick="useNarr()">إدراج الخلاصة في الملاحظات</button></div>`}</div>
    ${a.belowCount?`<details style="margin-top:10px"><summary style="cursor:pointer;font-weight:700">⚠️ ${a.belowCount} دون حد الإتقان بعد التنفيذ — يحتاجون خطة علاجية</summary><div class="names">${a.below.map(x=>`<span>${h(x)}</span>`).join('')}</div></details>`:''}
  </div>`;
}
/* ---------- قراءة الملفات: Excel / CSV / PDF / نص ---------- */
function loadScript(src){ return new Promise((res,rej)=>{ const sc=document.createElement('script'); sc.src=src; sc.onload=res; sc.onerror=rej; document.head.appendChild(sc); }); }
let _xlsx,_pdf;
function loadXLSX(){
  if(window.XLSX) return Promise.resolve();
  return _xlsx||(_xlsx=loadScript('https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js').catch(()=>{ _xlsx=null; throw 'تعذّر تحميل قارئ Excel — تأكدي من الاتصال بالإنترنت أو احفظي الملف بصيغة CSV'; }));
}
function loadPDF(){
  if(window.pdfjsLib) return Promise.resolve();
  const base='https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/';
  return _pdf||(_pdf=loadScript(base+'pdf.min.js').then(()=>{ pdfjsLib.GlobalWorkerOptions.workerSrc=base+'pdf.worker.min.js'; })
    .catch(()=>{ _pdf=null; throw 'تعذّر تحميل قارئ PDF — تأكدي من الاتصال بالإنترنت'; }));
}
/* يحوّل صفحات PDF إلى صفوف وخلايا (من اليمين لليسار) */
async function readPdfRows(file){
  await loadPDF();
  const pdf=await pdfjsLib.getDocument({data:new Uint8Array(await file.arrayBuffer())}).promise, rows=[];
  for(let p=1;p<=pdf.numPages;p++){
    const items=(await (await pdf.getPage(p)).getTextContent()).items.filter(i=>i.str&&i.str.trim()).map(i=>({s:i.str.normalize('NFKC'),x:i.transform[4],y:i.transform[5],w:i.width,h:Math.abs(i.transform[3])||10}));
    const lines=[];
    items.sort((a,b)=>b.y-a.y).forEach(it=>{ const L=lines.find(l=>Math.abs(l.y-it.y)<it.h*0.5); if(L) L.items.push(it); else lines.push({y:it.y,items:[it]}); });
    lines.forEach(l=>{
      const its=l.items.sort((a,b)=>(b.x+b.w)-(a.x+a.w)), cells=[]; let cur=null;
      its.forEach(it=>{ const gap=cur?cur.x-(it.x+it.w):1e9;
        if(gap < it.h*1.2){ cur.s+=(gap>it.h*0.15?' ':'')+it.s; cur.x=it.x; } else { cur={s:it.s,x:it.x}; cells.push(cur); } });
      rows.push(cells.map(c=>c.s.replace(/\s+/g,' ').trim()));
    });
  }
  return rows;
}
async function readTable(file){
  if(/\.(xlsx|xlsm|xls|ods)$/i.test(file.name)){
    await loadXLSX(); const wb=XLSX.read(await file.arrayBuffer(),{type:'array'});
    return XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]],{header:1,raw:true,defval:''});
  }
  if(/\.pdf$/i.test(file.name)) return readPdfRows(file);
  const buf=await file.arrayBuffer(); let t=new TextDecoder('utf-8').decode(buf);
  if(t.indexOf('�')>=0){ try{ t=new TextDecoder('windows-1256').decode(buf); }catch(e){} }
  return parseText(t.replace(/^﻿/,''));
}
const READABLE = /\.(xlsx|xlsm|xls|ods|csv|txt|pdf)$/i;

/* ---------- قياس الأثر: لوحة الإدخال المبسطة ---------- */

/* يحاول قراءة ملف نتائج مرفوع وحساب الأثر — بصمت إن لم يكن ملف نتائج */
async function tryAnalyze(file){
  if(!/\.(xlsx|xlsm|xls|ods|csv|txt|pdf)$/i.test(file.name)) return false;
  const d=S.ed.d; let rows;
  try{ rows=await readTable(file); }catch(e){ return false; }
  try{
    const a=analyzeRows(rows,d.analysis&&d.analysis.max||100,d.analysis&&d.analysis.thr||65); a.src=file.name;
    d.analysis=a; d.anaBasis=d.anaBasis||'mastery';
    d.pre= d.anaBasis==='avg'?a.avgPre:a.mPre; d.post= d.anaBasis==='avg'?a.avgPost:a.mPost; d.students=a.n;
    if(!d.indicator) d.indicator= d.anaBasis==='avg'?'متوسط نتائج الطلبة':'نسبة الطلبة المتقنين';
    if(!d.impactNotes) d.impactNotes=a.text;
  }catch(e){
    const p=extractPercents(rows.map(r=>r.join(' ')).join('\n')); if(!p) return false;
    d.analysis=null; d.pre=p[0]; d.post=p[1];
  }
  S.ed.dirty=true; await saveDecision(true); return true;
}

function useNarr(){ S.ed.d.impactNotes=S.ed.d.analysis.text; S.ed.dirty=true; keepScroll(renderEditor); }
function downloadCSV(name, rows){
  const csv='﻿'+rows.map(r=>r.map(c=>{ c=String(c==null?'':c); return /[",\n]/.test(c)?'"'+c.replace(/"/g,'""')+'"':c; }).join(',')).join('\r\n');
  const a=document.createElement('a'); a.href=URL.createObjectURL(new Blob([csv],{type:'text/csv;charset=utf-8'})); a.download=name; document.body.appendChild(a); a.click(); a.remove();
}
function dlTemplate(){ downloadCSV('نموذج-نتائج-الطلبة.csv',[['اسم الطالب','الصف','القبلي','البعدي'],['طالبة 1','5/1',45,70],['طالبة 2','5/1',60,72],['طالبة 3','5/2',38,55]]); }
function guessKind(name){
  const e=(name.split('.').pop()||'').toLowerCase();
  return /^(png|jpe?g|gif|webp|heic|bmp)$/.test(e)?'img': /^(mp4|mov|avi|mkv|webm)$/.test(e)?'video': /^(xlsx?|xlsm|csv|ods)$/.test(e)?'data':'pdf';
}

/* ---------- قراءة قائمة المدارس من ملف ---------- */
function schoolsFromRows(rows){
  const clean=v=>String(v==null?'':v).replace(/\s+/g,' ').trim();
  rows=rows.map(r=>r.map(clean)).filter(r=>r.some(Boolean));
  const hi=rows.findIndex(r=>r.some(c=>/^(اسم المدرسة|المدرسة|اسم|المدارس|school|name)/i.test(c)));
  let nameCol=-1, codeCol=-1, body=rows;
  if(hi>=0 && hi<6){ nameCol=rows[hi].findIndex(c=>/مدرس|اسم|school|name/i.test(c)); codeCol=rows[hi].findIndex(c=>/رمز|كود|code/i.test(c)); body=rows.slice(hi+1); }
  const out=[];
  body.forEach(r=>{
    const hasTxt=c=>/[\u0600-\u06FFa-z]{2}/i.test(c||'');
    let nm = r.find(c=>/مدرسة/.test(c)) || (nameCol>=0&&hasTxt(r[nameCol])?r[nameCol]:'') || r.filter(hasTxt).sort((a,b)=>b.length-a.length)[0];
    nm=clean(nm).replace(/^[\d٠-٩]+\s*[-–.)]?\s*/,'').replace(/(\s+[\d٠-٩][\d٠-٩\-–\/]*)+$/,'');
    if(!nm || nm.length<4 || !isNaN(toNum(nm))) return;
    out.push({name:nm, code: codeCol>=0 ? clean(r[codeCol]) : ''});
  });
  return out;
}

/* =====================================================================
   الدخول
   ===================================================================== */
async function boot(){
  /* عرض فوري من آخر نسخة محفوظة في المتصفح، ثم التحديث من الخادم في الخلفية */
  let cached=null; try{ cached=JSON.parse(LS.getItem('qa_start')||'null'); }catch(e){}
  if(cached){ S.pub=cached.pub; S.schools=cached.schools; }
  else S.pub={title:'من القرار إلى الأثر',slogan:'قرار فاعل، ممارسة متطورة، تعلم أفضل',year:'2026/2027',types:[]};
  renderHeader();
  const saved=SS.getItem('qa_sess');
  if(saved){ try{ Object.assign(S,JSON.parse(saved)); await loadData(); refreshStart(); return; }catch(e){ SS.removeItem('qa_sess'); S.role=null; } }
  if(cached) renderLogin();
  await refreshStart();
}
async function refreshStart(){
  try{
    const st=await api('getStart'), changed=JSON.stringify(st)!==JSON.stringify({pub:S.pub,schools:S.schools});
    S.pub=st.pub; S.schools=st.schools; LS.setItem('qa_start',JSON.stringify(st));
    if(!S.role){ renderHeader(); if(changed||!$('#lgCode')) renderLogin(true); }
    S.startErr = st.v>=3 ? '' : 'ملف Code.gs في المشروع قديم — استبدليه بالنسخة الجديدة ثم انشري «إصداراً جديداً».';
    if(S.startErr&&!S.role) renderLogin(true);
  }catch(e){ S.startErr='تعذّر جلب قائمة المدارس من الخادم: '+e+' — غالباً ملف Code.gs قديم أو لم يُنشر «إصدار جديد».'; if(!S.schools) S.schools=[]; if(!S.role) renderLogin(true); }
}
async function renderLogin(keep){
  const prevSchool=keep&&$('#lgSchool')?$('#lgSchool').value:'', prevCode=keep&&$('#lgCode')?$('#lgCode').value:'';
  const schools = S.schools||[];
  const demo = !IS_GAS ? `<div class="demo"><b>نسخة تجريبية</b> — للتجربة: ${Demo._demoCodes().map(([n,c])=>`${h(n)}: <code>${h(c)}</code>`).join(' · ')}
     <br><a href="#" onclick="Demo._reset();location.reload();return false">إعادة البيانات التجريبية</a></div>` : '';
  $('#app').innerHTML = `
  <div class="login"><div class="lg-box">
    <div class="lg-form">
      <div class="seg">
        <button class="${S.loginMode==='school'?'on':''}" onclick="S.loginMode='school';renderLogin()">دخول المدرسة</button>
        <button class="${S.loginMode==='admin'?'on':''}" onclick="S.loginMode='admin';renderLogin()">دخول المشرفة</button>
      </div>
      ${S.loginMode==='school' ? `
        <div class="fld"><label class="f">اسم المدرسة</label>
          <select class="in big" id="lgSchool"><option value="">— اختاري المدرسة —</option>${schools.map(s=>`<option value="${h(s.id)}">${h(s.name)}</option>`).join('')}</select></div>
        <div class="fld"><label class="f">رمز المدرسة</label>
          <input class="in big" id="lgCode" style="direction:ltr;text-align:right" autocomplete="off"></div>
        <p class="sub">🔒 كل مدرسة ترى بياناتها فقط.</p>
        ${S.startErr?`<div class="err" style="background:#fdecea;color:#9b1c1c;border-radius:10px;padding:10px;font-size:13.5px">⚠️ ${h(S.startErr)}</div>`:''}
      ` : `
        <div class="fld"><label class="f">رمز المشرفة</label>
          <input class="in big" id="lgCode" type="password" style="direction:ltr;text-align:right"></div>
      `}
      <div class="err" id="lgErr"></div>
      <button class="btn big" style="width:100%;justify-content:center" onclick="doLogin()">دخول</button>
      ${demo}
    </div>
  </div></div>
  ${aboutHTML()}`;
  revealOnScroll();
  $('#lgCode').addEventListener('keydown',e=>{ if(e.key==='Enter') doLogin(); });
  if(prevSchool&&$('#lgSchool')) $('#lgSchool').value=prevSchool; if(prevCode) $('#lgCode').value=prevCode;
}
/* =====================================================================
   توصيف المبادرة (يظهر في الصفحة الرئيسية)
   ===================================================================== */
const JOURNEY = [
  ['🎯','رصد القرار','ماذا قررنا؟','سجل القرارات الإدارية المستهدفة'],
  ['🔍','تحليل القرار','لماذا اتخذنا القرار؟','مبررات القرار والهدف التطويري منه'],
  ['🛠️','تحويل القرار إلى ممارسة','كيف نُفّذ القرار؟','شواهد التنفيذ والممارسات الناتجة'],
  ['🔄','رصد التغيير','ما الذي تغيّر؟','شواهد التغيير والتطور في الأداء'],
  ['📈','قياس الأثر','ماذا تحقق للطلبة؟','مؤشرات كمية ونوعية لأثر القرار'],
  ['💡','التغذية الراجعة والتحسين','كيف نطوّر الأثر؟','خطة تحسين مبنية على النتائج'],
  ['⭐','إبراز القرارات ذات الأثر','قرارات صنعت أثراً','توثيق التجارب وتبادل الخبرات']
];
const EXAMPLE = [
  ['القرار','تفعيل الزيارات الصفية لمتابعة جودة التدريس.'],
  ['المبرر','تدني مستوى الطلبة في مهارة القراءة.'],
  ['الممارسة','تنفيذ جولات تعلم وزيارات صفية وتقديم تغذية راجعة للمعلمين.'],
  ['التغيير','توظيف استراتيجيات متنوعة لتنمية مهارات القراءة.'],
  ['الأثر','تحسن مستوى الطلبة في مهارات القراءة وفق القياس القبلي والبعدي.'],
  ['التحسين','استمرار المتابعة وتعميم الممارسات الناجحة.']
];
function aboutHTML(){
  return `<section class="about">
    <div class="ab-head reveal"><span class="ab-kick">عن المبادرة</span><h2>${h(S.pub.title)}</h2><p class="shimmer-dark">${h(S.pub.slogan)}</p></div>
    <div class="ab-idea reveal">
      <div class="ab-q">❝</div>
      <p>مبادرة إشرافية تهدف إلى متابعة القرارات الإدارية التي يتخذها مدير المدرسة، وتحليل مدى انعكاسها على تطوير الممارسات الإدارية والتعليمية، والتحقق من أثرها في تحسين جودة التعليم والتعلم ورفع المستوى التحصيلي للطلبة.</p>
      <div class="ab-facts">
        <div><i>👥</i><small>الفئة المستهدفة</small><b>مديرو المدارس</b></div>
        <div><i>📅</i><small>الفترة الزمنية</small><b>العام الدراسي ${h(S.pub.year)}</b></div>
        <div><i>🏆</i><small>المخرج النهائي</small><b>سجل «قرارات صنعت أثراً»</b></div>
      </div>
    </div>
    <h3 class="ab-title reveal">رحلة القرار: من القرار إلى الأثر</h3>
    <div class="journey">${JOURNEY.map(([ic,n,q,o],i)=>`<div class="jn reveal" style="transition-delay:${i*70}ms"><span class="jn-no">${i+1}</span><div class="jn-ic">${ic}</div><b>${n}</b><em>${q}</em><small>${o}</small></div>`).join('')}</div>
    <h3 class="ab-title reveal">نموذج تطبيقي</h3>
    <div class="example reveal">${EXAMPLE.map(([k,v])=>`<div class="ex"><span>${k}</span><p>${v}</p></div>`).join('')}</div>
  </section>`;
}
function revealOnScroll(){
  const els=document.querySelectorAll('.reveal');
  if(!('IntersectionObserver' in window)){ els.forEach(e=>e.classList.add('shown')); return; }
  const io=new IntersectionObserver(es=>es.forEach(e=>{ if(e.isIntersecting){ e.target.classList.add('shown'); io.unobserve(e.target); } }),{threshold:.15});
  els.forEach(e=>io.observe(e));
}
async function doLogin(){
  const code=enDigits($('#lgCode').value).trim(); $('#lgErr').textContent='';
  try{
    if(S.loginMode==='school'){
      const id=$('#lgSchool').value; if(!id) throw 'اختاري اسم المدرسة';
      const r=await api('schoolLogin',id,code); S.role='school'; S.token=r.token; S.school=r.school;
    } else { const r=await api('adminLogin',code); S.role='admin'; S.token=r.token; S.tab='dash'; }
    SS.setItem('qa_sess',JSON.stringify({role:S.role,token:S.token,school:S.school,tab:S.tab}));
    await loadData();
  }catch(e){ $('#lgErr').textContent=e.message||e; }
}
function logout(){ SS.removeItem('qa_sess'); Object.assign(S,{role:null,token:null,school:null,data:null,ed:null}); $('#ov')&&$('#ov').remove(); renderHeader(); renderLogin(); }
async function loadData(){
  S.data = await api(S.role==='admin'?'getAdminData':'getSchoolData', S.token);
  if(S.role==='admin'){ const s=S.data.settings; S.pub={title:s.title,slogan:s.slogan,year:s.year,types:s.types}; }
  renderHeader(); render();
}
function render(){ if(S.role==='admin') renderAdmin(); else renderSchool(); if(S.ed) renderEditor(); }

/* =====================================================================
   واجهة المدرسة
   ===================================================================== */
function kpis(list){ return `<div class="grid g4" style="margin-bottom:20px">${list.map(([v,l])=>`<div class="card kpi"><span class="v">${v}</span><span class="l">${l}</span></div>`).join('')}</div>`; }
function avg(a){ return a.length? Math.round(a.reduce((x,y)=>x+y,0)/a.length):0; }
function schoolName(id){ const s=(S.data.schools||[]).find(x=>x.id===id); return s?s.name:(S.school&&S.school.id===id?S.school.name:''); }

function decisionCard(d, showSchool){
  const done=stageDone(d), ev=S.data.evidence.filter(e=>e.decisionId===d.id).length, dl=delta(d), cur=done.indexOf(false);
  return `<div class="card dc" onclick="openEditor('${d.id}')">
    <div class="row"><span class="chip">${h(d.type||'قرار')}</span>${d.approved?'<span class="chip gold">⭐ قرار صنع أثراً</span>':''}</div>
    <div class="t">${h(d.title||'قرار بدون عنوان')}</div>
    ${showSchool?`<div class="sub">${h(schoolName(d.schoolId))}</div>`:''}
    <div class="steps">${done.map((x,i)=>`<b class="${x?'d':''}" title="${STAGES[i].n}"></b>`).join('')}</div>
    <div class="meta"><span>${cur<0?'✅ مكتمل':'ينقص: '+STAGES.filter((s,i)=>!done[i]).map(s=>s.n).join('، ')}</span><span>📎 ${ev} شاهد</span>
      ${dl!=null?`<span>الأثر: <span class="delta ${dl<0?'neg':''}">${dl>0?'+':''}${dl} نقطة</span></span>`:''}</div>
  </div>`;
}
function renderSchool(){
  const D=S.data.decisions, E=S.data.evidence, deltas=D.map(delta).filter(x=>x!=null);
  $('#app').innerHTML = `<div class="wrap">
    <div class="hero">
      <div class="grow"><h2>قرارات ${h(S.school.name)}</h2>
        <div class="sub" style="font-size:14.5px">كل قرار في صفحة واحدة: اكتبي، أو ارفعي ملفاً أو صورة أو رابطاً.</div></div>
      <button class="btn gold big" onclick="newDecision()">＋ إضافة قرار</button>
    </div>
    ${D.length?kpis([[D.length,'قرارات'],[E.length,'شواهد'],[D.filter(d=>doneCount(d)===4).length,'قرارات مكتملة'],[(deltas.length?'+'+avg(deltas):'—'),'متوسط الأثر (نقطة)']]):''}
    ${D.length? `<div class="dlist">${D.slice().sort((a,b)=>b.updated>a.updated?1:-1).map(d=>decisionCard(d)).join('')}</div>`
      : `<div class="card empty"><div style="font-size:44px">🎯</div><h3>ابدئي بأول قرار</h3><p>اضغطي على نوع القرار، وسيُكتب العنوان تلقائياً.</p><button class="btn gold big" onclick="newDecision()">＋ إضافة قرار</button></div>`}
  </div>`;
}

/* =====================================================================
   محرر القرار — ثلاث خطوات
   ===================================================================== */
function newDecision(){
  S.ed={d:{id:'n'+Date.now().toString(36),schoolId:S.school.id,title:'',type:'',date:new Date().toISOString().slice(0,10),pre:'',post:''},isNew:true,dirty:true};
  renderEditor();
}
function openEditor(id){ const d=JSON.parse(JSON.stringify(S.data.decisions.find(x=>x.id===id))); if(!d.practice) d.practice=practiceText(d); S.ed={d,dirty:false}; renderEditor(); }
function closeEditor(){ if(S.ed&&S.ed.dirty&&S.role==='school'&&!confirm('توجد تعديلات غير محفوظة. إغلاق دون حفظ؟')) return; S.ed=null; $('#ov')&&$('#ov').remove(); }

function fld(label,key,type='text',extra=''){
  const v=S.ed.d[key]??'';
  if(type==='area') return `<div class="fld"><label class="f">${label}</label><textarea class="in" data-k="${key}" ${extra}>${h(v)}</textarea></div>`;
  return `<div class="fld"><label class="f">${label}</label><input class="in" type="${type}" data-k="${key}" value="${h(v)}" ${extra}></div>`;
}

function pickType(t){ const d=S.ed.d; d.type=t; if(!d.title||Object.values(TITLE_HINT).includes(d.title)) d.title=TITLE_HINT[t]||''; S.ed.dirty=true; keepScroll(renderEditor); if(!d.title) setTimeout(()=>$('[data-k=title]').focus(),0); }
function renderEditor(){
  const d=S.ed.d, ro=S.role==='admin', types=S.pub.types||[], dl=delta(d);
  const ev=S.data.evidence.filter(e=>e.decisionId===d.id);
  let ov=$('#ov'); if(!ov){ ov=document.createElement('div'); ov.id='ov'; ov.className='ov'; document.body.appendChild(ov); ov.addEventListener('click',e=>{ if(e.target===ov) closeEditor(); }); }
  ov.innerHTML = `<div class="ed">
    <div class="ed-head"><div class="grow"><b style="font-size:18px">${h(d.title||'قرار جديد')}</b>
      <div class="sub">${ro?h(schoolName(d.schoolId)):'اكتبي ما تريدين، أو ارفعي ملفاً أو صورة أو رابطاً. العنوان فقط هو المطلوب.'}</div></div>
      <button class="btn sm ghost" onclick="closeEditor()">إغلاق ✕</button></div>
    <div class="ed-body ${ro?'ro':''}" id="edBody">
      <label class="f">نوع القرار</label>
      <div class="pick">${types.map(t=>`<button class="pk ${d.type===t?'on':''}" onclick="pickType(this.dataset.v)" data-v="${h(t)}">${h(t)}</button>`).join('')}</div>
      ${fld('عنوان القرار','title','text','class="in big" placeholder="مثال: تفعيل الزيارات الصفية لمتابعة جودة التدريس"')}
      <div class="grid g3 trio">
        ${fld('لماذا؟ <small>المبرر</small>','problem','area','placeholder="مثال: تدني مستوى الطلبة في مهارة القراءة"')}
        ${fld('ماذا فعلنا؟ <small>الممارسة</small>','practice','area','placeholder="مثال: جولات تعلم أسبوعية، وزيارات صفية مع تغذية راجعة"')}
        ${fld('ماذا تحقق؟ <small>الأثر</small>','impactNotes','area','placeholder="مثال: ارتفعت نسبة الإتقان من 48٪ إلى 71٪"')}
      </div>
      ${ro?'':`<div class="drop" id="evDrop" onclick="$('#evF').click()"><div class="dz-ic">📤</div><b>ارفعي الملفات والصور هنا — يمكن اختيار أكثر من ملف معاً</b>
        <span>اسحبيها أو اضغطي للاختيار — صور، PDF، Word، Excel، فيديو. وملف نتائج الطلبة (Excel أو PDF) يُحسب أثره تلقائياً.</span>
        <input type="file" id="evF" multiple hidden onchange="addFiles(this.files)"></div>
      <div class="linkrow"><span>🔗</span><input class="in" id="evU" placeholder="أو الصقي رابطاً أو أكثر: Canva، Google Drive، يوتيوب… (افصلي بين الروابط بمسافة)" style="direction:ltr;text-align:right"><button class="btn" onclick="addLink()">إضافة</button></div>`}
      ${ev.length?`<div class="ev">${ev.map(evCard).join('')}</div>`:(ro?'<p class="sub">لا توجد ملفات أو روابط.</p>':'')}
      ${anaView(d.analysis,ro)}
      ${!d.analysis&&dl!=null?`<div class="pp-line">الأثر بالأرقام: قبل <b>${h(d.pre)}٪</b> ← بعد <b>${h(d.post)}٪</b> <span class="delta ${dl<0?'neg':''}">(${dl>0?'+':''}${dl} نقطة)</span></div>`:''}
      <details class="adv noro"><summary>إدخال النتيجة بالأرقام (اختياري)</summary>
        <div class="row" style="margin-top:10px;align-items:end">
          <div style="width:120px">${fld('قبل (٪)','pre','number')}</div><div style="width:120px">${fld('بعد (٪)','post','number')}</div>
          <a href="#" onclick="dlTemplate();return false" style="margin-bottom:22px">⬇️ نموذج ملف نتائج جاهز</a>
        </div></details>
      ${d.approved&&!ro?`<div class="sup"><b>⭐ اختارت المشرفة هذا القرار ضمن «قرارات صنعت أثراً»</b>${d.supNote?`<div style="margin-top:6px">${h(d.supNote)}</div>`:''}</div>`:''}
      ${ro?supPanel(d):(d.supFeedback?`<div class="sup"><b>💬 ملاحظات المشرفة:</b><div>${h(d.supFeedback)}</div></div>`:'')}
    </div>
    ${ro?'':`<div class="ed-foot">${S.ed.isNew?'':`<button class="btn sm danger" onclick="delDecision()">حذف القرار</button>`}<div class="grow"></div>
      <button class="btn gold big" onclick="saveDecision().then(()=>{closeEditor()}).catch(()=>{})">حفظ ✓</button></div>`}
  </div>`;
  const body=$('#edBody');
  if(ro){ body.querySelectorAll('input,select,textarea').forEach(x=>x.disabled=true); body.querySelectorAll('.noro').forEach(x=>x.remove()); body.querySelectorAll('.pk').forEach(b=>b.disabled=true); body.querySelectorAll('.sup input,.sup textarea,.sup button').forEach(x=>x.disabled=false); return; }
  body.addEventListener('input',onEdInput); body.addEventListener('change',onEdInput);
  const u=$('#evU'); u.addEventListener('keydown',e=>{ if(e.key==='Enter') addLink(); });
  const z=$('#evDrop'); z.addEventListener('dragover',e=>{e.preventDefault();z.classList.add('over')}); z.addEventListener('dragleave',()=>z.classList.remove('over'));
  z.addEventListener('drop',e=>{e.preventDefault();z.classList.remove('over'); if(e.dataTransfer.files.length) addFiles(e.dataTransfer.files);});
}
function linkKind(u){ return /canva\.com/i.test(u)?'canva': /drive\.google|docs\.google/i.test(u)?'drive': /youtu\.?be|vimeo/i.test(u)?'video':'link'; }
/* رابط المعاينة داخل الموقع: Drive، مستندات Google، Canva، يوتيوب */
function embedOf(e){
  if(e.fileId) return 'https://drive.google.com/file/d/'+e.fileId+'/preview';
  const u=e.url||''; let m;
  if((m=u.match(/drive\.google\.com\/file\/d\/([\w-]+)/))||(m=u.match(/drive\.google\.com\/open\?id=([\w-]+)/))) return 'https://drive.google.com/file/d/'+m[1]+'/preview';
  if(m=u.match(/docs\.google\.com\/(document|presentation|spreadsheets)\/d\/([\w-]+)/)) return 'https://docs.google.com/'+m[1]+'/d/'+m[2]+'/preview';
  if(m=u.match(/canva\.com\/design\/([\w-]+)(?:\/([\w-]+))?/)) return 'https://www.canva.com/design/'+m[1]+(m[2]&&!/^(view|edit|watch)$/.test(m[2])?'/'+m[2]:'')+'/view?embed';
  if(m=u.match(/(?:youtube\.com\/watch\?v=|youtu\.be\/|youtube\.com\/shorts\/)([\w-]{6,})/)) return 'https://www.youtube.com/embed/'+m[1];
  return null;
}
function evCard(e){
  const [l,ic]=EV_KINDS[e.kind]||['شاهد','📎'];
  return `<div class="evc" onclick="viewEv('${e.id}')" title="عرض"><div class="th" ${e.thumb?`style="background-image:url('${e.thumb}')"`:''}>${e.thumb?'':ic}<span class="eye">👁 عرض</span></div>
    <div class="bd"><b>${h(e.title)}</b><span class="sub">${l} · ${h(e.date)}</span>
    ${e.by==='admin'?'<span class="sub" style="color:#8a6d00">أضافته المشرفة</span>':''}
    ${(S.role==='school'&&e.by!=='admin')||(S.role==='admin'&&e.by==='admin')?`<a href="#" class="del" onclick="event.stopPropagation();delEv('${e.id}');return false">حذف</a>`:''}</div></div>`;
}
function viewEv(id){
  const e=S.data.evidence.find(x=>x.id===id); if(!e) return;
  const src=embedOf(e), img=!src&&e.thumb?e.thumb:null;
  if(!src&&!img){ if(e.url) window.open(e.url,'_blank','noopener'); else toast('المعاينة تعمل بعد نشر الموقع على Google Apps Script'); return; }
  const v=document.createElement('div'); v.className='viewer';
  v.innerHTML=`<div class="vw"><div class="row" style="padding:10px 14px"><b class="grow">${h(e.title)}</b>
    ${e.url?`<a class="btn sm ghost" href="${h(e.url)}" target="_blank" rel="noopener">فتح في صفحة جديدة ↗</a>`:''}
    <button class="btn sm ghost" onclick="this.closest('.viewer').remove()">إغلاق ✕</button></div>
    ${img?`<div class="vimg"><img src="${img}" alt=""></div>`:`<iframe src="${h(src)}" allow="autoplay; fullscreen" allowfullscreen></iframe>`}</div>`;
  v.addEventListener('click',ev=>{ if(ev.target===v) v.remove(); }); document.body.appendChild(v);
}
function supPanel(d){
  return `<div class="sup"><h3>رأي المشرفة</h3>
    <label class="f">ملاحظات وتوصيات للمدرسة</label>
    <textarea class="in" id="supF" placeholder="ملاحظات وتوصيات للمدرسة…">${h(d.supFeedback||'')}</textarea>
    <label class="star-pick"><input type="checkbox" id="supA" ${d.approved?'checked':''}> اختيار القرار ضمن «قرارات صنعت أثراً» ⭐</label>
    <label class="f">ما تكتبه المشرفة عن القرار وأثره في السجل</label>
    <textarea class="in" id="supN" placeholder="مثال: قرار نوعي رفع نسبة الإتقان بوضوح، ويُعمَّم على المدارس…">${h(d.supNote||'')}</textarea>
    ${supAttach(d.id)}
    <div class="row" style="margin-top:10px"><div class="grow"></div><button class="btn gold" onclick="saveReview('${d.id}')">حفظ</button></div></div>`;
}
/* مرفقات المشرفة: عدة ملفات وصور وروابط */
function supAttach(id){
  return `<label class="f">مرفقات المشرفة (ملفات، صور، روابط — أكثر من واحد)</label>
    <div class="row"><button class="btn ghost" onclick="$('#supFiles_${id}').click()">📎 إرفاق ملفات أو صور</button>
      <input type="file" id="supFiles_${id}" multiple hidden onchange="adminAttach('${id}',this.files,'')">
      <input class="in grow" id="supL_${id}" placeholder="روابط Canva أو Drive أو يوتيوب… (افصلي بمسافة)" style="direction:ltr;text-align:right;flex:1;min-width:200px">
      <button class="btn ghost" onclick="adminAttach('${id}',null,$('#supL_${id}').value)">إضافة الروابط</button></div>`;
}
async function adminAttach(id,files,links){
  files=files?[...files]:[]; const L=splitLinks(links);
  if(L.some(u=>!/^https?:\/\//i.test(u))) return toast('كل رابط يجب أن يبدأ بـ https://');
  const n=files.length+L.length; if(!n) return;
  try{ let k=0;
    for(const f of files){ toast(`جارٍ الرفع ${++k} من ${n}…`); if(f.size>20*1024*1024) throw 'حجم الملف «'+f.name+'» أكبر من 20 ميجابايت';
      S.data.evidence.push(await api('addEvidence',S.token,{decisionId:id,stage:3,title:f.name.replace(/\.[^.]+$/,''),kind:guessKind(f.name),fileName:f.name,mime:f.type||'application/octet-stream',fileData:await readFile(f)})); }
    for(const u of L){ toast(`جارٍ الإضافة ${++k} من ${n}…`); S.data.evidence.push(await api('addEvidence',S.token,{decisionId:id,stage:3,title:linkTitle(u),kind:linkKind(u),url:u})); }
    if(S.ed) keepScroll(renderEditor); else renderAdmin(); toast(`تمت إضافة ${n} ✓`);
  }catch(e){ fail(e); }
}
function onEdInput(e){
  const t=e.target, d=S.ed.d; if(!t.dataset.k) return; S.ed.dirty=true;
  d[t.dataset.k]= t.type==='checkbox'?t.checked : t.type==='number'?(t.value===''?'':+t.value) : t.value;
  if(e.type==='change' && (t.dataset.k==='pre'||t.dataset.k==='post')){ d.analysis=null; keepScroll(renderEditor); }
}
function keepScroll(fn){ const y=$('#edBody')&&$('#edBody').scrollTop; fn(); if($('#edBody')) $('#edBody').scrollTop=y; }


async function saveDecision(silent){
  const d=S.ed.d; if(!d.title){ S.ed.stage=1; renderEditor(); toast('اكتبي عنوان القرار أولاً'); throw 'no-title'; }
  if(S.ed.isNew) delete d.id;
  if(!hasPP(d) && d.impactNotes){ const p=extractPercents(d.impactNotes); if(p){ d.pre=p[0]; d.post=p[1]; } }
  d.stage=doneCount(d);
  const saved=await api('saveDecision',S.token,d);
  const i=S.data.decisions.findIndex(x=>x.id===saved.id); if(i>=0) S.data.decisions[i]=saved; else S.data.decisions.push(saved);
  S.ed.d=JSON.parse(JSON.stringify(saved)); S.ed.isNew=false; S.ed.dirty=false;
  renderSchool(); renderEditor(); if(!silent) toast('تم الحفظ ✓');
}
async function delDecision(){ if(!confirm('حذف القرار وجميع شواهده؟')) return; try{ await api('deleteDecision',S.token,S.ed.d.id); S.ed=null; $('#ov').remove(); await loadData(); toast('تم الحذف'); }catch(e){fail(e)} }

function readFile(f){ return new Promise((res,rej)=>{ const r=new FileReader(); r.onload=()=>res(String(r.result).split(',')[1]); r.onerror=rej; r.readAsDataURL(f); }); }
async function uploadEvidence(file,title,kind,stage,url){
  if(file && file.size>20*1024*1024) throw 'حجم الملف «'+file.name+'» أكبر من 20 ميجابايت';
  if(S.ed.isNew||S.ed.dirty) await saveDecision(true);
  const payload={decisionId:S.ed.d.id,stage:stage||1,title,kind,url:url||''};
  if(file){ payload.fileName=file.name; payload.mime=file.type||'application/octet-stream'; payload.fileData=await readFile(file); }
  const ev=await api('addEvidence',S.token,payload); S.data.evidence.push(ev);
  renderSchool(); keepScroll(renderEditor);
}
async function addFiles(files){
  files=[...files]; if(!files.length) return;
  try{ let got=false;
    for(let i=0;i<files.length;i++){ toast(files.length>1?`جارٍ رفع ${i+1} من ${files.length}…`:'جارٍ الرفع…');
      await uploadEvidence(files[i],files[i].name.replace(/\.[^.]+$/,''),guessKind(files[i].name));
      if(await tryAnalyze(files[i])) got=true; }
    keepScroll(renderEditor);
    toast(got?'تم الرفع، وقُرئت النتائج وحُسب الأثر تلقائياً ✓':(files.length>1?`تم رفع ${files.length} ملفات ✓`:'تم الرفع ✓'));
  }catch(e){ if(e!=='no-title') fail(e); }
}
function splitLinks(t){ return String(t||'').split(/\s+/).map(x=>x.trim()).filter(Boolean); }
function linkTitle(u){ return {canva:'تصميم Canva',drive:'ملف Google Drive',video:'فيديو',link:'رابط'}[linkKind(u)]; }
async function addLink(){
  const L=splitLinks($('#evU').value); if(!L.length) return;
  const bad=L.filter(u=>!/^https?:\/\//i.test(u)); if(bad.length) return toast('كل رابط يجب أن يبدأ بـ https://');
  try{ for(const u of L) await uploadEvidence(null,linkTitle(u),linkKind(u),null,u);
    toast(L.length>1?`تمت إضافة ${L.length} روابط ✓`:'تمت إضافة الرابط ✓ — اضغطي عليه لعرضه'); }catch(e){ if(e!=='no-title') fail(e); }
}
async function delEv(id){ if(!confirm('حذف الملف/الرابط؟')) return; try{ await api('deleteEvidence',S.token,id); S.data.evidence=S.data.evidence.filter(x=>x.id!==id); if(S.role==='admin') renderAdmin(); else renderSchool(); if(S.ed) keepScroll(renderEditor); }catch(e){fail(e)} }

/* =====================================================================
   لوحة المشرفة
   ===================================================================== */
const ATABS=[['dash','المؤشرات'],['schools','المدارس والرموز'],['decisions','القرارات'],['evidence','الشواهد'],['impact','قرارات صنعت أثراً'],['settings','الإعدادات']];
function setTab(t){ S.tab=t; const s=JSON.parse(SS.getItem('qa_sess')||'{}'); s.tab=t; SS.setItem('qa_sess',JSON.stringify(s)); renderAdmin(); window.scrollTo(0,0); }
function schoolStats(){
  const {schools,decisions,evidence}=S.data;
  return schools.map(s=>{ const D=decisions.filter(d=>d.schoolId===s.id); const dl=D.map(delta).filter(x=>x!=null);
    return {s,n:D.length,ev:evidence.filter(e=>e.schoolId===s.id).length,pct:avg(D.map(pct)),imp:dl.length?avg(dl):null,stars:D.filter(d=>d.approved).length,
      last:D.reduce((m,d)=>d.updated>m?d.updated:m,'')}; });
}
function bars(rows,cls=''){ const mx=Math.max(1,...rows.map(r=>r[1])); return `<div class="bars">${rows.map(([l,v])=>`<div class="bar ${cls}"><span>${h(l)}</span><span class="tr"><i style="width:${v/mx*100}%"></i></span><b>${v}</b></div>`).join('')}</div>`; }

function renderAdmin(){
  const {schools,decisions,evidence,settings}=S.data;
  let body='';
  if(S.tab==='dash'){
    const active=schools.filter(s=>s.active), part=active.filter(s=>decisions.some(d=>d.schoolId===s.id));
    const dl=decisions.map(delta).filter(x=>x!=null);
    const byType=(settings.types||[]).map(t=>[t,decisions.filter(d=>d.type===t).length]).filter(r=>r[1]);
    const reach=STAGES.map((s,i)=>[s.k+'. '+s.n,decisions.filter(d=>stageDone(d)[i]).length]);
    const evKind=Object.entries(EV_KINDS).map(([k,[l,ic]])=>[ic+' '+l,evidence.filter(e=>e.kind===k).length]).filter(r=>r[1]);
    const top=decisions.filter(d=>delta(d)!=null).sort((a,b)=>delta(b)-delta(a)).slice(0,5);
    const A=decisions.map(d=>d.analysis).filter(Boolean), nS=A.reduce((x,a)=>x+a.n,0), nI=A.reduce((x,a)=>x+a.improved,0);
    body=`${kpis([[part.length+' / '+active.length,'مدارس بدأت التوثيق'],[decisions.length,'قرارات مسجلة'],[evidence.length,'شواهد مرفوعة'],[(dl.length?'+'+avg(dl):'—'),'متوسط الأثر على الطلبة (نقطة)']])}
      ${kpis([[avg(decisions.map(pct))+'٪','متوسط اكتمال القرارات'],[nS||'—','طلبة شملهم التحليل'],[nS?Math.round(nI/nS*100)+'٪':'—','نسبة الطلبة المتحسّنين'],[decisions.filter(d=>d.approved).length,'قرارات صنعت أثراً ⭐']])}
      <div class="grid g2">
        <div class="card"><h3>أنواع القرارات</h3>${byType.length?bars(byType):'<span class="sub">لا بيانات</span>'}</div>
        <div class="card"><h3>اكتمال عناصر القرارات</h3>${bars(reach,'gold')}
          <h3 style="margin-top:18px">أنواع الشواهد</h3>${evKind.length?bars(evKind):'<span class="sub">لا بيانات</span>'}</div>
        <div class="card"><h3>أعلى القرارات أثراً (قبل ← بعد)</h3>
          <table class="t"><tr><th>القرار</th><th>المدرسة</th><th>قبل</th><th>بعد</th><th>الأثر</th></tr>
          ${top.map(d=>`<tr class="cl" onclick="openEditor('${d.id}')"><td>${d.approved?'<span class="star">⭐</span> ':''}${h(d.title)}</td><td class="sub">${h(schoolName(d.schoolId))}</td><td>${d.pre}٪</td><td>${d.post}٪</td><td class="delta">+${delta(d)}</td></tr>`).join('')||'<tr><td colspan="5" class="sub">لا توجد قياسات بعد</td></tr>'}</table></div>
        <div class="card"><h3>مدارس تحتاج متابعة</h3>
          ${schoolStats().filter(x=>x.s.active&&x.pct<40).map(x=>`<div class="row" style="margin-bottom:6px"><span class="grow">${h(x.s.name)}</span><span class="chip warn">${x.n?x.pct+'٪ اكتمال':'لم تبدأ'}</span></div>`).join('')||'<span class="sub">جميع المدارس تسير بشكل جيد 👏</span>'}
        </div>
      </div>`;
  }
  if(S.tab==='schools'){
    body=`<div class="card" style="margin-bottom:16px">
      <div class="row"><h3 class="grow" style="margin:0">إضافة المدارس</h3>
        <button class="btn ghost" onclick="exportCodes()">⬇️ تنزيل الأسماء والرموز (Excel)</button>
        <button class="btn ghost" onclick="printCodes()">🖨️ طباعة الرموز</button></div>
      <div class="grid g2" style="margin-top:12px">
        <div class="drop" id="scDrop" onclick="$('#scF').click()"><div class="dz-ic">📄</div><b>رفع قائمة المدارس — Excel أو PDF أو CSV</b>
          <span>يقرأ الموقع أسماء المدارس من الملف، ويولّد لكل مدرسة رمزاً خاصاً. إذا كان في الملف عمود «الرمز» يُستخدم كما هو.</span>
          <input type="file" id="scF" hidden accept=".xlsx,.xls,.csv,.txt,.pdf,.ods" onchange="importSchoolsFile(this.files[0])"></div>
        <div><label class="f">أو الصقي الأسماء (اسم مدرسة في كل سطر)</label><textarea class="in" id="scTxt" style="min-height:96px"></textarea>
          <div class="row" style="margin-top:8px"><button class="btn" onclick="importSchoolsText()">قراءة الأسماء</button></div></div>
      </div>
      ${S.imp?`<div class="imp"><div class="row"><b class="grow">وُجدت ${S.imp.length} مدرسة — راجعي القائمة ثم اضغطي إضافة</b>
          <button class="btn sm ghost" onclick="S.imp=null;renderAdmin()">إلغاء</button><button class="btn gold" onclick="confirmImport()">إضافة المحدد</button></div>
        <div class="implist">${S.imp.map((x,i)=>{ const dup=schools.some(s=>s.name.trim()===x.name); return `<label class="${dup?'dup':''}"><input type="checkbox" data-imp="${i}" ${dup?'disabled':'checked'}> ${h(x.name)} ${x.code?`<span class="code">${h(x.code)}</span>`:''}${dup?' <small>(موجودة)</small>':''}</label>`; }).join('')}</div></div>`:''}
    </div>
    <div class="card"><table class="t"><tr><th>#</th><th>المدرسة</th><th>الرمز</th><th>القرارات</th><th>الشواهد</th><th>الاكتمال</th><th>الأثر</th><th></th></tr>
      ${schoolStats().map((x,i)=>`<tr style="${x.s.active?'':'opacity:.5'}"><td class="sub">${i+1}</td><td><b class="cl" onclick="S.f.school='${x.s.id}';setTab('decisions')" style="cursor:pointer">${h(x.s.name)}</b></td>
        <td><span class="code">${h(x.s.code)}</span></td><td>${x.n}</td><td>${x.ev}</td>
        <td><span class="pbar"><i style="width:${x.pct}%"></i></span>${x.pct}٪</td><td>${x.imp==null?'—':`<span class="delta">+${x.imp}</span>`}</td>
        <td style="white-space:nowrap"><button class="btn sm ghost" onclick="copyCode('${h(x.s.code)}')">نسخ</button>
          <button class="btn sm ghost" onclick="renameSchool('${x.s.id}')">تعديل</button>
          <button class="btn sm ghost" onclick="newCode('${x.s.id}')">رمز جديد</button>
          <button class="btn sm ${x.s.active?'danger':'ghost'}" onclick="saveSchool('${x.s.id}',null,${!x.s.active})">${x.s.active?'إيقاف':'تفعيل'}</button></td></tr>`).join('')}
    </table></div>`;
  }
  if(S.tab==='decisions'){
    const f=S.f; let L=decisions.filter(d=>(!f.school||d.schoolId===f.school)&&(!f.type||d.type===f.type)&&(!f.st||(f.st==='imp'?delta(d)!=null:f.st==='star'?d.approved:true)));
    body=`<div class="filters">
      <select class="in" onchange="S.f.school=this.value;renderAdmin()"><option value="">كل المدارس</option>${schools.map(s=>`<option value="${s.id}" ${f.school===s.id?'selected':''}>${h(s.name)}</option>`).join('')}</select>
      <select class="in" onchange="S.f.type=this.value;renderAdmin()"><option value="">كل الأنواع</option>${(settings.types||[]).map(t=>`<option ${f.type===t?'selected':''}>${h(t)}</option>`).join('')}</select>
      <select class="in" onchange="S.f.st=this.value;renderAdmin()"><option value="">كل الحالات</option><option value="imp" ${f.st==='imp'?'selected':''}>قيس أثرها</option><option value="star" ${f.st==='star'?'selected':''}>معتمدة ⭐</option></select>
      <span class="sub" style="align-self:center">${L.length} قرار</span></div>
      ${L.length?`<div class="dlist">${L.map(d=>decisionCard(d,true)).join('')}</div>`:'<div class="card empty">لا توجد قرارات مطابقة</div>'}`;
  }
  if(S.tab==='evidence'){
    const f=S.f; const L=evidence.filter(e=>(!f.eschool||e.schoolId===f.eschool)&&(!f.ekind||e.kind===f.ekind)&&(!f.estage||+e.stage===+f.estage));
    body=`<div class="filters">
      <select class="in" onchange="S.f.eschool=this.value;renderAdmin()"><option value="">كل المدارس</option>${schools.map(s=>`<option value="${s.id}" ${f.eschool===s.id?'selected':''}>${h(s.name)}</option>`).join('')}</select>
      <select class="in" onchange="S.f.ekind=this.value;renderAdmin()"><option value="">كل الأنواع</option>${Object.entries(EV_KINDS).map(([k,[l]])=>`<option value="${k}" ${f.ekind===k?'selected':''}>${l}</option>`).join('')}</select>
      <span class="sub" style="align-self:center">${L.length} شاهد</span></div>
      <div class="ev">${L.map(e=>{ const d=decisions.find(x=>x.id===e.decisionId)||{}; return evCard(e).replace('<div class="bd">',`<div class="bd"><span class="sub">${h(schoolName(e.schoolId))}</span><a href="#" onclick="openEditor('${d.id}');return false" class="sub">${h(d.title||'')}</a>`); }).join('')||'<div class="card empty">لا توجد شواهد</div>'}</div>`;
  }
  if(S.tab==='impact'){
    const L=decisions.filter(d=>d.approved).sort((a,b)=>(delta(b)||0)-(delta(a)||0));
    const rest=decisions.filter(d=>!d.approved);
    const adminEv=id=>evidence.filter(e=>e.decisionId===id&&e.by==='admin');
    body=`<div class="card noprint pickcard"><h3>⭐ إضافة قرار إلى السجل</h3>
        <p class="sub" style="margin-top:0">اختاري القرار، واكتبي رأيك فيه وأثره، ويمكنك إرفاق ملفات وصور وروابط بعد الإضافة.</p>
        <select class="in" id="impPick"><option value="">— اختاري القرار —</option>${schools.map(s=>{ const ds=rest.filter(d=>d.schoolId===s.id); return ds.length?`<optgroup label="${h(s.name)}">${ds.map(d=>`<option value="${d.id}">${h(d.title||'قرار بدون عنوان')}${delta(d)!=null?' ('+(delta(d)>0?'+':'')+delta(d)+' نقطة)':''}</option>`).join('')}</optgroup>`:''; }).join('')}</select>
        <textarea class="in" id="impNote" style="margin-top:10px" placeholder="ما تكتبه المشرفة عن القرار وأثره…"></textarea>
        <div class="row" style="margin-top:10px"><div class="grow"></div><button class="btn gold" onclick="addToRecord()">إضافة إلى السجل ⭐</button></div></div>
      <div class="row noprint" style="margin:16px 0 14px"><div class="grow sub">القرارات التي اختارتها المشرفة — للعرض في اللقاءات الإشرافية وتبادل الخبرات.</div><button class="btn ghost" onclick="window.print()">🖨️ طباعة السجل</button></div>
      <div class="printhead"><h2>سجل «قرارات صنعت أثراً» — ${h(settings.title)} ${h(settings.year)}</h2><div>فكرة: الدكتورة نعيمة بنت حميد العلوي — مشرفة إدارة مدرسية · تصميم وإعداد: الأستاذة أحلام بنت علي الحمداني</div></div>
      <div class="hl">${L.map(d=>`<div class="card hlc"><div class="row"><span class="chip">${h(d.type)}</span><span class="chip gold">⭐ صنع أثراً</span></div>
        <h3 style="margin:10px 0 2px">${h(d.title)}</h3><div class="sub">${h(schoolName(d.schoolId))}</div>
        <dl class="chain"><dt>المبرر</dt><dd>${h(d.problem||'—')}</dd><dt>الممارسة</dt><dd>${h(practiceText(d)||'—')}</dd>
        <dt>الأثر</dt><dd>${delta(d)!=null?`<b>${d.pre}٪ ← ${d.post}٪</b> <span class="delta">(+${delta(d)})</span> `:''}${h(d.indicator||d.impactNotes||'')}</dd></dl>
        <div class="supnote"><b>✍️ رأي المشرفة</b><textarea class="in" id="note_${d.id}" placeholder="اكتبي رأيك في القرار وأثره…">${h(d.supNote||'')}</textarea><span class="pnote">${h(d.supNote||'')}</span></div>
        ${adminEv(d.id).length?`<div class="ev">${adminEv(d.id).map(evCard).join('')}</div>`:''}
        <div class="noprint" style="margin-top:8px">${supAttach(d.id)}</div>
        <div class="row noprint" style="margin-top:10px"><button class="btn sm ghost" onclick="openEditor('${d.id}')">عرض القرار كاملاً</button><div class="grow"></div>
          <button class="btn sm danger" onclick="recordSet('${d.id}',false)">إزالة من السجل</button>
          <button class="btn sm gold" onclick="recordSet('${d.id}',true)">حفظ الرأي</button></div></div>`).join('')||'<div class="card empty">لم تُضِف المشرفة أي قرار بعد</div>'}</div>`;
  }
  if(S.tab==='settings'){
    body=`<div class="card" style="max-width:720px"><h3>بيانات المبادرة</h3>
        <div class="fld"><label class="f">اسم المبادرة</label><input class="in" id="stTitle" value="${h(settings.title)}"></div>
        <div class="fld"><label class="f">الشعار</label><input class="in" id="stSlogan" value="${h(settings.slogan)}"></div>
        <div class="fld"><label class="f">العام الدراسي</label><input class="in" id="stYear" value="${h(settings.year)}"></div>
        <div class="fld"><label class="f">أنواع القرارات (نوع في كل سطر)</label><textarea class="in" id="stTypes" rows="7">${h((settings.types||[]).join('\n'))}</textarea></div>
        <button class="btn gold" onclick="saveSettings()">حفظ الإعدادات</button></div>
      <div class="card" style="max-width:720px;margin-top:16px;border-top:5px solid var(--gold)"><h3>🔑 رمز دخول المشرفة</h3>
        <p class="sub" style="margin-top:0">الرمز الحالي: <code id="curAdm" style="direction:ltr;display:inline-block;font-size:16px;letter-spacing:2px">••••••</code>
          <a href="#" onclick="const c=$('#curAdm');c.textContent=c.textContent.startsWith('•')?${h(JSON.stringify(String(settings.adminCode||'')))}:'••••••';return false">إظهار / إخفاء</a></p>
        <div class="grid g2"><div class="fld"><label class="f">الرمز الجديد</label><input class="in" id="admNew" type="password" autocomplete="new-password" style="direction:ltr;text-align:right"></div>
          <div class="fld"><label class="f">تأكيد الرمز الجديد</label><input class="in" id="admNew2" type="password" autocomplete="new-password" style="direction:ltr;text-align:right"></div></div>
        <p class="sub">4 أحرف أو أرقام على الأقل. بعد الحفظ يُستخدم الرمز الجديد للدخول، ويتوقف الرمز القديم.</p>
        <button class="btn gold" onclick="changeAdminCode()">تغيير الرمز</button></div>`;
  }
  $('#app').innerHTML=`<div class="wrap"><div class="tabs">${ATABS.map(([k,l])=>`<button class="tab ${S.tab===k?'on':''}" onclick="setTab('${k}')">${l}</button>`).join('')}</div>${body}</div>`;
  const z=$('#scDrop'); if(z){ z.addEventListener('dragover',e=>{e.preventDefault();z.classList.add('over')}); z.addEventListener('dragleave',()=>z.classList.remove('over'));
    z.addEventListener('drop',e=>{e.preventDefault();z.classList.remove('over'); if(e.dataTransfer.files[0]) importSchoolsFile(e.dataTransfer.files[0]);}); }
}
async function importSchoolsFile(f){
  if(!f) return;
  try{ toast('جارٍ قراءة الملف…'); const L=schoolsFromRows(await readTable(f)); if(!L.length) throw 'لم أجد أسماء مدارس في الملف'; S.imp=L; renderAdmin(); }catch(e){ fail(e); }
}
function importSchoolsText(){ const L=schoolsFromRows(parseText($('#scTxt').value).map(r=>[r.join(' ')])); if(!L.length) return toast('لم أجد أسماء'); S.imp=L; renderAdmin(); }
async function confirmImport(){
  const pick=[...document.querySelectorAll('[data-imp]')].filter(x=>x.checked).map(x=>S.imp[+x.dataset.imp]);
  if(!pick.length) return toast('لم تُحدَّد أي مدرسة');
  try{ const r=await api('adminImportSchools',S.token,pick); S.data.schools=r.schools; S.imp=null; renderAdmin(); toast(`أُضيفت ${r.added} مدرسة وتم توليد رموزها ✓`); }catch(e){fail(e)}
}
function exportCodes(){ downloadCSV('أسماء-المدارس-والرموز.csv',[['م','اسم المدرسة','رمز الدخول','الحالة']].concat(S.data.schools.map((s,i)=>[i+1,s.name,s.code,s.active?'فعالة':'موقوفة']))); }
function printCodes(){
  const w=window.open('','_blank'); if(!w) return toast('اسمحي بالنوافذ المنبثقة للطباعة');
  w.document.write(`<html dir="rtl"><head><meta charset="utf-8"><title>رموز المدارس</title><style>body{font-family:Tajawal,Arial;padding:20px}h2{text-align:center}.g{display:grid;grid-template-columns:1fr 1fr;gap:10px}.c{border:1.5px dashed #0f4c5c;border-radius:10px;padding:12px}.c b{display:block;font-size:15px}.c span{font-family:monospace;font-size:22px;letter-spacing:2px;direction:ltr;display:inline-block;margin-top:6px;color:#0f4c5c}</style></head><body>
    <h2>${h(S.data.settings.title)} — رموز دخول المدارس</h2><div class="g">${S.data.schools.filter(s=>s.active).map(s=>`<div class="c"><b>${h(s.name)}</b>الرمز: <span>${h(s.code)}</span></div>`).join('')}</div></body></html>`);
  w.document.close(); setTimeout(()=>w.print(),300);
}
async function renameSchool(id){ const s=S.data.schools.find(x=>x.id===id); const n=prompt('اسم المدرسة',s.name); if(n&&n.trim()) saveSchool(id,n.trim(),s.active); }
async function reviewSave_(id,r){ const d=await api('adminReview',S.token,id,r); const i=S.data.decisions.findIndex(x=>x.id===id); S.data.decisions[i]=d; return d; }
async function addToRecord(){
  const id=$('#impPick').value; if(!id) return toast('اختاري القرار أولاً');
  const d=S.data.decisions.find(x=>x.id===id);
  try{ await reviewSave_(id,{supFeedback:d.supFeedback||'',approved:true,supNote:$('#impNote').value}); renderAdmin(); toast('أُضيف القرار إلى السجل ⭐'); }catch(e){fail(e)}
}
async function recordSet(id,keep){
  if(!keep&&!confirm('إزالة القرار من السجل؟')) return;
  const d=S.data.decisions.find(x=>x.id===id), n=$('#note_'+id);
  try{ await reviewSave_(id,{supFeedback:d.supFeedback||'',approved:keep,supNote:n?n.value:(d.supNote||'')}); renderAdmin(); toast(keep?'تم الحفظ ✓':'أُزيل من السجل'); }catch(e){fail(e)}
}
async function saveReview(id){ try{ const d=await api('adminReview',S.token,id,{supFeedback:$('#supF').value,approved:$('#supA').checked,supNote:$('#supN').value}); const i=S.data.decisions.findIndex(x=>x.id===id); S.data.decisions[i]=d; S.ed.d=JSON.parse(JSON.stringify(d)); renderAdmin(); renderEditor(); toast('تم الحفظ ✓'); }catch(e){fail(e)} }
async function saveSchool(id,name,active){ try{ const s=S.data.schools.find(x=>x.id===id); S.data.schools=await api('adminSaveSchool',S.token,{id,name:name??s.name,active}); renderAdmin(); toast('تم ✓'); }catch(e){fail(e)} }
async function newCode(id){ if(!confirm('سيتوقف الرمز القديم عن العمل. متابعة؟')) return; try{ const c=await api('adminNewCode',S.token,id); S.data.schools.find(x=>x.id===id).code=c; renderAdmin(); toast('الرمز الجديد: '+c); }catch(e){fail(e)} }
function copyCode(c){ navigator.clipboard&&navigator.clipboard.writeText(c); toast('نُسخ الرمز '+c); }
async function changeAdminCode(){
  const a=enDigits($('#admNew').value).trim(), b=enDigits($('#admNew2').value).trim();
  if(a.length<4) return toast('الرمز يجب أن يكون 4 أحرف أو أرقام على الأقل');
  if(a!==b) return toast('الرمزان غير متطابقين');
  if(!confirm('تغيير رمز دخول المشرفة إلى الرمز الجديد؟')) return;
  try{ S.data.settings=await api('adminSaveSettings',S.token,{adminCode:a}); renderAdmin(); toast('تم تغيير رمز المشرفة ✓ — استخدميه في الدخول القادم'); }catch(e){fail(e)}
}
async function saveSettings(){
  const lines=id=>$(id).value.split('\n').map(x=>x.trim()).filter(Boolean);
  try{ S.data.settings=await api('adminSaveSettings',S.token,{title:$('#stTitle').value,slogan:$('#stSlogan').value,year:$('#stYear').value,types:lines('#stTypes')});
    const s=S.data.settings; S.pub={title:s.title,slogan:s.slogan,year:s.year,types:s.types}; renderHeader(); toast('تم حفظ الإعدادات ✓'); }catch(e){fail(e)}
}
document.addEventListener('keydown',e=>{ if(e.key==='Escape'&&S.ed) closeEditor(); });
window.__qaLoaded=true;
boot().catch(e=>{ console.error(e); try{ renderLogin(); }catch(x){ showFatal(e); } });
