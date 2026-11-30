// Inserts for "مبادرات تروى": evaluation form + full daily programme
(function(){
const AR='٠١٢٣٤٥٦٧٨٩';const toAr=n=>String(n).replace(/[0-9]/g,d=>AR[d]);
const cl=(v,a=0,b=1)=>Math.max(a,Math.min(b,v)),P=(t,a,b)=>cl((t-a)/(b-a)),eO=x=>1-Math.pow(1-x,3),eB=x=>{const c=1.7;return 1+(c+1)*Math.pow(x-1,3)+c*Math.pow(x-1,2)};
const CUE=window.INSCUES||{};
const st=document.getElementById('stage');
const css=document.createElement('style');css.textContent=`
#insE,#insD{position:absolute;inset:0;z-index:9000;opacity:0;font-family:Cairo}
.idim{position:absolute;inset:0;background:rgba(3,16,11,.92)}
.ipan{position:absolute;left:44px;right:44px;border-radius:30px;background:rgba(8,36,27,.96);border:1.5px solid rgba(233,196,106,.55);box-shadow:0 24px 60px rgba(0,0,0,.5)}
.sc{flex:1;border-radius:18px;padding:12px 4px;text-align:center;border:2px solid}
.sc b{display:block;font-size:44px;line-height:1.1}.sc span{display:block;font-size:24px;font-weight:900}.sc small{display:block;font-size:16px;font-weight:700;opacity:.85}
.cr{display:flex;align-items:center;gap:16px;padding:12px 18px;border-bottom:1px solid rgba(255,255,255,.08)}
.cr .no{width:46px;height:46px;flex:none;border-radius:50%;background:#e9c46a;color:#2a1a05;font-weight:900;font-size:26px;display:flex;align-items:center;justify-content:center}
.cr .nm{font-size:30px;font-weight:900;line-height:1.2}.cr .ds{font-size:20px;font-weight:700;color:#b9d8c6;line-height:1.35}
.cr .bx{width:84px;height:66px;flex:none;border-radius:14px;border:2px dashed rgba(233,196,106,.6);display:flex;align-items:center;justify-content:center;font-size:40px;font-weight:900;color:#f6dc8e}
.dpg{position:absolute;inset:0;opacity:0}
.dh{position:absolute;left:44px;right:44px;top:150px;height:190px;border-radius:30px;display:flex;flex-direction:column;align-items:center;justify-content:center;box-shadow:0 20px 50px rgba(0,0,0,.45)}
.dh b{font-size:62px;line-height:1.15}.dh span{font-size:32px;font-weight:800;opacity:.92}
.dchips{position:absolute;left:44px;right:44px;top:360px;display:flex;gap:12px;justify-content:center;flex-wrap:wrap}
.dchips div{padding:8px 20px;border-radius:24px;background:rgba(255,255,255,.08);border:1px solid rgba(255,255,255,.15);font-size:27px;font-weight:800}
.dlist{position:absolute;left:44px;right:44px;top:470px;display:flex;gap:14px}
.dcol{flex:1;border-radius:22px;background:rgba(8,36,27,.96);border:1px solid rgba(233,196,106,.35);padding:8px 14px}
.dr{display:flex;align-items:center;gap:10px;border-bottom:1px solid rgba(255,255,255,.06);opacity:0}
.dr .tm{flex:none;width:76px;font-size:22px;font-weight:900;color:#f6dc8e;text-align:center}
.dr .sn{font-size:23px;font-weight:800;white-space:nowrap;overflow:hidden;line-height:1.25}
.dr .sn i{font-style:normal;font-size:18px;color:#b9d8c6;font-weight:700}
.dbr{font-size:20px;font-weight:900;color:#2a1a05;background:#e9c46a;border-radius:10px;text-align:center;margin:4px 0;opacity:0}
.dcom{position:absolute;left:44px;right:44px;border-radius:24px;background:rgba(8,36,27,.96);border:1.5px solid rgba(233,196,106,.6);padding:14px 22px;opacity:0}
.dcom h4{font-size:30px;font-weight:900;color:#f6dc8e;margin-bottom:6px}
.dcom .mm{display:grid;grid-template-columns:1fr 1fr;gap:4px 18px}
.dcom .mm div{font-size:23px;font-weight:800;white-space:nowrap}
`;document.head.appendChild(css);
// ---------- evaluation ----------
const SCALE=[[5,'ممتاز','متحقق بشكل تام','#1a8a75'],[4,'جيد جدًا','بدرجة عالية','#2c6aa3'],[3,'جيد','بشكل متوسط','#c98a1b'],[2,'مقبول','بحدود ضعيفة','#d0652a'],[1,'ضعيف','غير متحقق','#a8323e']];
const CR=[['التوصيف الصحيح والدقيق','اكتمال عناصر التوصيف وارتباطها بحاجة المدرسة الفعلية'],['الارتباط بالأهداف التربوية','بناء الشخصية المتكاملة وتطوير العملية التعليمية التعلمية'],
 ['الشراكة الفاعلة وتكامل الأدوار','مشاركة أولياء الأمور ومؤسسات المجتمع المحلي'],['الابتكار والإبداع والأثر','أصالة الحلول ووضوح الأثر في تعلم الطلبة ونموهم'],['الاستدامة والتطوير المستمر','تنفيذ فصل دراسي كامل وخطة للتقييم والتطوير']];
const EX=[5,4,4,3,5];
const E=document.createElement('div');E.id='insE';
E.innerHTML=`<div class="idim"></div>
<div class="ipan" id="eP" style="top:120px;padding:30px 30px 26px">
 <div style="text-align:center;font-size:44px;font-weight:900;color:#f6dc8e">استمارة تقييم المبادرة التربوية</div>
 <div style="text-align:center;font-size:26px;font-weight:800;color:#b9d8c6;margin-bottom:20px">لمجالس أولياء الأمور | قسم إشراف الإدارة المدرسية والشراكة المجتمعية</div>
 <div style="font-size:28px;font-weight:900;margin-bottom:10px">مقياس التقييم المعتمد <span style="color:#f6dc8e">(من ١ إلى ٥)</span></div>
 <div id="eScale" style="display:flex;gap:10px">${SCALE.map(s=>`<div class="sc" style="border-color:${s[3]};background:${s[3]}22"><b style="color:${s[3]}">${toAr(s[0])}</b><span>${s[1]}</span><small>${s[2]}</small></div>`).join('')}</div>
 <div style="font-size:28px;font-weight:900;margin:22px 0 4px">بنود التقييم الأساسية</div>
 <div>${CR.map((c,i)=>`<div class="cr"><div class="no">${toAr(i+1)}</div><div style="flex:1;min-width:0"><div class="nm">${c[0]}</div><div class="ds">${c[1]}</div></div><div class="bx" id="eb${i}"></div></div>`).join('')}</div>
 <div id="eSum" style="margin-top:20px;display:flex;align-items:center;justify-content:center;gap:16px;opacity:0">
  <div style="font-size:30px;font-weight:900">المجموع الكلي</div>
  <div style="font-size:30px;font-weight:800;color:#b9d8c6;direction:ltr">${EX.map(toAr).join(' + ')} =</div>
  <div style="padding:6px 26px;border-radius:18px;background:#e9c46a;color:#2a1a05;font-size:46px;font-weight:900">${toAr(21)} / ${toAr(25)}</div></div>
 <div style="text-align:center;font-size:20px;color:#b9d8c6;font-weight:700;margin-top:8px">مثال توضيحي لاحتساب المجموع</div>
</div>`;
st.appendChild(E);
// ---------- days ----------
const D=window.DAYSDATA;
const DE=document.createElement('div');DE.id='insD';DE.innerHTML=`<div class="idim"></div><div style="position:absolute;left:0;right:0;top:60px;text-align:center;font-size:34px;font-weight:900;color:#f6dc8e">البرنامج الزمني لتصنيف المبادرات</div>`+
D.map((d,k)=>{const half=Math.ceil(d.s.length/2);const cols=[d.s.slice(0,half),d.s.slice(half)];const rh=d.s.length>18?47:52;
 const col=(arr,off)=>arr.map((s,j)=>{const idx=off+j;const brk=d.brAfter===idx?`<div class="dbr" data-k="${k}" data-j="${idx}">استراحة ٢٠ دقيقة | ${d.br}</div>`:'';return `<div class="dr" data-k="${k}" data-j="${idx}" style="height:${rh}px"><div class="tm">${s[0]}</div><div class="sn">${s[1]} <i>${s[2]}</i></div></div>`+brk}).join('');
 const listH=Math.ceil(d.s.length/2)*rh+40;
 return `<div class="dpg" id="dp${k}"><div class="dh" style="background:${d.c}"><b>${d.day} <span style="font-size:40px">| ولاية ${d.w}</span></b><span>${d.date}</span></div>
 <div class="dchips"><div>مكان التصنيف: <b style="color:#f6dc8e">مدرسة ${d.host}</b></div><div>${toAr(d.s.length)} مدرسة</div><div>${d.time}</div><div>٧ دقائق لكل مدرسة</div></div>
 <div class="dlist"><div class="dcol">${col(cols[0],0)}</div><div class="dcol">${col(cols[1],half)}</div></div>
 <div class="dcom" id="dc${k}" style="top:${470+listH+30}px"><h4>لجنة التصنيف (${toAr(d.m.length)} أعضاء)</h4><div class="mm">${d.m.map((m,i)=>`<div>${toAr(i+1)}. ${m}</div>`).join('')}</div></div></div>`}).join('');
st.appendChild(DE);
window.hostSeek=function(key,x){
 if(key!=='eval')E.style.opacity=0;if(key!=='days')DE.style.opacity=0;if(x<0)return;
 const Dd=window.INSD[key];const v=Math.min(eO(P(x,0,.45)),1-P(x,Dd-.45,Dd));
 if(key==='eval'){E.style.opacity=v;const c=CUE.eval;
   document.getElementById('eP').style.transform=`translateY(${(1-eO(P(x,.1,.7)))*80}px)`;
   [...document.querySelectorAll('#eScale .sc')].forEach((s,i)=>{const a=c.scale+i*c.step;const p=P(x,a,a+.4);s.style.transform=`scale(${.7+.3*eB(p)})`;s.style.opacity=.25+.75*cl(p*2)});
   EX.forEach((n,i)=>{const a=c.fill+i*.45;const b=document.getElementById('eb'+i);b.textContent=x>a?toAr(n):'';b.style.borderStyle=x>a?'solid':'dashed';b.style.transform=`scale(${x>a?1+.25*Math.max(0,1-(x-a)/.3):1})`});
   const sp=P(x,c.sum,c.sum+.5);const sm=document.getElementById('eSum');sm.style.opacity=eO(sp);sm.style.transform=`scale(${.8+.2*eB(sp)})`}
 if(key==='days'){DE.style.opacity=v;const c=CUE.days;
   D.forEach((d,k)=>{const a=c[k],b=k<D.length-1?c[k+1]:Dd;const pg=document.getElementById('dp'+k);const iv=P(x,a-.2,a+.35),ov=P(x,b-.35,b);
     pg.style.opacity=Math.min(eO(iv),k<D.length-1?1-ov:1);pg.style.transform=`translateX(${(1-eO(iv))*-140+eO(ov)*(k<D.length-1?140:0)}px)`;
     pg.querySelectorAll('.dr,.dbr').forEach(r=>{const j=+r.dataset.j;const ra=a+.3+j*.06;r.style.opacity=eO(P(x,ra,ra+.3))});
     const cm=document.getElementById('dc'+k);const ca=a+.5+d.s.length*.06;cm.style.opacity=eO(P(x,ca,ca+.4));cm.style.transform=`translateY(${(1-eO(P(x,ca,ca+.4)))*30}px)`})}
};
})();
