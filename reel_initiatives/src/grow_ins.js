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
.dchips div{padding:6px 16px;border-radius:22px;background:rgba(255,255,255,.08);border:1px solid rgba(255,255,255,.15);font-size:25px;font-weight:800}
.dlist{position:absolute;left:30px;right:30px;top:500px;display:flex;gap:14px}
.dcol{flex:1;border-radius:22px;background:rgba(8,36,27,.96);border:1px solid rgba(233,196,106,.35);padding:8px 14px}
.dr{display:flex;align-items:center;gap:10px;border-bottom:1px solid rgba(255,255,255,.06);opacity:0}
.dr .tm{flex:none;width:84px;font-size:26px;font-weight:900;color:#f6dc8e;text-align:center}
.dr .sn{font-size:28px;font-weight:800;white-space:nowrap;overflow:hidden;line-height:1.25}
.dr .sn i{font-style:normal;font-size:20px;color:#b9d8c6;font-weight:700}
.dbr{font-size:24px;font-weight:900;color:#2a1a05;background:#e9c46a;border-radius:10px;text-align:center;margin:4px 0;opacity:0}
.dcom{position:absolute;left:44px;right:44px;border-radius:24px;background:rgba(8,36,27,.96);border:1.5px solid rgba(233,196,106,.6);padding:14px 22px;opacity:0}
.dcom h4{font-size:34px;font-weight:900;color:#f6dc8e;margin-bottom:6px}
.dcom .mm{display:grid;grid-template-columns:1fr 1fr;gap:4px 18px}
.dcom .mm div{font-size:26px;font-weight:800;white-space:nowrap}
`;document.head.appendChild(css);
// ---------- evaluation ----------
const SCALE=[[5,'ممتاز','متحقق بشكل تام ومتفوق','#1a8a75'],[4,'جيد جدًا','متحقق بدرجة عالية','#2c6aa3'],[3,'جيد','متحقق بشكل متوسط','#c98a1b'],[2,'مقبول','متحقق بحدود ضعيفة','#d0652a'],[1,'ضعيف','غير متحقق','#a8323e']];
const CR=[['التوصيف الصحيح والدقيق للمبادرة وعرضها','اكتمال عناصر التوصيف وارتباطها بحاجة المدرسة الفعلية'],['الارتباط بالأهداف التربوية وبناء الشخصية','بناء الشخصية المتكاملة للطلبة وتطوير العملية التعليمية التعلمية'],
 ['الشراكة الفاعلة وتكامل الأدوار','مشاركة أولياء الأمور وأعضاء المجلس وإشراك مؤسسات المجتمع المحلي'],['الابتكار والإبداع والأثر المتحقق','الأصالة في حلول التحديات ووضوح الأثر في تعلم الطلبة ونموهم'],['الاستدامة والتطوير المستمر','تنفيذ فصل دراسي كامل على الأقل وخطة واضحة للتقييم والتطوير']];
const EX=[5,4,4,3,5];
const E=document.createElement('div');E.id='insE';
E.innerHTML=`<div class="idim"></div>
<div class="ipan" id="eP" style="top:120px;padding:30px 30px 26px">
 <div style="text-align:center;font-size:44px;font-weight:900;color:#f6dc8e">استمارة تصنيف المبادرة التربوية</div>
 <div style="text-align:center;font-size:26px;font-weight:800;color:#b9d8c6;margin-bottom:20px">لمجالس أولياء الأمور | قسم إشراف الإدارة المدرسية والشراكة المجتمعية</div>
 <div style="font-size:28px;font-weight:900;margin-bottom:10px">مقياس التصنيف المعتمد <span style="color:#f6dc8e">(من ١ إلى ٥)</span></div>
 <div id="eScale" style="display:flex;gap:10px">${SCALE.map(s=>`<div class="sc" style="border-color:${s[3]};background:${s[3]}22"><b style="color:${s[3]}">${toAr(s[0])}</b><span>${s[1]}</span><small>${s[2]}</small></div>`).join('')}</div>
 <div style="font-size:28px;font-weight:900;margin:22px 0 4px">بنود التصنيف الأساسية</div>
 <div>${CR.map((c,i)=>`<div class="cr"><div class="no">${toAr(i+1)}</div><div style="flex:1;min-width:0"><div class="nm">${c[0]}</div><div class="ds">${c[1]}</div></div><div class="bx" id="eb${i}"></div></div>`).join('')}</div>
 <div id="eSum" style="margin-top:20px;display:flex;align-items:center;justify-content:center;gap:16px;opacity:0">
  <div style="font-size:30px;font-weight:900">المجموع الكلي</div>
  <div style="font-size:30px;font-weight:800;color:#b9d8c6;direction:ltr">${EX.map(toAr).join(' + ')} =</div>
  <div style="padding:6px 26px;border-radius:18px;background:#e9c46a;color:#2a1a05;font-size:46px;font-weight:900">${toAr(21)} / ${toAr(25)}</div></div>
 <div style="text-align:center;font-size:20px;color:#b9d8c6;font-weight:700;margin-top:8px">مثال توضيحي لاحتساب المجموع الكلي</div>
</div>`;
st.appendChild(E);
// ---------- days (host + hanging committee + school leaves) ----------
const D=window.DAYSDATA;
const css2=document.createElement('style');css2.textContent=`
.gpg{position:absolute;inset:0;opacity:0;overflow:hidden}
.gglow{position:absolute;left:-200px;right:-200px;top:-300px;height:900px;border-radius:50%;opacity:.55;filter:blur(40px)}
.gh{position:absolute;left:44px;right:44px;top:96px;height:120px;border-radius:30px;display:flex;align-items:center;justify-content:center;gap:26px;box-shadow:0 16px 40px rgba(0,0,0,.45);border:1.5px solid rgba(255,255,255,.18)}
.gh b{font-size:58px;font-weight:900}.gh span{font-size:30px;font-weight:800;opacity:.92}
.hm{position:absolute;left:465px;top:240px;width:150px;height:150px;border-radius:50%;background:radial-gradient(circle at 35% 30%,#fff1c2,#e2b04f 60%,#a8781f);box-shadow:0 0 60px rgba(246,220,142,.6);display:flex;align-items:center;justify-content:center}
.hrays{position:absolute;left:390px;top:165px;width:300px;height:300px}
.hn{position:absolute;left:0;right:0;top:404px;text-align:center;font-size:46px;font-weight:900;color:#f6dc8e;white-space:nowrap;text-shadow:0 0 30px rgba(246,220,142,.35)}
.bdg{position:absolute;top:278px;width:250px;height:76px;border-radius:38px;background:rgba(8,40,29,.95);border:1.5px solid rgba(233,196,106,.55);display:flex;flex-direction:column;align-items:center;justify-content:center;line-height:1.15}
.bdg b{font-size:30px;font-weight:900;color:#f6dc8e}.bdg small{font-size:19px;font-weight:800;color:#b9d8c6}
.ctl{position:absolute;left:0;right:0;top:486px;text-align:center;font-size:34px;font-weight:900;color:#fff}
.ctl em{font-style:normal;color:#f6dc8e}
.lan{position:absolute;width:244px;height:92px;border-radius:22px;background:linear-gradient(180deg,rgba(40,30,8,.96),rgba(22,16,4,.96));border:1.8px solid #e2b04f;box-shadow:0 0 26px rgba(246,220,142,.28);display:flex;align-items:center;justify-content:center;text-align:center;padding:0 12px;font-size:22px;font-weight:900;line-height:1.3;color:#fff6dc;transform-origin:50% -40px;opacity:0}
.slb{position:absolute;left:0;right:0;top:902px;text-align:center;font-size:30px;font-weight:900;color:#9fe3b8}
.slb:before,.slb:after{content:'';display:inline-block;width:150px;height:2px;background:linear-gradient(90deg,transparent,#3ddc84);vertical-align:middle;margin:0 18px}
.slb:after{background:linear-gradient(90deg,#3ddc84,transparent)}
.pill{position:absolute;width:496px;display:flex;align-items:center;gap:8px;padding:0 12px;border-radius:40px;background:rgba(8,40,29,.95);border:1.5px solid rgba(110,220,150,.5);opacity:0;box-shadow:0 6px 18px rgba(0,0,0,.35)}
.pill .lf{width:30px;height:30px;flex:none}
.pill .tm{flex:none;font-size:25px;font-weight:900;color:#f6dc8e;width:70px;text-align:center}
.pill .nm{font-size:28px;font-weight:800;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}.pill .nm i{font-style:normal;font-size:20px;color:#b9d8c6}
.pill.host{background:linear-gradient(90deg,#e2b04f,#f6dc8e);border-color:#fff1c2;color:#2a1a05;box-shadow:0 0 26px rgba(246,220,142,.5)}
.pill.host .tm,.pill.host .nm i{color:#3a2405}
.ffly{position:absolute;width:8px;height:8px;border-radius:50%;background:#ffe9a6;box-shadow:0 0 14px 4px rgba(255,220,120,.6)}
`;document.head.appendChild(css2);
const LEAF='<svg class="lf" viewBox="0 0 24 24"><path d="M12 22 C4 16 4 8 12 2 C20 8 20 16 12 22Z" fill="#3ddc84"/><path d="M12 22 V6" stroke="#0b3b29" stroke-width="1.4"/></svg>';
const HOUSE='<svg width="84" height="84" viewBox="0 0 24 24"><path d="M3 21 H21 M5 21 V10 H19 V21 M3 10 L12 3 L21 10 M10 21 V15 H14 V21" fill="none" stroke="#3a2405" stroke-width="1.8" stroke-linejoin="round"/></svg>';
const HOUSEs='<svg class="lf" viewBox="0 0 24 24"><path d="M3 21 H21 M5 21 V10 H19 V21 M3 10 L12 3 L21 10 M10 21 V15 H14 V21" fill="none" stroke="#3a2405" stroke-width="2" stroke-linejoin="round"/></svg>';
let rs=7;const rnd=()=>{rs=(rs*16807)%2147483647;return rs/2147483647};
const FF=[...Array(26)].map(()=>[rnd()*1080,rnd()*1920,rnd()*6.28,.3+rnd()*.7]);
const DE=document.createElement('div');DE.id='insD';
DE.innerHTML=`<div class="idim" style="background:rgba(3,16,11,.985)"></div>`+FF.map((f,i)=>`<div class="ffly" id="ff${i}"></div>`).join('')+D.map((d,k)=>{
 const n=d.s.length,rows=Math.ceil(n/2),rh=Math.min(74,(1850-956)/rows);
 // committee lanterns: two rows hanging from a golden branch
 const m=d.m,r1=Math.ceil(m.length/2),r2=m.length-r1;
 const cx=(cnt,i)=>1080-(1080/cnt)*(i+.5); // RTL order
 const BY=(x)=>560+22*Math.sin(Math.PI*x/1080); // branch y
 const lan=m.map((nm,i)=>{const row=i<r1?0:1,j=row?i-r1:i,cnt=row?r2:r1,x=cx(cnt,j),y=row?760:620;return {nm,x,y,row,i}});
 const th=lan.map(L=>{const y0=L.row?L.y-118:BY(L.x)+4;return `<line class="th" data-i="${L.i}" x1="${L.x}" y1="${y0}" x2="${L.x}" y2="${L.y}" stroke="#e2b04f" stroke-width="2" opacity=".8" pathLength="1" stroke-dasharray="1" stroke-dashoffset="1"/>`}).join('');
 const pos=d.s.map((s,j)=>{const col=j<rows?0:1,r=col?j-rows:j;return [col,956+r*rh]});
 return `<div class="gpg" id="gp${k}"><div class="gglow" style="background:radial-gradient(closest-side,${d.c},transparent)"></div>
 <div class="gh" style="background:${d.c}"><b>${d.day}</b><span>${d.date} | ولاية ${d.w}</span></div>
 <svg class="hrays abs" viewBox="0 0 300 300">${[...Array(16)].map((_,i)=>`<line x1="150" y1="150" x2="${150+140*Math.cos(i*Math.PI/8)}" y2="${150+140*Math.sin(i*Math.PI/8)}" stroke="#f6dc8e" stroke-width="3" stroke-linecap="round" opacity=".35"/>`).join('')}</svg>
 <div class="hm">${HOUSE}</div>
 <div class="bdg" style="right:70px"><b>${toAr(n)} مدرسة</b><small>مشاركة</small></div>
 <div class="bdg" style="left:70px"><b>${d.time}</b><small>توقيت العرض</small></div>
 <div class="hn">مدرسة ${d.host}</div>
 <div class="ctl">لجنة التصنيف <em>ليوم ${d.day}</em></div>
 <svg class="abs" width="1080" height="1920" style="left:0;top:0"><path class="br" d="M40 560 Q 540 604 1040 560" stroke="#e2b04f" stroke-width="5" fill="none" stroke-linecap="round" pathLength="1" stroke-dasharray="1" stroke-dashoffset="1"/>${th}</svg>
 ${lan.map(L=>`<div class="lan" data-i="${L.i}" style="left:${L.x-122}px;top:${L.y}px">${L.nm}</div>`).join('')}
 <div class="slb">المدارس المشاركة</div>
 ${d.s.map((s,j)=>{const [col,y]=pos[j];const h=d.host.startsWith(s[1]);return `<div class="pill${h?' host':''}" data-j="${j}" style="${col?'left:40px':'right:40px'};top:${y}px;height:${rh-12}px">${h?HOUSEs:LEAF}<div class="tm">${s[0]}</div><div class="nm" style="${(s[1]+s[2]).length>30?'font-size:20px':(s[1]+s[2]).length>24?'font-size:23px':''}">${s[1]} <i>${s[2]}</i></div></div>`}).join('')}
 </div>`}).join('');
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
   FF.forEach((f,i)=>{const e=document.getElementById('ff'+i);e.style.left=(f[0]+40*Math.sin(x*.5+f[2]))+'px';e.style.top=(((f[1]-x*18*f[3])%1920)+1920)%1920+'px';e.style.opacity=.25+.5*Math.abs(Math.sin(x*1.3+f[2]))});
   D.forEach((d,k)=>{const a=c.pg*k+.2,b=c.pg*(k+1)+.2;const pg=document.getElementById('gp'+k);const iv=P(x,a-.2,a+.4),ov=P(x,b-.4,b);
     pg.style.opacity=Math.min(eO(iv),1-ov);pg.style.transform=`scale(${1+.04*ov})`;
     pg.querySelector('.gh').style.transform=`translateY(${(1-eO(P(x,a,a+.6)))*-60}px)`;
     const hm=pg.querySelector('.hm');hm.style.transform=`scale(${eB(P(x,a+.2,a+.8))})`;
     pg.querySelector('.hrays').style.transform=`rotate(${x*12}deg) scale(${eO(P(x,a+.4,a+1.1))})`;
     const hn=pg.querySelector('.hn'),hp=P(x,a+.8,a+1.4);hn.style.opacity=eO(hp);hn.style.transform=`translateY(${(1-eO(hp))*30}px)`;
     pg.querySelectorAll('.bdg').forEach((e,i)=>{const p=P(x,a+1.3+i*.3,a+1.8+i*.3);e.style.opacity=eO(p);e.style.transform=`translateX(${(1-eO(p))*(i?-80:80)}px)`});
     const n=d.s.length,s0=a+1.8,span=c.cm-2.6;
     const sl=pg.querySelector('.slb');sl.style.opacity=eO(P(x,s0-.3,s0+.3));
     pg.querySelectorAll('.pill').forEach(pl=>{const j=+pl.dataset.j;const ra=s0+j*span/n;const p=P(x,ra,ra+.4);pl.style.opacity=eO(p);
       pl.style.transform=`translateY(${(1-eO(p))*-26}px) scale(${(.7+.3*eB(p))*(pl.classList.contains('host')?1+.03*Math.sin(x*4):1)})`});
     const cs=a+c.cm+.3;
     const ct=pg.querySelector('.ctl'),cp=P(x,cs-.2,cs+.4);ct.style.opacity=eO(cp);ct.style.transform=`scale(${.8+.2*eB(cp)})`;
     pg.querySelector('.br').style.strokeDashoffset=1-eO(P(x,cs,cs+.9));
     pg.querySelectorAll('.th').forEach(e=>{const i=+e.dataset.i,ta=cs+.7+i*.32;e.style.strokeDashoffset=1-eO(P(x,ta,ta+.3))});
     pg.querySelectorAll('.lan').forEach(e=>{const i=+e.dataset.i,ta=cs+.9+i*.32,p=P(x,ta,ta+.35);const dt=Math.max(0,x-ta);
       e.style.opacity=eO(p);e.style.transform=`translateY(${(1-eO(p))*-50}px) rotate(${10*Math.exp(-dt*1.6)*Math.sin(dt*7)*(p>0?1:0)}deg)`;
       e.style.boxShadow=`0 0 ${26+30*Math.max(0,1-dt/0.8)}px rgba(246,220,142,${.28+.4*Math.max(0,1-dt/0.8)})`})})}
};
})();
