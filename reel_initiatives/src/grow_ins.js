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
// ---------- days (garden style) ----------
const D=window.DAYSDATA;
const css2=document.createElement('style');css2.textContent=`
.gpg{position:absolute;inset:0;opacity:0}
.gh{position:absolute;left:44px;right:44px;top:110px;height:130px;border-radius:28px;display:flex;align-items:center;justify-content:center;gap:24px;box-shadow:0 16px 40px rgba(0,0,0,.4)}
.gh b{font-size:52px}.gh span{font-size:30px;font-weight:800;opacity:.92}
.med{position:absolute;left:290px;top:270px;width:500px;height:300px;display:flex;flex-direction:column;align-items:center;justify-content:center;text-align:center}
.med .ring{position:absolute;left:150px;top:0;width:200px;height:200px;border-radius:50%;background:radial-gradient(circle at 35% 30%,#fff1c2,#e2b04f 60%,#a8781f);box-shadow:0 0 50px rgba(246,220,142,.6);display:flex;align-items:center;justify-content:center}
.med .hn{position:absolute;top:208px;left:-200px;right:-200px;font-size:42px;font-weight:900;color:#f6dc8e;white-space:nowrap}
.med .hs{position:absolute;top:262px;left:-200px;right:-200px;font-size:26px;font-weight:800;color:#b9d8c6}
.pill{position:absolute;width:490px;display:flex;align-items:center;gap:10px;padding:0 14px;border-radius:40px;background:rgba(8,40,29,.95);border:1.5px solid rgba(110,220,150,.55);opacity:0;box-shadow:0 6px 18px rgba(0,0,0,.35)}
.pill .lf{width:34px;height:34px;flex:none}
.pill .tm{flex:none;font-size:27px;font-weight:900;color:#f6dc8e;width:70px;text-align:center}
.pill .nm{font-size:30px;font-weight:800;white-space:nowrap;overflow:hidden}.pill .nm i{font-style:normal;font-size:21px;color:#b9d8c6}
.cbox{position:absolute;left:44px;right:44px;top:640px;opacity:0}
.cbox h3{text-align:center;font-size:46px;font-weight:900;color:#f6dc8e;margin-bottom:24px}
.mem{display:flex;align-items:center;gap:20px;height:104px;margin:0 0 16px;padding:0 22px;border-radius:26px;background:rgba(8,40,29,.95);border:1.5px solid rgba(233,196,106,.35);opacity:.0}
.mem .av{width:70px;height:70px;flex:none;border-radius:50%;display:flex;align-items:center;justify-content:center;font-size:32px;font-weight:900;color:#2a1a05;background:radial-gradient(circle at 35% 30%,#fff1c2,#e2b04f 60%,#a8781f)}
.mem .mn{font-size:36px;font-weight:900}.mem .mr{font-size:22px;font-weight:700;color:#b9d8c6}
`;document.head.appendChild(css2);
const ROLE={'د. أحمد بن عبدالله بن علي الغفيلي':'رئيس قسم إشراف الإدارة المدرسية والشراكة المجتمعية','سعيد بن عبدالله بن علي الجابري':'مشرف أول إدارة مدرسية','شيخة بنت سالم بن حمدان العلوي':'مشرفة تنمية علاقات مجتمعية'};
const DE=document.createElement('div');DE.id='insD';
DE.innerHTML=`<div class="idim" style="background:rgba(3,16,11,.98)"></div>`+D.map((d,k)=>{const n=d.s.length,rows=Math.ceil(n/2),rh=Math.min(66,(1830-640)/rows);
 const pos=d.s.map((s,j)=>{const col=j<rows?0:1,r=col?j-rows:j;return [col,640+r*rh]});
 const vines=pos.map(([col,y],j)=>{const x2=col?520:560,sx=540,sy=470;const ex=col?40+490:1080-40-490;return `<path class="vn" data-j="${j}" d="M${sx} ${sy} C ${sx} ${sy+120}, ${col?ex+40:ex-40} ${y-40}, ${col?ex:ex} ${y+rh/2-4}" pathLength="1" stroke="#3ddc84" stroke-width="3" fill="none" opacity=".55" stroke-dasharray="1" stroke-dashoffset="1"/>`}).join('');
 return `<div class="gpg" id="gp${k}"><div class="gh" style="background:${d.c}"><b>${d.day}</b><span>${d.date} | ولاية ${d.w}</span></div>
 <svg class="abs" width="1080" height="1920" style="left:0;top:0">${vines}</svg>
 <div class="med"><div class="ring"><svg width="110" height="110" viewBox="0 0 24 24"><path d="M3 21 H21 M5 21 V10 H19 V21 M3 10 L12 3 L21 10 M10 21 V15 H14 V21" fill="none" stroke="#3a2405" stroke-width="1.8" stroke-linejoin="round"/></svg></div>
  <div class="hn">مدرسة ${d.host}</div><div class="hs">المدرسة المستضيفة | ${toAr(n)} مدرسة | ${d.time}</div></div>
 ${d.s.map((s,j)=>{const [col,y]=pos[j];return `<div class="pill" data-j="${j}" style="${col?'left:40px':'right:40px'};top:${y}px;height:${rh-10}px"><svg class="lf" viewBox="0 0 24 24"><path d="M12 22 C4 16 4 8 12 2 C20 8 20 16 12 22Z" fill="#3ddc84"/><path d="M12 22 V6" stroke="#0b3b29" stroke-width="1.4"/></svg><div class="tm">${s[0]}</div><div class="nm">${s[1]} <i>${s[2]}</i></div></div>`}).join('')}
 <div class="cbox" id="cb${k}"><h3>لجنة التصنيف</h3>${d.m.map((m,i)=>`<div class="mem" data-i="${i}"><div class="av">${toAr(i+1)}</div><div><div class="mn">${m}</div>${ROLE[m]?`<div class="mr">${ROLE[m]}</div>`:''}</div></div>`).join('')}</div></div>`}).join('');
st.appendChild(DE);
const CORE=['د. أحمد بن عبدالله بن علي الغفيلي','سعيد بن عبدالله بن علي الجابري','شيخة بنت سالم بن حمدان العلوي'];
const OTH=[];D.forEach(d=>d.m.forEach(m=>{if(!CORE.includes(m)&&!OTH.includes(m))OTH.push(m)}));
const css3=document.createElement('style');css3.textContent=`
.pill.host{background:linear-gradient(90deg,#e2b04f,#f6dc8e);border-color:#fff1c2;color:#2a1a05;box-shadow:0 0 30px rgba(246,220,142,.55)}
.pill.host .tm,.pill.host .nm i{color:#3a2405}
.cpg{position:absolute;inset:0;opacity:0}
.cpg h3{position:absolute;left:0;right:0;top:150px;text-align:center;font-size:76px;font-weight:900;color:#f6dc8e;text-shadow:0 0 40px rgba(246,220,142,.45)}
.cpg .ln{position:absolute;left:340px;right:340px;top:262px;height:3px;background:linear-gradient(90deg,transparent,#e2b04f,transparent)}
.core{position:absolute;top:330px;width:320px;height:330px;display:flex;flex-direction:column;align-items:center;text-align:center;opacity:0}
.core .rg{width:150px;height:150px;border-radius:50%;background:radial-gradient(circle at 35% 30%,#fff1c2,#e2b04f 60%,#a8781f);box-shadow:0 0 40px rgba(246,220,142,.55);display:flex;align-items:center;justify-content:center;margin-bottom:22px}
.core .cn{font-size:32px;font-weight:900;line-height:1.35}
.om{position:absolute;width:480px;height:132px;border-radius:30px;background:rgba(8,40,29,.95);border:1.5px solid rgba(110,220,150,.5);display:flex;align-items:center;gap:18px;padding:0 22px;opacity:0;box-shadow:0 8px 22px rgba(0,0,0,.35)}
.om .lf{width:46px;height:46px;flex:none}.om .on{font-size:31px;font-weight:800;line-height:1.3}
`;document.head.appendChild(css3);
D.forEach((d,k)=>{const pg=document.getElementById('gp'+k);
 pg.querySelector('.hn').textContent=toAr(d.s.length)+' مدرسة';pg.querySelector('.hs').textContent=d.time;
 pg.querySelectorAll('.pill').forEach(pl=>{const nm=d.s[+pl.dataset.j][1];if(d.host.startsWith(nm)){pl.classList.add('host');pl.querySelector('.lf').outerHTML='<svg class="lf" viewBox="0 0 24 24"><path d="M3 21 H21 M5 21 V10 H19 V21 M3 10 L12 3 L21 10 M10 21 V15 H14 V21" fill="none" stroke="#3a2405" stroke-width="2" stroke-linejoin="round"/></svg>'}});
 const cb=document.getElementById('cb'+k);cb.remove()});
const LEAF='<svg class="lf" viewBox="0 0 24 24"><path d="M12 22 C4 16 4 8 12 2 C20 8 20 16 12 22Z" fill="#3ddc84"/><path d="M12 22 V6" stroke="#0b3b29" stroke-width="1.4"/></svg>';
const STAR='<svg width="62" height="62" viewBox="0 0 24 24"><path d="M12 2 L14.6 8.6 L21.6 9 L16.2 13.4 L18 20.2 L12 16.4 L6 20.2 L7.8 13.4 L2.4 9 L9.4 8.6Z" fill="#3a2405"/></svg>';
const css4=document.createElement('style');css4.textContent=`
.dcm{position:absolute;inset:0;opacity:0}
.dcm h4{position:absolute;left:0;right:0;top:640px;text-align:center;font-size:62px;font-weight:900;color:#f6dc8e;text-shadow:0 0 36px rgba(246,220,142,.45)}
.dcm .ln{position:absolute;left:360px;right:360px;top:735px;height:3px;background:linear-gradient(90deg,transparent,#e2b04f,transparent)}
.dcm .core{top:790px;height:300px}.dcm .core .rg{width:120px;height:120px;margin-bottom:16px}
.dcm .om{height:120px}
`;document.head.appendChild(css4);
D.forEach((d,k)=>{const pg=document.getElementById('gp'+k);const ot=d.m.filter(m=>!CORE.includes(m));
 const el=document.createElement('div');el.className='dcm';
 el.innerHTML=`<h4>لجنة التصنيف</h4><div class="ln"></div>`+CORE.map((m,i)=>`<div class="core" data-i="${i}" style="left:${[720,380,40][i]}px"><div class="rg">${STAR}</div><div class="cn">${m}</div></div>`).join('')
  +ot.map((m,i)=>{const col=ot.length===1?-1:i%2,r=ot.length===1?0:Math.floor(i/2);return `<div class="om" data-i="${i}" style="${col<0?'left:300px':col?'left:40px':'right:40px'};top:${1130+r*140}px">${LEAF}<div class="on">${m}</div></div>`}).join('');
 pg.appendChild(el)});
window.hostSeek=function(key,x){
 if(key!=='eval')E.style.opacity=0;if(key!=='days')DE.style.opacity=0;if(x<0)return;
 const Dd=window.INSD[key];const v=Math.min(eO(P(x,0,.45)),1-P(x,Dd-.45,Dd));
 if(key==='eval'){E.style.opacity=v;const c=CUE.eval;
   document.getElementById('eP').style.transform=`translateY(${(1-eO(P(x,.1,.7)))*80}px)`;
   [...document.querySelectorAll('#eScale .sc')].forEach((s,i)=>{const a=c.scale+i*c.step;const p=P(x,a,a+.4);s.style.transform=`scale(${.7+.3*eB(p)})`;s.style.opacity=.25+.75*cl(p*2)});
   EX.forEach((n,i)=>{const a=c.fill+i*.45;const b=document.getElementById('eb'+i);b.textContent=x>a?toAr(n):'';b.style.borderStyle=x>a?'solid':'dashed';b.style.transform=`scale(${x>a?1+.25*Math.max(0,1-(x-a)/.3):1})`});
   const sp=P(x,c.sum,c.sum+.5);const sm=document.getElementById('eSum');sm.style.opacity=eO(sp);sm.style.transform=`scale(${.8+.2*eB(sp)})`}
 if(key==='days'){DE.style.opacity=v;const c=CUE.days;
   D.forEach((d,k)=>{const a=c.pg*k+.2,b=c.pg*(k+1)+.2;const pg=document.getElementById('gp'+k);const iv=P(x,a-.2,a+.4),ov=P(x,b-.35,b);
     pg.style.opacity=Math.min(eO(iv),1-ov);
     const n=d.s.length,span=c.cm-2.2;const hide=P(x,a+c.cm,a+c.cm+.6);const dc=pg.querySelector('.dcm'),cs=a+c.cm+.3;
     pg.querySelector('.med').style.transform=`scale(${eB(P(x,a,a+.6))})`;
     pg.querySelectorAll('.vn').forEach(vn=>{const j=+vn.dataset.j;const ra=a+.8+j*span/n;vn.style.strokeDashoffset=1-eO(P(x,ra,ra+.35));vn.style.opacity=.55*(1-hide)});
     pg.querySelectorAll('.pill').forEach(pl=>{const j=+pl.dataset.j;const ra=a+1.0+j*span/n;const p=P(x,ra,ra+.35);pl.style.opacity=eO(p)*(1-.92*hide);pl.style.transform=`scale(${(.6+.4*eB(p))*(pl.classList.contains('host')?1+.04*Math.sin(x*4):1)})`});
     dc.style.opacity=eO(P(x,cs-.2,cs+.4));dc.querySelector('h4').style.transform=`scale(${.7+.3*eB(P(x,cs,cs+.6))})`;dc.querySelector('.ln').style.transform=`scaleX(${eO(P(x,cs+.3,cs+1))})`;
     dc.querySelectorAll('.core').forEach(e=>{const i=+e.dataset.i,ta=cs+.8+i*.4,p=P(x,ta,ta+.5);e.style.opacity=eO(p);e.style.transform=`translateY(${(1-eO(p))*60}px) scale(${.8+.2*eB(p)})`});
     dc.querySelectorAll('.om').forEach(e=>{const i=+e.dataset.i,ta=cs+2.2+i*.4,p=P(x,ta,ta+.4);e.style.opacity=eO(p);e.style.transform=`translateX(${(1-eO(p))*(i%2?-60:60)}px)`;
       e.style.borderColor=`rgba(246,220,142,${.5+.5*Math.max(0,1-Math.abs(x-ta-.4)/.6)})`})});
   }
};
})();
