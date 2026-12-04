// shared text layer: every card's text lives in the clear top zone (y 110..ZONE_B)
(function(){
const W=window.WC,CARDS=W.cards,D=window.DAYSDATA,OPT=window.TXTOPT||{};
const ZB=OPT.zoneBottom||1130;
const AR='٠١٢٣٤٥٦٧٨٩',toAr=n=>String(n).replace(/[0-9]/g,d=>AR[d]);
const ORD=['الأولى','الثانية','الثالثة','الرابعة'];
const CR=['التوصيفُ الصحيحُ والدقيقُ<br>للمبادرة وعرضُها','الارتباطُ بالأهدافِ التربوية<br>وبناءُ الشخصية','الشراكةُ الفاعلة<br>وتكاملُ الأدوار','الابتكارُ والإبداع<br>والأثرُ المتحقق','الاستدامةُ<br>والتطويرُ المستمر'];
const PAT=[['الأستاذ','سيف بن مبارك الجلنداني','المدير العام للمديرية العامة للتعليم<br>بمحافظة شمال الباطنة'],['الدكتور','عبدالرحمن بن محمد العوضي','مدير دائرة المنشآت التعليمية والخدمات'],['الأستاذ','سيف بن حارب الغافري','المدير العام المساعد<br>للشؤون الإدارية والمالية'],['الدكتور','فاضل بن سلطان المزيني','مدير دائرة تطوير الأداء المدرسي']];
const DC=OPT.dayCol||['#ffd27a','#8fd0ff','#8ff0c4','#ffa3b8'];
const st=document.createElement('style');st.textContent=`
#tx{position:absolute;left:0;right:0;top:0;height:${ZB}px;pointer-events:none;font-family:Cairo;color:#fff}
.zc{position:absolute;left:70px;right:70px;top:110px;bottom:0;display:flex;flex-direction:column;align-items:center;justify-content:center;text-align:center;opacity:0}
.zc>*{text-shadow:0 2px 24px rgba(0,8,30,.9)}
.am{font-family:Amiri;font-weight:700}.ruq{font-family:'Aref Ruqaa';font-weight:700}
.g{color:#ffd27a}.sb{color:#bcd0ff}
.ln{width:300px;height:3px;margin:26px auto;background:linear-gradient(90deg,transparent,#ffd27a,transparent)}
.pill{display:inline-block;border:2px solid currentColor;border-radius:999px;padding:4px 34px;font-weight:800}
.grid{display:grid;grid-template-columns:1fr 1fr;gap:10px 36px;width:100%;margin-top:26px}
.grid div{font-size:33px;font-weight:700;line-height:1.35;color:#e8eeff;border-bottom:1px solid rgba(255,255,255,.12);padding:6px 0}
`;document.head.appendChild(st);
function H(c){const k=c.k,d=k!=null?D[k]:null,dc=k!=null?DC[k]:'#ffd27a';switch(c.kind){
case 'title':return `<div class="am s1" style="font-size:170px;line-height:1.1">مبادراتٌ</div><div class="am g s2" style="font-size:190px;line-height:1">تُروى</div><div class="s3 sb" style="font-size:46px;font-weight:700;margin-top:30px">${OPT.tag||''}</div>`;
case 'stat':return `<div class="am g s1" style="font-size:330px;line-height:1">${c.n}</div><div class="s2" style="font-size:84px;font-weight:800">${c.lab}</div>${c.sub?`<div class="am s3 sb" style="font-size:62px;margin-top:20px">${c.sub}</div>`:''}`;
case 'formT':return `<div class="s1 g" style="font-size:44px;font-weight:800">أداةُ القياس</div><div class="am s2" style="font-size:140px;line-height:1.2">استمارةُ التصنيف</div><div class="s3 sb" style="font-size:52px;font-weight:700;margin-top:20px">خمسةُ بنود… لكلِّ مبادرة</div>`;
case 'crit':return `<div class="s1 g" style="font-size:46px;font-weight:800">البند ${toAr(c.i+1)}</div><div class="am g s1" style="font-size:230px;line-height:1.05">${toAr(c.i+1)}</div><div class="am s2" style="font-size:78px;line-height:1.45">${CR[c.i]}</div>`;
case 'scale':return `<div class="am s1" style="font-size:96px">لكلِّ بند</div><div class="s2" style="display:flex;gap:26px;margin:40px 0;direction:ltr">${[1,2,3,4,5].map(i=>`<div style="width:${70+i*8}px;height:${70+i*8}px;border-radius:50%;border:3px solid #ffd27a;display:flex;align-items:center;justify-content:center;font-size:44px;font-weight:900;color:#ffd27a;background:rgba(255,210,122,${i*.06})">${toAr(i)}</div>`).join('')}</div><div class="am s3" style="font-size:80px">درجةٌ من <span class="g">١</span> إلى <span class="g">٥</span></div>`;
case 'sum':return `<div class="am s1" style="font-size:96px">والمجموع</div><div class="am g s2" style="font-size:300px;line-height:1">٢٥</div><div class="am s3" style="font-size:90px">درجة</div>`;
case 'dayA':return `<div class="s1" style="font-size:44px;color:${dc}"><span class="pill">المحطةُ ${ORD[k]}</span></div><div class="am s2" style="font-size:220px;line-height:1.2">${d.day}</div>`;
case 'dayB':return `<div class="s1" style="font-size:44px;font-weight:800;color:${dc}">المدرسةُ المستضيفة</div><div class="am s2" style="font-size:${d.host.length>22?96:116}px;line-height:1.3">مدرسة ${d.host}</div><div class="s2 sb" style="font-size:50px;font-weight:700">ولاية ${d.w}</div><div class="ln s3"></div><div class="s3" style="font-size:60px;font-weight:800"><span class="am" style="font-size:120px;color:${dc}">${toAr(d.s.length)}</span> مدرسة مشاركة</div>`;
case 'pat':{const q=PAT[k];return `<div class="ruq g s1" style="font-size:150px;line-height:1.2">برعاية</div><div class="s2" style="font-size:52px;font-weight:700;color:#ffe9c4;margin-top:30px">الفاضل ${q[0]}</div><div class="am s2" style="font-size:${q[1].length>22?92:104}px;line-height:1.3">${q[1]}</div><div class="ln s3"></div><div class="s3 sb" style="font-size:46px;font-weight:700;line-height:1.55">${q[2]}</div>`}
case 'com':return `<div class="am s1" style="font-size:110px">لجنةُ التصنيف</div><div class="s1" style="font-size:44px;font-weight:800;color:${dc}">يوم ${d.day}</div><div class="ln s1"></div>${d.m.map((m,i)=>`<div class="s2 mm" data-i="${i}" style="font-size:50px;font-weight:700;line-height:1.75">${m}</div>`).join('')}`;
case 'sch':return `<div class="am s1" style="font-size:96px;line-height:1.2">المدارسُ المشاركة</div><div class="s1" style="font-size:42px;font-weight:800;color:${dc}">${d.day} | ${toAr(d.s.length)} مدرسة</div><div class="grid">${d.s.map((s,j)=>`<div class="sn" data-j="${j}" style="${d.host.startsWith(s[1])?`color:${dc};font-weight:900`:''};${s[1].length>22?'font-size:27px':''}">${s[1]}</div>`).join('')}</div>`;
case 'out1':return `<div class="am s1" style="font-size:130px">أربعةُ أيام…</div><div class="am g s2" style="font-size:110px">وحكاياتٌ لا تنتهي</div>`;
case 'out2':return `<div class="am s1" style="font-size:140px;line-height:1.1">مبادراتٌ <span class="g">تُروى</span></div><div class="am s2 sb" style="font-size:60px;margin-top:20px">لأنَّ الأثرَ الجميلَ يستحقُّ أن يُروى</div><div class="ln s3"></div><div class="s3" style="font-size:36px;font-weight:800">قسم إشراف الإدارة المدرسية والشراكة المجتمعية</div><div class="s3 sb" style="font-size:30px;font-weight:700">إشراف: أ. شيخة بنت سالم بن حمدان العلوي</div><div class="s4" style="margin-top:34px;font-size:30px;font-weight:700;color:#ffe9c4">تصميم</div><div class="am s4 g" style="font-size:62px">الأستاذة أحلام بنت علي الحمداني</div><div class="s4" style="font-size:30px;font-weight:700">مديرة مدرسة أم مالك الأنصارية للبنات</div>`;
}return ''}
const tx=document.createElement('div');tx.id='tx';document.body.appendChild(tx);
CARDS.forEach((c,i)=>{const e=document.createElement('div');e.className='zc';e.innerHTML=H(c);tx.appendChild(e);c.el=e;c.parts=[...e.querySelectorAll('.s1,.s2,.s3,.s4')]});
const cl=(v,a=0,b=1)=>Math.max(a,Math.min(b,v)),P=(t,a,b)=>cl((t-a)/(b-a)),eO=x=>1-Math.pow(1-x,3);
window.seekText=function(t){CARDS.forEach(c=>{const a=c.t0,b=c.t0+c.dur;if(t<a-.05||t>b+.05){c.el.style.opacity=0;c.el.style.display='none';return}c.el.style.display='flex';
 const out=P(t,b-.45,b);c.el.style.opacity=1-out;c.el.style.filter=out>0?`blur(${out*10}px)`:'none';const lt=t-a;
 c.parts.forEach(p=>{const d=p.classList.contains('s1')?.1:p.classList.contains('s2')?.45:p.classList.contains('s3')?.85:1.4;let dd=d;if(p.classList.contains('mm'))dd=.6+(+p.dataset.i)*.25;const q=eO(P(lt,dd,dd+.7));p.style.opacity=q;p.style.transform=`translateY(${(1-q)*30}px)`;p.style.filter=q<1?`blur(${(1-q)*8}px)`:'none'});
 c.el.querySelectorAll('.sn').forEach(p=>{const j=+p.dataset.j,q=eO(P(lt,.5+j*.06,.9+j*.06));p.style.opacity=q;p.style.transform=`translateY(${(1-q)*20}px)`})})};
})();
