// Cinematic variant: film-style title cards, one school at a time
(function(){
const S=window.HOSTSCHOOLS;const AR='٠١٢٣٤٥٦٧٨٩';const toAr=n=>String(n).replace(/[0-9]/g,d=>AR[d]);
const st=document.getElementById('stage');const w=document.createElement('div');w.style.cssText='position:absolute;inset:0;z-index:9999;pointer-events:none;opacity:0';
const gold='background:linear-gradient(100deg,#b8862f,#f6dc8e 30%,#fff6d2 40%,#e9c46a 55%,#b8862f);-webkit-background-clip:text;background-clip:text;color:transparent';
w.innerHTML=`<div style="position:absolute;inset:0;background:radial-gradient(90% 60% at 50% 50%,rgba(0,0,0,.25),rgba(0,0,0,.65))"></div>
<div id="hcH" style="position:absolute;left:0;right:0;top:560px;text-align:center;font-family:Cairo;font-size:40px;font-weight:800;color:#f6dc8e;letter-spacing:14px;text-shadow:0 4px 20px #000">المدارس المستضيفة</div>
${S.map((s,i)=>`<div class="hc" style="position:absolute;left:40px;right:40px;top:700px;text-align:center;opacity:0">
 <div style="font-family:Cairo;font-size:30px;font-weight:800;color:#fff;letter-spacing:6px;opacity:.85">المدرسة المستضيفة | ${toAr(String(i+1).padStart(2,'0'))}</div>
 <div style="width:420px;height:2px;margin:26px auto;background:linear-gradient(90deg,transparent,#e9c46a,transparent)"></div>
 <div style="font-family:Amiri,serif;font-weight:700;font-size:${s[0].length>34?72:88}px;line-height:1.3;${gold};filter:drop-shadow(0 6px 20px rgba(0,0,0,.9))">${s[0].replace('مدرسة ','')}</div>
 <div style="font-family:Cairo;font-size:34px;font-weight:800;color:#fff;margin-top:14px;text-shadow:0 4px 16px #000">${s[1]} | محافظة الداخلية</div>
 <div style="width:420px;height:2px;margin:26px auto;background:linear-gradient(90deg,transparent,#e9c46a,transparent)"></div></div>`).join('')}`;
st.appendChild(w);
const cl=(v,a=0,b=1)=>Math.max(a,Math.min(b,v)),P=(t,a,b)=>cl((t-a)/(b-a)),eO=x=>1-Math.pow(1-x,3);
const per=1.75;window.HOSTD=1.2+S.length*per+.3;
window.hostSeek=function(x){if(x<0){w.style.opacity=0;return}const D=window.HOSTD;const v=Math.min(eO(P(x,0,.4)),1-P(x,D-.4,D));w.style.opacity=v;
 ['LB','LA','route'].forEach(id=>{const e=document.getElementById(id);if(e)e.style.opacity=(1-v)*(+e.style.opacity||0)});
 const h=document.getElementById('hcH');h.style.opacity=eO(P(x,.2,.8));h.style.letterSpacing=(30-16*eO(P(x,.2,1.2)))+'px';
 document.querySelectorAll('.hc').forEach((el,i)=>{const a=1.0+i*per,b=a+per;const iv=P(x,a,a+.5),ov=1-P(x,b-.35,b);const last=i===S.length-1;
   el.style.opacity=Math.min(eO(iv),last?1:ov);el.style.transform=`scale(${1.12-.12*eO(iv)+(x-a)*.012})`;el.style.filter=`blur(${(1-eO(iv))*8}px)`});
};
})();
