// Navigation-app variant: numbered pins drop on Dakhiliyah + "stops" bottom sheet
(function(){
const S=window.HOSTSCHOOLS;const AR='٠١٢٣٤٥٦٧٨٩';const toAr=n=>String(n).replace(/[0-9]/g,d=>AR[d]);
const PINS=[[428,849],[637,925],[485,1038],[675,1114],[560,1180]].slice(0,S.length);
const st=document.getElementById('stage');const w=document.createElement('div');w.style.cssText='position:absolute;inset:0;z-index:9999;pointer-events:none;opacity:0;font-family:Cairo';
w.innerHTML=PINS.map((p,i)=>`<div class="hp" style="position:absolute;left:${p[0]}px;top:${p[1]}px;transform:translate(-50%,-100%)">
  <div class="hr" style="position:absolute;left:50%;top:100%;width:40px;height:40px;border-radius:50%;border:4px solid #4da3ff;transform:translate(-50%,-50%)"></div>
  <svg width="86" height="108" viewBox="0 0 24 30"><path d="M12 1 C6 1 2 5 2 11 C2 18 12 29 12 29 C12 29 22 18 22 11 C22 5 18 1 12 1Z" fill="#4da3ff" stroke="#fff" stroke-width="1.6"/><text x="12" y="15" text-anchor="middle" font-family="Cairo" font-weight="900" font-size="11" fill="#fff">${toAr(i+1)}</text></svg></div>`).join('')+
`<div id="hnBan" style="position:absolute;left:40px;right:40px;top:100px;height:150px;border-radius:40px;background:linear-gradient(160deg,#1d6fe0,#0f4bb0);display:flex;align-items:center;gap:26px;padding:0 36px;box-shadow:0 20px 60px rgba(0,0,0,.45)">
  <svg width="80" height="80" viewBox="0 0 24 24"><path d="M3 21 H21 M5 21 V10 H19 V21 M3 10 L12 3 L21 10" fill="none" stroke="#fff" stroke-width="2" stroke-linejoin="round"/></svg>
  <div><div style="font-size:30px;font-weight:700;color:#cfe3ff">محطات الوصول</div><div style="font-size:52px;font-weight:900;color:#fff;line-height:1.1">${toAr(S.length)} مدارس مستضيفة</div></div></div>
<div id="hnSheet" style="position:absolute;left:0;right:0;top:1200px;height:800px;border-radius:56px 56px 0 0;background:rgba(14,24,44,.96);border-top:1.5px solid rgba(255,255,255,.14);padding:24px 44px">
  <div style="width:90px;height:10px;border-radius:5px;background:rgba(255,255,255,.25);margin:0 auto 18px"></div>
  ${S.map((s,i)=>`<div class="hs" style="display:flex;align-items:center;gap:22px;height:${S.length>3?110:140}px;border-bottom:1px solid rgba(255,255,255,.07)">
   <div style="width:64px;height:64px;flex:none;border-radius:50%;background:#4da3ff;color:#fff;display:flex;align-items:center;justify-content:center;font-size:32px;font-weight:900">${toAr(i+1)}</div>
   <div style="flex:1;min-width:0"><div style="font-size:${s[0].length>34?33:40}px;font-weight:900;color:#eaf2ff;white-space:nowrap">${s[0]}</div><div style="font-size:26px;color:#8fa9cf;font-weight:700">${s[1]} | محافظة الداخلية</div></div>
   <div style="padding:8px 18px;border-radius:20px;background:rgba(59,227,138,.15);color:#a8f5c8;font-size:24px;font-weight:800">مستضيفة</div></div>`).join('')}
</div>`;
st.appendChild(w);
const cl=(v,a=0,b=1)=>Math.max(a,Math.min(b,v)),P=(t,a,b)=>cl((t-a)/(b-a)),eO=x=>1-Math.pow(1-x,3),eB=x=>{const c=1.7;return 1+(c+1)*Math.pow(x-1,3)+c*Math.pow(x-1,2)};
window.HOSTD=1.6+S.length*1.15;
window.hostSeek=function(x){if(x<0){w.style.opacity=0;return}const D=window.HOSTD;
 const v=Math.min(eO(P(x,0,.4)),1-P(x,D-.4,D));w.style.opacity=v;
 const arr=document.getElementById('arr');if(arr)arr.style.opacity=(1-v)*(+arr.style.opacity||1);
 const b=document.getElementById('hnBan');const bp=eO(P(x,.1,.6));b.style.transform=`translateY(${(1-bp)*-200}px)`;
 const sh=document.getElementById('hnSheet');sh.style.transform=`translateY(${(1-eO(P(x,.2,.8)))*700}px)`;
 document.querySelectorAll('.hp').forEach((el,i)=>{const a=.7+i*1.0,p=P(x,a,a+.55);el.style.opacity=cl(p*4);el.style.transform=`translate(-50%,-100%) translateY(${(1-eB(p))*-260}px)`;
   const r=el.querySelector('.hr');const k=((x-a-.5)%1.2)/1.2;r.style.opacity=x>a+.5?(1-k):0;r.style.width=r.style.height=(40+k*90)+'px'});
 document.querySelectorAll('.hs').forEach((el,i)=>{const a=.75+i*1.0,p=eO(P(x,a,a+.45));el.style.opacity=p;el.style.transform=`translateX(${(1-p)*-80}px)`});
};
})();
