// Cartoon-journey variant: Omani blue road signs pop up from the ground
(function(){
const S=window.HOSTSCHOOLS;const AR='٠١٢٣٤٥٦٧٨٩';const toAr=n=>String(n).replace(/[0-9]/g,d=>AR[d]);
const n=S.length,gap=n>3?150:178,top0=1700-n*gap;
const st=document.getElementById('stage');const w=document.createElement('div');w.style.cssText='position:absolute;inset:0;z-index:9999;pointer-events:none;opacity:0;font-family:Cairo';
w.innerHTML=`<div id="hjH" style="position:absolute;left:150px;right:150px;top:${top0-150}px;height:110px;border-radius:18px;background:#7a4a24;border:6px solid #f3e2c2;display:flex;align-items:center;justify-content:center;gap:16px;box-shadow:0 12px 30px rgba(0,0,0,.35)">
 <svg width="56" height="56" viewBox="0 0 24 24"><path d="M3 21 H21 M5 21 V10 H19 V21 M3 10 L12 3 L21 10 M10 21 V15 H14 V21" fill="none" stroke="#f3e2c2" stroke-width="2" stroke-linejoin="round"/></svg>
 <div style="font-size:48px;font-weight:900;color:#f3e2c2">المدارس المستضيفة</div></div>`+
S.map((s,i)=>`<div class="sg" style="position:absolute;left:70px;right:70px;top:${top0+i*gap}px;height:${gap-24}px">
 <div style="position:absolute;left:18%;top:60%;width:16px;height:300px;background:#9aa3ad"></div><div style="position:absolute;right:18%;top:60%;width:16px;height:300px;background:#9aa3ad"></div>
 <div style="position:absolute;inset:0;border-radius:16px;background:#1556a8;border:6px solid #fff;box-shadow:0 12px 30px rgba(0,0,0,.35);display:flex;align-items:center;gap:20px;padding:0 24px">
  <div style="width:70px;height:70px;flex:none;border-radius:50%;background:#fff;color:#1556a8;display:flex;align-items:center;justify-content:center;font-size:36px;font-weight:900">${toAr(i+1)}</div>
  <div style="flex:1;min-width:0"><div style="font-size:${s[0].length>34?32:40}px;font-weight:900;color:#fff;white-space:nowrap;line-height:1.2">${s[0]}</div><div style="font-size:26px;font-weight:800;color:#cfe3ff">${s[1]}</div></div>
  <svg width="64" height="64" viewBox="0 0 24 24" style="flex:none"><path d="M20 12 H5 M10 6 L4 12 L10 18" fill="none" stroke="#fff" stroke-width="2.6" stroke-linecap="round" stroke-linejoin="round"/></svg></div></div>`).join('');
st.appendChild(w);
const cl=(v,a=0,b=1)=>Math.max(a,Math.min(b,v)),P=(t,a,b)=>cl((t-a)/(b-a)),eB=x=>{const c=1.9;return 1+(c+1)*Math.pow(x-1,3)+c*Math.pow(x-1,2)},eO=x=>1-Math.pow(1-x,3);
window.HOSTD=1.8+n*1.15;
window.hostSeek=function(x){if(x<0){w.style.opacity=0;return}const D=window.HOSTD;const v=Math.min(eO(P(x,0,.3)),1-P(x,D-.4,D));w.style.opacity=v;
 const ft=document.getElementById('foot');if(ft)ft.style.opacity=1-v;
 const h=document.getElementById('hjH');const hp=P(x,.15,.7);h.style.transform=`scale(${eB(hp)}) rotate(${(1-eO(hp))*-8}deg)`;h.style.opacity=cl(hp*3);
 document.querySelectorAll('.sg').forEach((el,i)=>{const a=.7+i*1.0,p=P(x,a,a+.6);el.style.opacity=cl(p*4);el.style.transform=`translateY(${(1-eB(p))*500}px) rotate(${Math.sin(x*3+i)*(1-eO(P(x,a+.6,a+1.4)))*3}deg)`});
};
})();
