// Mission-HUD variant: target lock reticles on the map + typed terminal list
(function(){
const S=window.HOSTSCHOOLS;
const T=[[554,1146],[690,1080],[505,1262],[650,1210],[600,1320]].slice(0,S.length);
const st=document.getElementById('stage');const w=document.createElement('div');w.style.cssText='position:absolute;inset:0;z-index:9999;pointer-events:none;opacity:0;font-family:Cairo';
w.innerHTML=T.map((p,i)=>`<div class="tg" style="position:absolute;left:${p[0]}px;top:${p[1]}px;width:0;height:0">
 <svg class="ret" width="150" height="150" viewBox="-75 -75 150 150" style="position:absolute;left:-75px;top:-75px;overflow:visible">
  <circle r="34" fill="none" stroke="#ffb040" stroke-width="3" stroke-dasharray="8 6"/><circle r="6" fill="#ffb040"/>
  <path d="M-60 -36 V-60 H-36 M36 -60 H60 V-36 M60 36 V60 H36 M-36 60 H-60 V36" fill="none" stroke="#3cf0dc" stroke-width="5"/></svg>
 <div class="tl" style="position:absolute;left:70px;top:-60px;font-family:'JetBrains Mono',monospace;font-size:22px;color:#ffb040;font-weight:700;white-space:nowrap;direction:ltr">TARGET 0${i+1} · LOCKED</div></div>`).join('')+
`<div id="hhP" style="position:absolute;left:40px;right:40px;top:1440px;height:${120+S.length*86}px;border:1.5px solid rgba(255,176,64,.6);background:rgba(20,14,4,.88);border-radius:10px;padding:22px 30px">
 <div style="position:absolute;top:-22px;right:24px;padding:2px 14px;background:#02090f;font-size:26px;font-weight:800;color:#ffb040">المواقع المستضيفة | محافظة الداخلية</div>
 ${S.map((s,i)=>`<div class="hl" style="display:flex;align-items:center;gap:16px;height:86px;border-bottom:1px solid rgba(255,176,64,.15)">
  <div style="font-family:'JetBrains Mono',monospace;font-size:26px;color:#ffb040;font-weight:700;direction:ltr">[0${i+1}]</div>
  <div style="flex:1;min-width:0"><div class="hn" data-s="${s[0]}" style="font-size:${s[0].length>34?31:36}px;font-weight:900;color:#dff7ff;white-space:nowrap"></div></div>
  <div class="hg" style="font-size:24px;font-weight:800;color:#3cf0dc;white-space:nowrap">${s[1]}</div></div>`).join('')}
</div>`;
st.appendChild(w);
const cl=(v,a=0,b=1)=>Math.max(a,Math.min(b,v)),P=(t,a,b)=>cl((t-a)/(b-a)),eO=x=>1-Math.pow(1-x,3);
window.HOSTD=1.6+S.length*1.2;
window.hostSeek=function(x){if(x<0){w.style.opacity=0;return}const D=window.HOSTD;const v=Math.min(eO(P(x,0,.35)),1-P(x,D-.4,D));w.style.opacity=v;
 const s1b=document.getElementById('s1b');if(s1b)s1b.style.opacity=(1-v);
 document.querySelectorAll('.tg').forEach((el,i)=>{const a=.4+i*1.1,p=P(x,a,a+.6);const ret=el.querySelector('.ret');
   ret.style.opacity=cl(p*3);ret.style.transform=`scale(${2.4-1.4*eO(p)}) rotate(${(1-eO(p))*90+x*20}deg)`;
   el.querySelector('.tl').style.opacity=p>=1?(Math.floor(x*6)%2||x>a+1?1:.3):0});
 const pp=eO(P(x,.2,.7));const pn=document.getElementById('hhP');pn.style.opacity=pp;pn.style.transform=`scaleY(${.1+.9*pp})`;
 document.querySelectorAll('.hl').forEach((el,i)=>{const a=.6+i*1.1;const n=el.querySelector('.hn');const s=n.dataset.s;const k=Math.floor(cl((x-a)*40,0,s.length));n.textContent=s.slice(0,k)+(k<s.length&&x>a?'▌':'');
   el.querySelector('.hg').style.opacity=x>a+s.length/40?1:0;el.style.opacity=x>a?1:0});
};
})();
