const W=1920,H=1080,T=true,F=92,DUR=102.26;const cv=document.getElementById('cv'),C0=cv.getContext('2d');let c=C0;
let q=41;const R=()=>(q=(q*16807)%2147483647)/2147483647;
const sh=(b,y,a=.38)=>{c.shadowColor=`rgba(60,8,40,${a})`;c.shadowBlur=b;c.shadowOffsetY=y},ns=()=>{c.shadowColor='transparent'};
const gold=(x0,y0,x1,y1)=>{const g=c.createLinearGradient(x0,y0,x1,y1);['#fff2c0','#dfa63c','#fff0b8','#bb7d1e','#f6d684'].forEach((k,i)=>g.addColorStop(i/4,k));return g};
const sheet=(m,col0,col1,ph,amp)=>{if(!T){m*=.74;amp*=.7}const P=new Path2D;P.rect(-60,-60,W+120,H+120);const pts=[],x0=m,x1=W-m,y0=m*.86,y1=H-F-m*.42,cx=W/2,cy=(y0+y1)/2;
 for(let i=0;i<220;i++){const a=i/220*Math.PI*2,e=7,co=Math.cos(a),si=Math.sin(a),rr=Math.pow(Math.pow(Math.abs(co),e)+Math.pow(Math.abs(si),e),-1/e),w=amp*Math.sin(a*9+ph)+amp*.6*Math.sin(a*5-ph*2);pts.push([cx+co*rr*((x1-x0)/2-w),cy+si*rr*((y1-y0)/2-w)])}
 const Q=new Path2D;pts.forEach((p,i)=>i?Q.lineTo(...p):Q.moveTo(...p));Q.closePath();P.addPath(Q);const g=c.createLinearGradient(0,0,W,H);g.addColorStop(0,col0);g.addColorStop(1,col1);c.save();sh(16,9,.42);c.fillStyle=g;c.fill(P,'evenodd');c.restore();c.strokeStyle=gold(0,0,W,H);c.lineWidth=2.4;c.stroke(Q)};
// one paper petal
const petal=(L,w,cin,cout,not=.0)=>{const P=new Path2D;P.moveTo(0,0);P.bezierCurveTo(w*.55,-L*.18,w*1.05,-L*.78,w*.32,-L*.98);P.quadraticCurveTo(0,-L*(1.02-not),-w*.32,-L*.98);P.bezierCurveTo(-w*1.05,-L*.78,-w*.55,-L*.18,0,0);const g=c.createRadialGradient(0,0,L*.08,0,-L*.1,L*1.02);g.addColorStop(0,cin);g.addColorStop(.75,cout);g.addColorStop(1,'#fff');c.fillStyle=g;c.fill(P);ns();c.strokeStyle='rgba(255,255,255,.55)';c.lineWidth=1.1;c.stroke(P);c.strokeStyle='rgba(70,0,40,.13)';c.lineWidth=1.4;c.beginPath();c.moveTo(0,-L*.2);c.quadraticCurveTo(w*.05,-L*.5,0,-L*.82);c.stroke()};
const LY=[[1,9,.36],[.78,8,.34],[.55,7,.27],[.35,6,.19]];
const layer=(r,ci,co,l)=>{if(l<4){const [k,n,w]=LY[l];for(let i=0;i<n;i++){c.save();c.rotate(i/n*Math.PI*2+l*.37+(R()-.5)*.1);sh(7,4,.34);petal(r*k*(.95+R()*.1),r*w,ci,co,.05);c.restore()}}
 else for(let i=0;i<26;i++){const a=i*2.4,d=r*.022*Math.sqrt(i)*1.25;c.save();sh(2,1,.4);c.fillStyle=i%3?'#f3c55e':'#fff0b0';c.beginPath();c.arc(Math.cos(a)*d,Math.sin(a)*d,r*.026,0,7);c.fill();c.restore()}};
const leaf=(x,y,L,rot,a,b)=>{c.save();c.translate(x,y);c.rotate(rot);const w=L*.27;for(const d of [1,-1]){const P=new Path2D;P.moveTo(0,0);P.bezierCurveTo(d*w*1.1,-L*.25,d*w,-L*.72,0,-L);P.closePath();c.save();sh(8,5,.32);const g=c.createLinearGradient(0,0,d*w,0);g.addColorStop(0,d>0?b:a);g.addColorStop(1,d>0?a:b);c.fillStyle=g;c.fill(P);c.restore()}c.strokeStyle='#f1cf7f';c.lineWidth=1.6;c.beginPath();c.moveTo(0,0);c.lineTo(0,-L*.95);c.stroke();c.restore()};
const sprig=(x,y,L,rot)=>{c.save();c.translate(x,y);if(rot<0)c.scale(-1,1);c.rotate(Math.abs(rot));c.strokeStyle=gold(-20,-L,20,0);c.lineWidth=3;c.lineCap='round';c.beginPath();c.moveTo(0,0);c.quadraticCurveTo(L*.12,-L*.5,0,-L);c.stroke();for(let i=1;i<8;i++){const t=i/8,yy=-L*t,xx=2*t*(1-t)*L*.12;for(const d of [1,-1]){c.save();c.translate(xx,yy);c.rotate(d*.8);sh(3,2,.25);c.fillStyle=gold(-6,-30,6,0);c.beginPath();c.ellipse(0,-L*.075,L*.024,L*.075,0,0,7);c.fill();c.restore()}}c.restore()};
const fly=(x,y,s,rot,a,b,fl=1)=>{c.save();c.translate(x,y);c.rotate(rot);c.scale(s,s);for(const d of [1,-1]){c.save();c.scale(d*(d>0?1:.8)*fl,1);sh(8,8,.3);let g=c.createLinearGradient(0,0,70,-50);g.addColorStop(0,a);g.addColorStop(1,b);c.fillStyle=g;c.beginPath();c.moveTo(2,0);c.bezierCurveTo(16,-62,78,-76,76,-38);c.bezierCurveTo(74,-10,30,2,2,2);c.moveTo(2,2);c.bezierCurveTo(34,2,62,14,50,40);c.bezierCurveTo(38,62,10,34,2,6);c.fill();ns();c.strokeStyle='#f3cf7a';c.lineWidth=2;c.stroke();c.fillStyle='#fff3c8';for(const p of [[60,-44,4.5],[46,-46,3],[38,30,3.5]]){c.beginPath();c.arc(...p,0,7);c.fill()}c.restore()}c.strokeStyle='#7a4a10';c.lineWidth=4;c.lineCap='round';c.beginPath();c.moveTo(0,-14);c.lineTo(0,24);c.stroke();c.lineWidth=1.6;c.beginPath();c.moveTo(0,-14);c.quadraticCurveTo(6,-32,16,-36);c.moveTo(0,-14);c.quadraticCurveTo(-5,-32,-12,-36);c.stroke();c.restore()};
const A=['#0a6763','#2aa79f'],B=['#0c5a57','#17857f'],C=['#5aa58a','#9bd0b4'];const PK=['#d6437f','#f9a9c4'],MG=['#7a1050','#d6437f'],PC=['#ee7a5e','#ffcdb4'],LV=['#7b4fb0','#cdb2ee'],CR=['#f3b57a','#fff1dc'];
const cap=(x,y,s,r)=>{c.save();c.translate(x,y);c.rotate(r);c.scale(s,s);c.save();sh(14,10,.4);let g=c.createLinearGradient(-62,0,62,0);g.addColorStop(0,'#3d0729');g.addColorStop(.5,'#7a1050');g.addColorStop(1,'#3d0729');c.fillStyle=g;c.beginPath();c.moveTo(-66,0);c.lineTo(-64,52);c.quadraticCurveTo(0,88,64,52);c.lineTo(66,0);c.fill();c.restore();c.strokeStyle=gold(-64,0,64,0);c.lineWidth=6;c.beginPath();c.moveTo(-64,47);c.quadraticCurveTo(0,83,64,47);c.stroke();
 c.save();sh(12,9,.45);c.fillStyle='#3d0729';c.beginPath();c.moveTo(-140,-8);c.lineTo(0,46);c.lineTo(140,-8);c.lineTo(140,2);c.lineTo(0,57);c.lineTo(-140,2);c.fill();c.restore();g=c.createLinearGradient(-140,-60,140,46);g.addColorStop(0,'#b8246f');g.addColorStop(.5,'#8a1559');g.addColorStop(1,'#5a0c3c');c.fillStyle=g;c.beginPath();c.moveTo(0,-62);c.lineTo(140,-8);c.lineTo(0,46);c.lineTo(-140,-8);c.closePath();c.fill();c.strokeStyle=gold(-140,-60,140,46);c.lineWidth=3;c.stroke();c.save();sh(4,4,.45);c.strokeStyle=gold(-110,-10,0,60);c.lineWidth=5;c.beginPath();c.moveTo(0,-9);c.quadraticCurveTo(-70,-6,-104,12);c.lineTo(-106,62);c.stroke();c.fillStyle=gold(-120,60,-92,116);c.beginPath();c.moveTo(-113,60);c.lineTo(-99,60);c.lineTo(-90,116);c.lineTo(-122,116);c.fill();c.beginPath();c.ellipse(0,-9,12,7,0,0,7);c.fill();c.restore();c.restore()};

const cl=x=>x<0?0:x>1?1:x,eo=x=>1-Math.pow(1-cl(x),3),io=x=>{x=cl(x);return x*x*(3-2*x)},bk=x=>{x=cl(x)-1;return 1+2.3*x*x*x+1.3*x*x};
const spr=(w,h,ox,oy,f,k=1.4)=>{const o=document.createElement('canvas');o.width=w*k;o.height=h*k;const p=c;c=o.getContext('2d');c.scale(k,k);c.translate(ox,oy);f();c=p;return{o,w,h,ox,oy}};
const put=(s,x,y,sx=1,sy=sx,r=0,a=1)=>{if(a<=0||!sx)return;c.save();c.globalAlpha*=a;c.translate(x,y);c.rotate(r);c.scale(sx,sy);c.drawImage(s.o,-s.ox,-s.oy,s.w,s.h);c.restore()};
const load=u=>new Promise((y,n)=>{const i=new Image;i.onload=()=>y(i);i.onerror=n;i.src=u});
let SH=[],BG,FLW=[],GRN=[],CAP,SPL,SPS,LM,LOV,PT=[],CF=[],BASE;
window.init=async()=>{cv.width=W;cv.height=H;for(const [f,t] of [['700 40px AR','ا'],['700 40px AL','a'],['40px TH','ا']])await document.fonts.load(f,t);
 [LM,LOV]=await Promise.all([load('cert/lg-m.png'),load('cert/lg-v.png')]);
 BG=spr(W,H,0,0,()=>{const g=c.createRadialGradient(960,H*.45,80,960,H*.45,960);g.addColorStop(0,'#fffefb');g.addColorStop(1,'#fdf1e4');c.fillStyle=g;c.fillRect(0,0,W,H)},1);
 SH=[[80,'#fbd3c4','#f9c0cf',.4,10],[58,'#f49fb0','#ec7fa6',1.7,10],[36,'#d6437f','#b8246f',3.1,9],[15,'#7a1050','#5a0c3c',4.6,7]].map(a=>spr(W+120,H+120,60,60,()=>sheet(...a),1));
 const PK=['#d6437f','#f9a9c4'],MG=['#7a1050','#d6437f'],PC=['#ee7a5e','#ffcdb4'],LVc=['#7b4fb0','#cdb2ee'],CR=['#f3b57a','#fff1dc'],A=['#0a6763','#2aa79f'],B=['#0c5a57','#17857f'],G3=['#5aa58a','#9bd0b4'];
 const fl=(r,ci,co)=>[0,1,2,3,4].map(l=>spr(r*2.5,r*2.5,r*1.25,r*1.25,()=>layer(r,ci,co,l),1.25));
 const s=1.42;for(const d of [1,-1]){const x=d>0?70:W-70,y=H-F-62;
  [[-.1,250,A],[.45,250,B],[.95,230,A],[1.4,200,G3],[-.5,200,G3]].forEach(([r,L,p],i)=>{L*=s;GRN.push({s:spr(L*.8,L*1.15,L*.4,L*1.07,()=>leaf(0,0,L,0,...p)),x,y,r:d*r,t:.9+i*.16,f:1,ph:i*1.3+d})});
  [[20,60,250,.25],[60,20,205,.95]].forEach(([a,b,L,r],i)=>{L*=s;GRN.push({s:spr(L*.7,L*1.2,L*.35,L*1.1,()=>sprig(0,0,L,0)),x:x+d*a*s,y:y-b*s,r:d*r,t:1.7+i*.3,f:d,ph:i*2+d*.5,g:1})});
  [[20,-150,84,d>0?LVc:PC,.4,2],[150,-20,88,d>0?PC:LVc,.7,2.3],[40,-20,140,d>0?PK:MG,.2,1.5],[128,-112,50,CR,.1,2.7]].forEach(([a,b,r,k,ro,t],i)=>FLW.push({L:fl(r*s,...k),x:x+d*a*s,y:y+b*s,ro,t:t+(d<0?.25:0),ph:i*1.7+d,d}))}
 CAP=spr(320,240,160,90,()=>cap(0,0,1,0),1.2);SPL=spr(200,300,100,280,()=>sprig(0,0,260,0),1.2);SPS=spr(170,230,85,215,()=>sprig(0,0,200,0),1.2);
 for(let i=0;i<34;i++)PT.push({x:R()*W,v:42+R()*40,z:.5+R()*.7,p:R()*9,o:R()*1400,k:[PK,PC,LVc,CR][i%4]});PT.forEach(p=>p.s=spr(60,60,30,45,()=>{sh(4,3,.25);petal(34,15,...p.k)},1.3));
 for(let i=0;i<150;i++)CF.push({a:R()*6.28,v:380+R()*620,p:R()*9,w:5+R()*7,k:['#f6d684','#dfa63c','#d6437f','#f9a9c4','#2aa79f','#cdb2ee'][i%6]});
 draw(0);return 1};
// ---- words
const TX=(s,x,y,z,col,f='AR,AL',a=1,o={})=>{if(a<=0)return;c.save();c.globalAlpha*=a;c.font=`${o.w||700} ${z}px ${f}`;c.direction=o.dir||'rtl';c.textAlign=o.al||'center';c.textBaseline='alphabetic';c.fillStyle=col;c.fillText(s,x,y);c.restore()};
const wipe=(p,x0,x1,y0,y1,f)=>{if(p<=0)return;if(p>=1)return f();c.save();c.beginPath();c.rect(x1-(x1-x0)*p,y0,(x1-x0)*p,y1-y0);c.clip();f();c.restore()};
const star=(x,y,r,a)=>{if(a<=0)return;c.save();c.globalAlpha*=a;c.translate(x,y);const g=c.createRadialGradient(0,0,0,0,0,r);g.addColorStop(0,'#fff7d0');g.addColorStop(.3,'#f6cf6e99');g.addColorStop(1,'#f6cf6e00');c.fillStyle=g;c.beginPath();c.arc(0,0,r,0,7);c.fill();c.fillStyle='#fffbe8';c.beginPath();for(let i=0;i<8;i++){const q=i%2?r*.12:r*.95,b=i*Math.PI/4;c.lineTo(Math.cos(b)*q,Math.sin(b)*q)}c.fill();c.restore()};
// sung lines: [in, out, first line, second line, second line in]  (film time = song time - .45)
const S=.45,EX=8.571,DK='#4a1a3c',GR='#0b7470';
const LY_=[[17.4,21.55,'سهرنا الليالي نناجي القمر','زرعنا الأماني فطاب الثمر',21.65,25.8],[26.0,0,'مشينا وفي القلب نورُ الكتاب','فصار البعيدُ قريبَ الأثر',30.3,34.4],
 [36.4,0,'أمُّ مالك… أنارت لنا المسالك','بعلمٍ وخُلقٍ سمونا',39.9,42.45],[42.6,0,'وفوقَ النجومِ هنالك','',99,45.4],
 [47.15,0,'أمُّ مالك… أنارت لنا المسالك','بعلمٍ وخُلقٍ سمونا',50.7,53.2],[53.35,0,'وفوقَ النجومِ هنالك','',99,56.5],
 [57.0,0,'سلامٌ لأمٍّ دعت في السَّحَر','وكلِّ معلمةٍ كالمطر',63.5,69.4],
 [71.85,0,'أمُّ مالك… أنارت لنا المسالك','بعلمٍ وخُلقٍ سمونا',75.2,77.5],[77.7,0,'وفوقَ النجومِ هنالك','',99,81],
 [83.6,0,'أمُّ مالك… أنارت لنا المسالك','بعلمٍ وخُلقٍ سمونا',87.1,89.4],[89.6,0,'وفوقَ النجومِ هنالك','',99,92.2]];
const GAP=[34.4,45.4,70,81.7,92.6];// the title takes the breath before each chorus
const flyer=(t,i)=>{const [x,y,s,r,a,b,t0,fx]=[[300,420,.85,-.35,'#d6437f','#ffc3d5',4.2,-1],[1622,400,.75,.4,'#12938c','#aee6dc',4.7,1],[1556,610,.6,.3,'#7b4fb0','#d9c4f3',5.2,1]][i];
 const p=io((t-t0)/2.6),u=t*.5+i*2.1,bx=x+Math.sin(u)*34+(1-p)*fx*520,by=y+Math.sin(u*1.7)*22-(1-p)*260+Math.sin(p*9)*26*(1-p),n=Math.abs(Math.sin(t*(p<1?9:3.2)+i));if(p>0)fly(bx,by,s,r+Math.sin(u*1.3)*.12,a,b,.42+.58*n)};
window.draw=t=>{c=C0;c.setTransform(1,0,0,1,0,0);c.globalAlpha=1;ns();c.drawImage(BG.o,0,0);
 // falling petals behind the words, thin in the middle
 {const a=io((t-3)/2)*.8;PT.forEach(p=>{const y=((t*p.v+p.o)%1240)-80,x=p.x+Math.sin(t*.7+p.p)*46,m=.25+.75*cl((Math.abs(x-960)-380)/240);if(y>50&&y<235&&(x<450||x>1590))return;put(p.s,x,y,p.z*(.55+.45*Math.cos(t*1.6+p.p)),p.z,t*.6+p.p,a*m)})}
 // paper window opens
 SH.forEach((s,i)=>{const p=eo((t-.05-i*.1)/1.5),k=1.006+(1-p)*.42+.004*Math.sin(t*.5+i*1.4);c.save();c.translate(960,494);c.scale(k,k);c.translate(-960,-494);c.drawImage(s.o,-60,-60);c.restore()});
 // corners
 const pulse=.5+.5*Math.cos((t-S)*Math.PI*2*112/120);
 GRN.forEach(g=>{const p=bk((t-g.t)/1.1);if(t>g.t)put(g.s,g.x,g.y,p*g.f,p,g.r+Math.sin(t*.9+g.ph)*.022)});
 FLW.forEach(f=>f.L.forEach((l,i)=>{const u=(t-f.t-(i<4?(3-i)*.13:.1))/1.25;if(u>0)put(l,f.x,f.y,bk(u)*(1+.012*Math.sin(t*1.1+f.ph)),undefined,f.ro+(1-eo(u))*(i%2?-1:1)*.8+Math.sin(t*.55+f.ph+i*.25)*.03)}));
 // bottom bar
 {const p=eo((t-.5)/.9);c.save();c.translate(0,(1-p)*110);c.fillStyle='#5a0c3c';c.fillRect(0,H-F,W,F+4);c.fillStyle='#e8bd62';c.fillRect(0,H-F,W,4);TX('مديرة المدرسة: أ. أحلام بنت علي الحمدانية',1430,H-34,40,'#fff3dc','AR,AL',1,{al:'right'});TX('|',856,H-36,40,'#f0c766');TX('@EduGovNBT2264',816,H-34,40,'#fff3dc','AL',1,{al:'right',dir:'ltr'});c.restore()}
 // logos
 {const a=io((t-1.4)/.8),h=112;c.save();c.globalAlpha=a;c.drawImage(LOV,190,88,LOV.width*h/LOV.height,h);const w=LM.width*h/LM.height;c.drawImage(LM,W-190-w,88,w,h);c.restore()}
 // cap: drops in, then a little toss before each chorus
 {const k=.5,u=(t-2.5)/.9;if(u>0){const g=bk((t-3)/.9);if(t>3)for(const d of [1,-1]){put(SPL,960+d*30,162,k*g*d,k*g,d*1.12+Math.sin(t+d)*.02);put(SPS,960+d*25,146,k*g*d,k*g,d*.72+Math.sin(t*1.1+d)*.02)}
  let y=116-(1-eo(u))*320,r=-.05+(1-eo(u))*1.4;for(const G of [...GAP,2.9+3.2]){const v=(t-G)/1.5;if(v>0&&v<1){y-=Math.sin(v*Math.PI)*46;r+=Math.sin(v*Math.PI*2)*.32}}put(CAP,960,y+Math.sin(t*1.3)*2,k,k,r)}}
 // title
 let gl=0,gx=-1;for(const G of [6.0,...GAP]){const v=(t-G)/1.7;if(v>0&&v<1){gl=Math.sin(v*Math.PI);gx=v}}
 {const p=io((t-3.5)/1.9);c.save();c.translate(960,330);const z=1+.035*gl;c.scale(z,z);c.translate(-960,-330);wipe(p,520,1400,170,470,()=>{TX('مبارك النجاح',960,378,200,'#7a1050','TH',1,{w:400});
   if(gx>=0){const o=1420-gx*1000,g=c.createLinearGradient(o-170,0,o+170,60);g.addColorStop(0,'#f0b84800');g.addColorStop(.5,'#ffe39a');g.addColorStop(1,'#f0b84800');TX('مبارك النجاح',960,378,200,g,'TH',.95,{w:400})}});
  if(p>0&&p<1){const x=1400-880*p;for(let i=0;i<7;i++)star(x+Math.sin(t*9+i*2)*26,210+i*34+Math.sin(t*7+i)*14,14+8*Math.sin(t*11+i*3),.9)}c.restore();
  if(gl>0)for(let i=0;i<12;i++)star(545+i*76+Math.sin(i*5)*20,195+((i*67)%230),12+16*Math.abs(Math.sin(t*4+i*1.9)),gl*Math.abs(Math.sin(t*3+i*2.3)))}
 // greeting
 {const p=io((t-5.6)/1.2);wipe(p,500,1420,440,560,()=>TX('بكلِّ فخرٍ نهنّئ طالباتنا بنتائج الفصل الدراسي الأول',960,518,52,'#b8246f'))}
 // approved words open and close the film; sung lines take their place in between
 const two=(l1,l2,a0,a1,b0,e,s1=60,c2=GR)=>{if(t<a0||t>e)return;const o=1-io((t-e+.4)/.4);for(const [s,y,t0,col] of [[l1,632,a0,DK],[l2,725,b0,c2]]){if(!s)continue;const u=eo((t-t0)/.55);if(t>t0)TX(s,960,(l2?y:678)+(1-u)*22,s1,l2?col:GR,'AR,AL',u*o)}};
 two('حصدتنّ ما زرعتنّ… فهنيئًا لكنّ لذّة الفرح','من جدَّ اليوم… أشرقَ غدًا',7.2,0,8.8,16.9);two('حصدتنّ ما زرعتنّ… فهنيئًا لكنّ لذّة الفرح','من جدَّ اليوم… أشرقَ غدًا',92.9,0,94.2,999);
 for(const [a,,l1,l2,b,e] of LY_)two(l1,l2,a-.12,0,b-.12,e);
 // proud of you + school
 {const u=bk((t-10.2)/.9),a=cl((t-10.2)/.4),G=t>95.6?.06*Math.sin(cl((t-95.6)/1.1)*Math.PI):0;c.save();c.translate(960,812);c.scale(.6+.4*u+G,.6+.4*u+G);TX('نفخر بكنّ',0,22,80,'#b8246f','AR,AL',a);c.restore();TX('مدرسة أم مالك الأنصارية للبنات (5-6)',960,906,42,DK,'AR,AL',io((t-10.9)/.7))}
 for(let i=0;i<3;i++)flyer(t,i);
 // gold confetti at the title and at the choruses
 for(const G of [4.9,36.4,47.15,71.85,83.6,95.6]){const v=t-G;if(v>0&&v<4.2)CF.forEach((p,i)=>{const s=i%2?1:-1,d=1-Math.exp(-v*1.9),x=960+s*930-s*Math.abs(Math.cos(p.a))*p.v*1.0*d,y=660-Math.abs(Math.sin(p.a))*p.v*.95*d+95*v*v*.55,m=cl((Math.abs(x-960)-430)/120)*.8+.2;c.save();c.globalAlpha=cl((4.2-v)/1.2)*m;c.translate(x+Math.sin(t*3+p.p)*12,y);c.rotate(t*3+p.p);c.scale(1,Math.cos(t*6+p.p));c.fillStyle=p.k;c.fillRect(-p.w/2,-p.w*.8,p.w,p.w*1.6);c.restore()})}
};
