// three honour posters (4:5 and 9:16) from the two film themes
const G5={p0:'#b583e2',p1:'#8d52c6',p2:'#6a35a0',tt:[[0,'#b83a86'],[1,'#5a1236']],a:'#6a35a0',g:'#a8650a'},G6={p0:'#2fae80',p1:'#0f7d58',p2:'#07543a',tt:[[0,'#17936a'],[.6,'#064a34'],[1,'#6a5208']],a:'#0f6e4e',g:'#a8650a'},G7={p0:'#e0a63a',p1:'#b97a1c',p2:'#8a5510',tt:[[0,'#8a4a12'],[1,'#4a1c30']],a:'#6a35a0',g:'#a8650a'};
const PI2=Math.PI*2,KS=2;let BG={},LM,LV;const im1=async u=>{const i=new Image();i.src=u;await i.decode();return i};
const cover=(I,x,y,w,h,fy=.5,z=1)=>{const k=Math.max(w/I.width,h/I.height)*z,W1=I.width*k,H1=I.height*k;c.imageSmoothingQuality='high';c.drawImage(I,x+(w-W1)/2,y+(h-H1)*fy,W1,H1)};
const BC={},bead=(x,y,r,kind,P)=>{const key=kind+P[2],s=BC[key]=BC[key]||cvs(260,260,()=>{if(kind=='g'){c.shadowColor='rgba(0,10,6,.6)';c.shadowBlur=14;c.drawImage(cvs(460,460,()=>c.drawImage(gemC(P),0,0,460,460)),14,14,232,232);c.shadowColor='transparent';c.strokeStyle=lg(0,0,260,260,[[0,'#fff1bd'],[.5,'#d9992b'],[1,'#ffe39a']]);c.lineWidth=11;c.beginPath();c.arc(130,130,112,0,7);c.stroke()}else PRL(130,130,108,P)});const q=r*(kind=='g'?1.12:1.2);c.drawImage(s,x-q,y-q,2*q,2*q)};
const hd2=()=>{const y=H>1600?96:74,h=H>1600?112:96,w=460*(h/112),x=(W-w)/2,k=h/112;c.shadowColor='rgba(0,10,30,.45)';c.shadowBlur=30;c.shadowOffsetY=8;rr(x,y-h/2,w,h,h/2,'#fff');c.shadowColor='transparent';rr(x,y-h/2,w,h,h/2,null,lg(0,y-h/2,0,y+h/2,[[0,'#ffe9a8'],[.5,'#d9992b'],[1,'#ffe08a']]),4.5);const im=(I,cx,hh)=>{const ww=hh*I.width/I.height;c.drawImage(I,cx-ww/2,y-hh/2,ww,hh)};c.imageSmoothingQuality='high';im(LM,540+115*k,88*k);im(LV,540-110*k,80*k);rr(549,y-30*k,2,60*k,1,'#d9992b')};
// letters straight on the picture
const say=(s,y,z,f=[[0,'#ffffff'],[1,'#ffe7ad']],sh='rgba(0,14,30,.85)',x=540)=>sv(()=>{c.font=`700 ${z}px AR, AL`;c.direction='rtl';c.textAlign='center';c.textBaseline='alphabetic';c.lineJoin='round';c.shadowColor=sh;c.shadowBlur=z*.45;c.strokeStyle=sh;c.lineWidth=z*.12;c.strokeText(s,x,y);c.shadowColor='transparent';c.fillStyle=lg(0,y-z*.7,0,y+z*.25,f);c.fillText(s,x,y)});
const T=(s,y,z,f)=>tx(s,y,z,f);
function pts(s,N){const o=document.createElement('canvas');o.width=1000;o.height=640;const x=o.getContext('2d',{willReadFrequently:true});x.font='900 600px TL';x.textAlign='center';x.letterSpacing='14px';x.fillText(s,507,530);const d=x.getImageData(0,0,1000,640).data,M=[];for(let b=0;b<640;b+=5)for(let a=0;a<1000;a+=5)if(d[(b*1000+a)*4+3]>128)M.push([a,b]);let C=[M[0]];const D=M.map(()=>1e9);while(C.length<N){const l=C.at(-1);let bi=0;M.forEach((m,i)=>{D[i]=Math.min(D[i],(m[0]-l[0])**2+(m[1]-l[1])**2);if(D[i]>D[bi])bi=i});C.push(M[bi])}
 for(let k=0;k<30;k++){const S=C.map(()=>[0,0,0]);M.forEach(m=>{let b=0,e=1e9;C.forEach((q,i)=>{const z=(q[0]-m[0])**2+(q[1]-m[1])**2;if(z<e){e=z;b=i}});S[b][0]+=m[0];S[b][1]+=m[1];S[b][2]++});C=S.map((q,i)=>q[2]?[q[0]/q[2],q[1]/q[2]]:C[i])}C.r=Math.sqrt(M.length*25/N/Math.PI)*1.1;return C}
const PG=[GOLD,PEAR,ROSE,PEAR,GOLD,VIO,PEAR,SILV],JG=[TOPZ,EMER,RUBY,DIAM,SAPH,AMET];
const box=(cy,w,h,f)=>sv(()=>{c.translate(540,cy);glow(0,0,w*.7,'#ffe2a0',.45);panel(w,h);[-1,1].forEach(q=>gstar(q*w/2,-h/2,H>1600?46:36,q*.12));c.translate(-540,0);f()});
const spark=(n,sd,y0,y1)=>{for(let i=0;i<n;i++)star4(R(i+sd)*W,lp(y0,y1,R(i+sd+50)),8+R(i+sd+90)*24,.35+.6*R(i+sd+20),i%3?'#ffe7a8':'#fff')};
function single(K6){const tall=H>1600,L=tall?{rb:[232,62],n:[505,.98],p:[1000,960,474],t:[-104,122,-16,64,70,72,132,42,192,46],q:[1322,1400,60],v:1530,j:[1664,46]}:{rb:[180,52],n:[368,.70],p:[718,930,334],t:[-78,86,-20,46,38,54,82,32,126,35],q:[948,1008,47],v:1108,j:[1224,38]};
 Object.assign(TH,K6?G6:G5);const Q=K6?G6:G5;
 cover(BG[K6?'f1':'p9'],0,0,W,H,K6?.72:1,K6?1.06:1.02);
 c.fillStyle=rg(540,L.n[0],tall?820:640,K6?[[0,'rgba(0,30,20,.55)'],[1,'rgba(0,20,14,.15)']]:[[0,'rgba(24,22,96,.66)'],[.7,'rgba(20,40,120,.35)'],[1,'rgba(10,40,110,.05)']]);c.fillRect(0,0,W,H);rays(540,L.n[0],1.2,.26,'rgba(255,236,180,.9)');glow(540,L.n[0],tall?600:460,'#ffe6a8',.42);
 spark(tall?40:28,K6?300:200,60,H*.95);
 if(K6){const y=L.v,r=tall?92:66;glow(540,y,r*4,'#fff0b8',.8);rays(540,y,.4,.16,'rgba(255,236,170,.9)');[[-1,EMER],[1,RUBY]].forEach(([q,P])=>{token(540+q*r*2.75,y+r*.42,r*.62,P);bead(540+q*r*4.35,y+r*.75,r*.40,'g',q<0?AMET:SAPH)});token(540,y,r,TOPZ)}
 else{const y=L.v,s=tall?.44:.31;glow(540,y,tall?520:380,'#ffe9c0',.6);[[190,.8,ROSE],[890,.8,SILV],[540,1.12,GOLD]].forEach(([x,k,P])=>{shell(x,y+(tall?88:62),s*k,1,P,null,0,1);bead(x,y+(tall?28:18)*k,(tall?50:35)*k,'p',P)})}
 PTS.forEach(()=>0);const C=K6?PN.a144:PN.a139;C.map((p,i)=>[p,i]).sort((a,b)=>a[0][1]-b[0][1]).forEach(([p,i])=>{const x=540+(p[0]-507)*L.n[1],y=L.n[0]+(p[1]-318)*L.n[1];bead(x,y,C.r*L.n[1],K6?'g':'p',K6?JG[i%6]:PG[i%8])});
 for(let i=0;i<C.length;i+=7){const p=C[i];star4(540+(p[0]-507)*L.n[1]-6,L.n[0]+(p[1]-318)*L.n[1]-7,16+R(i)*18,.95,'#fff')}
 sv(()=>{c.translate(540,L.rb[0]);ribbon(K6?'فرائد أم مالك… تميّزٌ لا يتكرر':'لآلئ أم مالك… بريقُ البداية',0,L.rb[1])});
 const t=L.t;box(L.p[0],L.p[1],L.p[2],()=>{T(K6?'144 فريدة':'139 لؤلؤة',t[0],t[1],lg(0,t[0]-t[1]*.8,0,t[0]+10,Q.tt));T(K6?'من طالبات الصف السادس':'من طالبات الصف الخامس',t[2],t[3],Q.a);T('حصلن على نسبة 90% فأعلى',t[4],t[5],lg(0,t[4]-t[5]*.8,0,t[4]+10,Q.tt));T('في الفصل الدراسي الأول 2026 / 2027',t[6],t[7],Q.a);T('ما شاء الله تبارك الرحمن',t[8],t[9],Q.g)});
 const q=K6?['صقلكنّ العِلم، وزيّنكنّ الخُلُق','فكانت كلُّ واحدةٍ منكنّ جوهرةً لا مثيل لها']:['من أعماق الاجتهاد أشرقتنّ نورًا','وهذا البريقُ أوّلُ الحكاية… والقمّةُ بانتظاركنّ'];say(q[0],L.q[0],L.q[2]);say(q[1],L.q[1],L.q[2]*.92);
 sv(()=>{c.translate(540,L.j[0]);ribbon('لآلئُ تُضيء، وفرائدُ لا تتكرر… نفخر بكنّ',0,L.j[1])})}
const PTS=[];
function both(){const tall=H>1600,L=tall?{c:[540,612],r:[262,408],rb:[218,58],z:206,cd:[1238,456,330],h:1472,p:[1604,960,192],pt:[-18,64,62,66]}:{c:[540,441],r:[196,300],rb:[0,0],z:154,cd:[893,456,230],h:1056,p:[1171,960,160],pt:[-12,56,54,56]};
 cover(BG.f1,0,0,W,H,.72,1.06);const X=y=>540+Math.sin(y/H*5.4+.5)*70;const edge=()=>{for(let y=-10;y<=H+20;y+=16)c.lineTo(X(y),y)};
 sv(()=>{c.beginPath();c.moveTo(W+20,-10);c.lineTo(X(-10),-10);edge();c.lineTo(W+20,H+20);c.closePath();c.clip();cover(BG.p9,0,0,W,H,1,1.02);c.fillStyle='rgba(20,24,100,.18)';c.fillRect(0,0,W,H)});
 sv(()=>{c.beginPath();c.moveTo(X(-10),-10);edge();c.shadowColor='#ffcf6a';c.shadowBlur=60;c.strokeStyle='#ffe7a0';c.lineWidth=16;c.stroke();c.shadowColor='transparent';c.strokeStyle=GD(0,H);c.lineWidth=9;c.stroke()});
 spark(tall?34:24,410,60,H*.95);const [cx,cy]=L.c,[r0,r1]=L.r;c.fillStyle=rg(cx,cy,r1*1.7,[[0,'rgba(14,12,50,.88)'],[.6,'rgba(12,14,48,.78)'],[1,'rgba(10,14,40,0)']]);c.fillRect(0,0,W,H);rays(cx,cy,.7,.16,'rgba(255,236,180,.9)');glow(cx,cy,r1*1.1,'#ffe6a8',.28);
 // 444 beads, one for every student of the school
 const n=5,rows=[...Array(n)].map((_,i)=>lp(r0,r1,i/(n-1))),S=rows.reduce((a,b)=>a+b),cnt=rows.map(r=>Math.floor(444*r/S));let rest=444-cnt.reduce((a,b)=>a+b);for(let i=n-1;rest>0;i=(i-1+n)%n){cnt[i]++;rest--}
 const B=[];rows.forEach((r,j)=>{for(let i=0;i<cnt[j];i++)B.push([(i+.5)/cnt[j],r,j])});B.sort((a,b)=>a[0]-b[0]||a[1]-b[1]);if(B.length!=444)throw Error('beads '+B.length);
 const sz=Math.min((r1-r0)/(n-1)/2,Math.PI*r0/cnt[0])*.97;window.CNT={p:0,g:0,o:0};
 B.forEach(([f,r],i)=>{const a=-Math.PI/2+f*PI2,x=cx+Math.cos(a)*r,y=cy+Math.sin(a)*r;if(i<139){CNT.p++;bead(x,y,sz,'p',PG[i%8])}else if(i<283){CNT.g++;bead(x,y,sz,'g',JG[i%6])}else{CNT.o++;c.fillStyle=rg(x-sz*.2,y-sz*.25,sz*.8,[[0,'rgba(255,240,200,.62)'],[1,'rgba(226,180,96,.34)']]);c.beginPath();c.arc(x,y,sz*.62,0,7);c.fill()}});
 [r0-sz*1.75,r1+sz*1.75].forEach(r=>{c.beginPath();c.arc(cx,cy,r,0,7);c.strokeStyle=GD(cy-r,cy+r);c.lineWidth=5;c.stroke()});
 for(let i=0;i<283;i+=11){const [f,r]=B[i],a=-Math.PI/2+f*PI2;star4(cx+Math.cos(a)*r-4,cy+Math.sin(a)*r-5,12+R(i)*16,.95,'#fff')}
 const z=L.z;say('نحو',cy-z*.62,z*.26);say('64%',cy+z*.22,z);say('من طالبات المدرسة',cy+z*.56,z*.245);say('283 من 444 طالبة',cy+z*.88,z*.215,[[0,'#ffe9a8'],[1,'#ffc95e']]);
 // two cards
 const card=(x,th,no,a,b,d,kind)=>{Object.assign(TH,th);const [y,w,h]=L.cd;sv(()=>{c.translate(x,y);glow(0,0,w*.6,'#ffe2a0',.4);panel(w,h);const k=h/300;ribbon(a,-h/2,tall?44:38);const k2=h/330;if(kind=='p')jewel(w*.29,-27*k2,46*k2,GOLD);else token(w*.29,-24*k2,44*k2,TOPZ);c.translate(-540-w*.13,0);T(no,18*k2,126*k2,lg(0,-70*k2,0,40*k2,th.tt));c.translate(w*.13,0);T(b,(tall?92:86)*k2,(tall?45:40)*(tall?1:.98),th.a);T(d,(tall?138:131)*k2,tall?38:29,th.g)})};
 card(792,G5,'139','لآلئ أم مالك','لؤلؤة من الصف الخامس','بريقُ البداية','p');card(288,G6,'144','فرائد أم مالك','فريدة من الصف السادس','تميّزٌ لا يتكرر','g');
 say('283 طالبة حصلن على نسبة 90% فأعلى',L.h,tall?62:52);
 Object.assign(TH,G7);box(L.p[0],L.p[1],L.p[2],()=>{T('لآلئُ تُضيء، وفرائدُ لا تتكرر',L.pt[0],L.pt[1]*1.12,lg(0,-60,0,10,[[0,'#8d3fa0'],[1,'#5a1236']]));T('نفخر بكنّ… ما شاء الله تبارك الرحمن',L.pt[2],L.pt[3]*.86,'#0f6e4e')})}
const PN={};
async function poster(which){for(const [k,u] of [['p9','th/p9.jpg'],['f1','nw/f1.jpg']])BG[k]=BG[k]||await im1(u);LM=await im1('lgm.png');LV=await im1('lgv.png');PN.a139=pts('139',139);PN.a144=pts('144',144);
 cv.width=W*KS;cv.height=H*KS;c.setTransform(KS,0,0,KS,0,0);which==3?both():single(which==2);sv(hd2);sv(bar);return[cv.toDataURL('image/png'),window.CNT]}
bar=eval('('+bar.toString().replace('أ. أحلام الحمدانية','أ. أحلام بنت علي الحمدانية')+')');
