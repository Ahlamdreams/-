// school-wide result film: grade five pearls + grade six gems -> 283 of 444
{
const BR=8*60/118/2,A1=3*BR,A2=8*BR,A3=12*BR,F0=16*BR,F1=19*BR,F2=23*BR,F3=25.5*BR,C0=28*BR,C1=32*BR,E0=35*BR,EE=38*BR,DD=84.7;
const thm=g=>Object.assign(TH,g),pop=x=>x<=0?0:back(x);
setup=(f=>async()=>{await f();await document.fonts.load('900 100px TL');shapes();BG.p9=await im1('th/p9.jpg');BG.f1=await im1('nw/f1.jpg')})(setup);
function sea(t,z=1.08,fy=.8){cover(BG.p9,0,0,W,H,fy,z+.012*Math.sin(t*.4));sv(()=>{c.globalCompositeOperation='screen';for(let i=0;i<6;i++){const x=120+i*180+Math.sin(t*.35+i)*50;c.globalAlpha=.09+.06*Math.sin(t*.8+i*1.7);poly([[x,-10],[x+110,-10],[x+330,1300],[x-60,1300]],lg(0,0,0,1300,[[0,'#dff6ff'],[1,'rgba(180,230,255,0)']]))}});
 for(let i=0;i<34;i++){const v=40+R(i+3)*90,y=H+60-mod(R(i)*2100+t*v,2060),x=R(i+9)*W+Math.sin(t*1.3+i)*24,r=4+R(i+1)*13;sv(()=>{c.globalAlpha=.55;c.strokeStyle='#e8fbff';c.lineWidth=1.6;c.beginPath();c.arc(x,y,r,0,7);c.stroke();c.fillStyle='rgba(255,255,255,.65)';c.beginPath();c.arc(x-r*.35,y-r*.35,r*.22,0,7);c.fill()})}}
const dim=(x,y,r,a,col='14,16,60')=>{c.fillStyle=rg(x,y,r,[[0,`rgba(${col},${a})`],[.62,`rgba(${col},${a*.8})`],[1,`rgba(${col},0)`]]);c.fillRect(0,0,W,H)};
// one bead for every student: segs=[[count,kind,from x,from y]...]
const RC={},ringPts=(r0,r1,n,N)=>{const k=[r0,r1,n,N].join();if(RC[k])return RC[k];const rs=[...Array(n)].map((_,i)=>lp(r0,r1,i/(n-1))),S=rs.reduce((a,b)=>a+b),q=rs.map(r=>Math.floor(N*r/S));let z=N-q.reduce((a,b)=>a+b);for(let i=n-1;z>0;i=(i-1+n)%n){q[i]++;z--}const B=[];rs.forEach((r,j)=>{for(let i=0;i<q[j];i++)B.push([(i+.5)/q[j],r])});B.sort((a,b)=>a[0]-b[0]||a[1]-b[1]);if(B.length!=N)throw Error('ring');B.sz=Math.min((r1-r0)/(n-1)/2,Math.PI*r0/q[0])*.97;return RC[k]=B};
function ring(cx,cy,r0,r1,n,N,segs,t,t0,dur,big=0){const B=ringPts(r0,r1,n,N),s=B.sz,ap=eo((t-t0+1.1)/.9);if(ap<=0)return;
 sv(()=>{c.globalAlpha=ap;[r0-s*1.7,r1+s*1.7].forEach(r=>{c.beginPath();c.arc(cx,cy,r,-Math.PI/2,-Math.PI/2+PI2*ap);c.strokeStyle=GD(cy-r,cy+r);c.lineWidth=big?7:6;c.stroke()})});
 let o=0;const at=([f,r])=>{const a=-Math.PI/2+f*PI2;return[cx+Math.cos(a)*r,cy+Math.sin(a)*r]},fl=[];
 B.forEach((b,i)=>{const [x,y]=at(b),d=ap*cl(ap*1.6-b[0]*.6);if(d>.01){const q=s*.62;c.globalAlpha=d;c.fillStyle='rgba(236,204,140,.42)';c.beginPath();c.arc(x,y,q,0,7);c.fill();c.globalAlpha=1}});
 segs.forEach(([m,k,ox,oy])=>{for(let i=0;i<m;i++){const b=B[o+i],[x,y]=at(b),v=(t-t0-i/m*dur)/.62;if(v<=0)continue;if(v<1){fl.push([i,x,y,v,k,ox,oy]);continue}const w=Math.pow(Math.max(0,Math.sin(t*1.5-b[0]*6.28)),14),p=v<1.5?1+.5*Math.sin((v-1)*6.28):1;bead(x,y,s*(1+.16*w)*p,k,k=='p'?PG[i%8]:JG[i%6]);if(w>.7&&i%9==0||v<1.35&&i%3==0)star4(x-4,y-5,20*(v<1.35?1.4-v+.6:1),.9,'#fff')}o+=m});
 fl.forEach(([i,x,y,v,k,ox,oy])=>{const e=q3(v),sx=ox+(R(i)-.5)*260,sy=oy+R(i+5)*120,X=lp(sx,x,e)+Math.sin(v*3.14)*(R(i+8)-.5)*320,Y=lp(sy,y,e);glow(X,Y,46,'#ffe2a0',.55);bead(X,Y,lp(26,s,v),k,k=='p'?PG[i%8]:JG[i%6])})}
const q3=x=>x<.5?4*x*x*x:1-Math.pow(-2*x+2,3)/2;
const prog=(t,t0,d)=>cl((t-t0-.62)/d);
const mid=(cx,cy,z,a,b,d,al=1,s=1)=>{if(al<=0)return;sv(()=>{c.globalAlpha*=al;c.translate(cx,cy);c.scale(s,s);if(a)say(a,-z*.60,z*.27,undefined,undefined,0);say(b,z*.24,z,undefined,undefined,0);say(d,z*.62,z*.27,[[0,'#ffe9a8'],[1,'#ffc95e']],undefined,0)})};
const plaque=(cy,w,h,k,rb,f,z=54)=>{if(k<=0)return;sv(()=>{c.translate(540,cy);c.scale(k,k);glow(0,0,w*.68,'#ffe2a0',.45);panel(w,h);if(rb)ribbon(rb,-h/2,z);[-1,1].forEach(q=>gstar(q*w/2,-h/2+4,46,q*.12));c.translate(-540,0);f()})};
const head2=(s,k,z=58)=>{if(k>0)sv(()=>{c.translate(540,238);c.scale(k,k);ribbon(s,0,z)})};
const girls=(t,u,P)=>{glow(540,900,760,'#fff0b8',.7*(1-eo((u-.5)/2)));GR.slice().sort((a,b)=>a[3]-b[3]).forEach(([n,dx,s,y,d])=>{const e=eo((u-.1-d*.8)/.9);if(e<=0)return;const I=SP[n],h=(n=='g0'||n=='g2'?860:800)*lp(.72,1,e)*s,w=h*I.width/I.height;sv(()=>{c.globalAlpha=cl(e*2.2);c.translate(540+dx*e,lp(1340,y+18,e));c.rotate(Math.sin(t*1.5+dx)*.008);c.shadowColor='rgba(60,20,20,.4)';c.shadowBlur=26;c.drawImage(I,-w/2,-h,w,h)})});
 sv(()=>{const s=lp(.9,1,eo(u/1));c.globalAlpha=eo(u/.35);c.translate(540,1450);c.scale(s,s);c.shadowColor='rgba(60,20,20,.45)';c.shadowBlur=30;c.drawImage(SP.girl,-300,-915,600,915)});
 for(let j=0;j<8;j++){const pos=q=>{const a=q*1.2+j*.785,m=eo((u-.7)/1);return[540+Math.cos(a)*480*m,900+Math.sin(a)*150*m-60*Math.sin(j*2),(22+j%3*6)*m]},s=Math.sin(t*1.2+j*.785);if(u>.8&&s>-.1)comet(pos,t,P[j%P.length],cl((s+.1)*4))}};
// --- scenes
function s1(t){thm(G5);sea(t,1.02+.06*io(t/6),.95);glow(540,1200,700,'#ffe9c0',.35);
 [[190,.40,ROSE,.9],[890,.40,SILV,1.2],[540,.74,GOLD,.5]].forEach(([x,k,P,d])=>{const o=eo((t-d)/1.6);shell(x,x==540?1300:1330,k,lp(.02,1,o),P,null,t,1);const r=62*k*1.35,up=q3(cl((t-d-2.6)/2.2)),X=lp(x,540+(x-540)*.35,up),Y=lp((x==540?1300:1330)-118*k,760-(x==540?110:0),up)+Math.sin(t*1.6+x)*8;if(o>.4){glow(X,Y,r*3,P[1],.7*o);if(up>0)for(let j=1;j<9;j++)star4(X+(R(j+Math.floor(t*30))-.5)*60,Y+j*24,20*(1-j/9),.7*(1-j/9)*Math.sin(up*3.14));bead(X,Y,r*cl(o*1.4)*(1+.5*up),'p',P)}});
 const g=seg(t,5.2,A1);caption(['هناك… في أعماق البحر','لآلئُ صنعها الاجتهاد'],.45,5.4,t,1560,2.0)}
function cls(t,K6){const t0=K6?F1:A1,a=K6?F2:A2,N=K6?220:224,m=K6?144:139,k=K6?'g':'p',cy=770;thm(K6?G6:G5);
 if(K6){bv('f1',t,540,lp(1210,760,io((t-t0)/9)),lp(1.05,1.3,io((t-t0)/9)),.45);dust(t,54,.8)}else sea(t,1.08+.05*io((t-t0)/9),lp(.7,.35,io((t-t0)/9)));
 dim(540,cy,760,.62,K6?'0,24,17':'16,20,84');rays(540,cy,t*.9,.2,'rgba(255,236,180,.9)');glow(540,cy,560,'#ffe6a8',.3);
 head2(K6?'فرائد أم مالك… تميّزٌ لا يتكرر':'لآلئ أم مالك… بريقُ البداية',pop((t-t0-.3)/.6),K6?56:60);
 ring(540,cy,292,430,4,N,[[m,k,540,1980]],t,t0+.45,2.35);
 const p=prog(t,t0+.45,2.35),n=Math.round(m*p),sw=io((t-a-.05)/.35),z=190,b=p>=1&&t<a?1+.10*Math.exp(-(t-t0-3.4)*3)*Math.sin((t-t0-3.4)*12):1;
 if(n>0)mid(540,cy,z,null,String(n),K6?'فريدة':'لؤلؤة',(1-sw)*cl((t-t0-1)*3),b);
 if(sw>0)mid(540,cy,z,'نحو',(K6?65:62)+'%',`من طالبات ${K6?'السادس':'الخامس'}`,sw,.7+.3*back((t-a-.05)/.55));
 burst(540,cy,(t-t0-3.45)/1.1,60,760,SPK);burst(540,cy,(t-a-.15)/1.1,60,760,SPK);
 const Q=K6?G6:G5,G=lg(0,-150,0,10,Q.tt),sh=(d,f)=>{const v=pop(d/.5);if(v>0)sv(()=>{c.globalAlpha=cl(v);f(v)})},cell=(x,no,lb,d)=>sh(d,v=>{c.translate(x,-34);c.scale(v,v);c.translate(-540,0);tx(no,0,118,lg(0,-90,0,8,Q.tt));tx(lb,66,43,Q.a)});
 plaque(1478,980,336,pop((t-t0-.35)/.55),null,()=>{[-163,163].forEach(q=>{c.fillStyle='rgba(205,145,50,.6)';c.fillRect(540+q-1,-124,2.5,170)});cell(866,String(N),K6?'طالبات السادس':'طالبات الخامس',t-t0-.6);cell(540,String(n),K6?'فريدة':'لؤلؤة',t-t0-.95);cell(214,(K6?65:62)+'%','النسبة',t-a-.05);sh(t-t0-3.6,v=>T('حصلن على نسبة 90% فأعلى',130,56,Q.g))});
 const mv=eo((t-t0-4.2)/.7);if(mv>0)sv(()=>{c.globalAlpha=mv;say('ما شاء الله تبارك الرحمن',1700,52)})}
function grd(t,K6){const t0=K6?F3:A3,u=t-t0;thm(K6?G6:G5);if(K6){bv('f2',t,540,900,lp(1.18,1.02,eo(u/5)),.12);dust(t,40,.7)}else{sea(t,1.05,.55);glow(540,700,700,'#fff0c8',.5)}rays(540,760,t*1.2,.22,'rgba(255,240,190,.9)');fall(t,12);
 girls(t,u,K6?[RUBY,SAPH,EMER,TOPZ,AMET]:[PEAR,ROSE,GOLD,VIO]);conf(t,u-.7);plaque(1560,940,290,pop((u-.7)/.6),K6?'فرائد أم مالك':'لآلئ أم مالك',()=>{T(K6?'تميّزٌ لا يتكرر':'بريقُ البداية',40,112,lg(0,-50,0,60,(K6?G6:G5).tt));T('ما شاء الله تبارك الرحمن',114,58,G5.g)});burst(540,1560,(u-.8)/1,50,820,SPK)}
function s2(t){const u=t-F0;thm(G6);const k=caption;if(u>4.96)caption=()=>{};openFar(u<4.9?u:4.9+(u-4.9)*2.35);caption=k}
const SM=(y,t)=>540+Math.sin(y/H*5.4+.5+t*.35)*70;
function split(t){cover(BG.f1,0,0,W,H,.72,1.08);sv(()=>{c.beginPath();c.moveTo(W+20,-10);for(let y=-10;y<=H+20;y+=16)c.lineTo(SM(y,t),y);c.lineTo(W+20,H+20);c.closePath();c.clip();sea(t,1.04,.9)});sv(()=>{c.beginPath();for(let y=-10;y<=H+20;y+=16)c.lineTo(SM(y,t),y);c.shadowColor='#ffcf6a';c.shadowBlur=60;c.strokeStyle='#ffe7a0';c.lineWidth=16;c.stroke();c.shadowColor='transparent';c.strokeStyle=GD(0,H);c.lineWidth=9;c.stroke()})}
const shape=(f,N)=>{const o=document.createElement('canvas');o.width=1000;o.height=640;const x=o.getContext('2d',{willReadFrequently:true});f(x);const d=x.getImageData(0,0,1000,640).data,M=[];for(let b=0;b<640;b+=5)for(let a=0;a<1000;a+=5)if(d[(b*1000+a)*4+3]>128)M.push([a,b]);let C=[M[0]];const D=M.map(()=>1e9);while(C.length<N){const l=C.at(-1);let bi=0;M.forEach((m,i)=>{D[i]=Math.min(D[i],(m[0]-l[0])**2+(m[1]-l[1])**2);if(D[i]>D[bi])bi=i});C.push(M[bi])}
 for(let k=0;k<24;k++){const S=C.map(()=>[0,0,0]);M.forEach(m=>{let b=0,e=1e9;C.forEach((q,i)=>{const z=(q[0]-m[0])**2+(q[1]-m[1])**2;if(z<e){e=z;b=i}});S[b][0]+=m[0];S[b][1]+=m[1];S[b][2]++});C=S.map((q,i)=>q[2]?[q[0]/q[2],q[1]/q[2]]:C[i])}C.r=Math.sqrt(M.length*25/N/Math.PI)*1.07;return C};
const CRN=[[115,600],[885,600],[960,205],[735,395],[655,120],[575,365],[500,40],[425,365],[345,120],[265,395],[40,205]],TIP=[[960,180],[655,95],[500,12],[345,95],[40,180]];
let SHP;const shapes=()=>{if(SHP)return SHP;const A=shape(x=>{x.beginPath();CRN.forEach((p,i)=>i?x.lineTo(...p):x.moveTo(...p));x.closePath();x.fill()},283),B=shape(x=>{x.font='900 440px TL';x.textAlign='center';x.direction='ltr';x.letterSpacing='6px';x.fillText('64%',500,480)},283);
 // pearls and gems evenly mingled; each bead keeps its identity while the crown turns into the figure
 const o=A.map((_,i)=>i).sort((a,b)=>A[a][0]-A[b][0]||A[a][1]-A[b][1]),q=B.map((_,i)=>i).sort((a,b)=>B[a][0]-B[b][0]||B[a][1]-B[b][1]);const I=o.map((a,k)=>({a:A[a],b:B[q[k]],h:R(k*7+3)}));I.map((_,k)=>k).sort((x,y)=>I[x].h-I[y].h).forEach((k,m)=>{I[k].k=m<139?'p':'g';I[k].n=m;I[k].h=R(k*3+1)});I.ra=A.r;I.rb=B.r;return SHP=I};
function tot(t){const u=t-C0,cy=735,k=.93,mt=C1-.15;split(t);dust(t,40,.6);dim(540,cy,860,.86,'12,13,50');rays(540,cy,t*.8,.2,'rgba(255,236,180,.9)');glow(540,cy,580,'#ffe6a8',.3+.35*Math.exp(-Math.abs(t-mt-1)*2));
 thm(G7);head2('لآلئ وفرائد أم مالك',pop((u-.2)/.6),60);
 const S=shapes(),X=p=>540+(p[0]-500)*k,Y=p=>cy+(p[1]-330)*k,m0=io((t-mt)/.5),cr=eo((u-3.2)/.8)*(1-m0);
 if(cr>0)sv(()=>{c.globalAlpha=cr;c.shadowColor='#ffcf6a';c.shadowBlur=40;const e=CRN.map(p=>[540+(p[0]-500)*k*1.035,cy+(p[1]-330)*k*1.045]);poly(e,'rgba(60,34,6,.55)',GD(cy-300,cy+290),12);c.shadowColor='transparent';TIP.forEach((p,i)=>{const s=1+.1*Math.sin(t*3+i);gstar(X(p),Y(p),(i==2?44:34)*s,Math.sin(t*1.5+i)*.12)})});
 let cnt=0;const late=[];S.forEach((b,i)=>{const pearl_=b.k=='p',st=.75+b.h*2.1,v=(u-st)/1.15;if(v<=0)return;const ax=X(b.a),ay=Y(b.a),P=pearl_?PG[b.n%8]:JG[b.n%6];let x=ax,y=ay,rr0=S.ra*k;
  if(v<1){const e=q3(v),sd=pearl_?1:-1,a0=(pearl_?0:Math.PI)+(b.h-.5)*.8,a=a0+e*3.6*sd,rad=lp(720,240,e),ox=540+Math.cos(a)*rad,oy=cy+Math.sin(a)*rad*.8,w=io((v-.45)/.55);x=lp(ox,ax,w);y=lp(oy,ay,w);rr0=lp(24,rr0,w)}else cnt++;
  const w2=(t-mt-R(i+11)*.55)/.95;if(w2>0){const e=q3(cl(w2)),bx=540+(b.b[0]-500)*k*1.27,by=cy+20+(b.b[1]-330)*k*1.27,z=Math.sin(Math.PI*cl(w2));x=lp(x,bx,e)+z*Math.sin(i)*150;y=lp(y,by,e)-z*(90+R(i)*170);rr0=lp(rr0,S.rb*k*1.27,e)*(1+.35*z)}
  const wv=Math.pow(Math.max(0,Math.sin(t*1.7-x*.006)),14);if(v<1||(w2>0&&w2<1))glow(x,y,46,'#ffe2a0',.5);bead(x,y,rr0*(1+.12*wv),b.k,P);if(wv>.6&&i%8==0||v>1&&v<1.25&&i%3==0)late.push([x,y])});late.forEach(([x,y])=>star4(x-4,y-5,22,.9,'#fff'));
 const lb=(s,al,y,z,f)=>{if(al>0)sv(()=>{c.globalAlpha=al;say(s,y,z,f)})},done=eo((t-mt-1.3)/.5);lb(`${cnt} طالبة متفوّقة`,cl((u-1.9)*3)*(1-m0),1118,76);lb('نحو',done,425,70);lb('من طالبات المدرسة',done,1100,80);
 burst(540,cy,(u-4.1)/1.2,80,950,SPK);burst(540,cy,(t-mt-1.45)/1.2,90,1000,SPK);conf(t,t-mt-1.4);
 const chip=(x,Q,a,d)=>{const s=pop((u-d)/.5);if(s>0){thm(Q);sv(()=>{c.translate(x,1226);c.scale(s,s);ribbon(a,0,50)})}};chip(800,G5,'139 لؤلؤة',.35);chip(280,G6,'144 فريدة',.55);thm(G7);
 plaque(1500,960,370,pop((u-3.9)/.6),null,()=>{T('283 من 444 طالبة',-52,104,lg(0,-140,0,-40,G7.tt));const a=(d,f)=>{const v=eo((u-d)/.6);if(v>0)sv(()=>{c.globalAlpha=v;f()})};a(8.6,()=>T('حصلن على نسبة 90% فأعلى',44,66,'#0f6e4e'));a(11.2,()=>T('ما شاء الله تبارك الرحمن',134,66,G5.g))})}
function fin10(t){const u=t-E0,sw=io((t-EE-.0)/.4);thm(G7);bv('f2',t,540,760,lp(1.3,1.03,eo(u/6)),.12);rays(540,620,t*1.1,.26,'rgba(255,240,190,.9)');dust(t,50,.8);fall(t,14);
 for(let i=0;i<13;i++){const g=i%2,m=back((u-.3-Math.abs(i-6)*.08)/.8),a=Math.PI+(i+.5)/13*Math.PI,x=540+Math.cos(a)*462,y=800+Math.sin(a)*420+Math.sin(t*1.6+i)*6,r=i==6?60:42;if(m>0){const X=lp(540+(i-6)*200,x,cl(m)),Y=lp(2100,y,m);glow(X,Y,r*2.4,'#ffe2a0',.6);bead(X,Y,r,g?'g':'p',g?JG[i%6]:i==6?GOLD:PG[i%8])}}
 girls(t,u-.2,[PEAR,RUBY,GOLD,EMER,ROSE,SAPH]);conf(t,u-1);conf(t+3,t-EE-.1);
 plaque(1580,970,310,pop((u-.7)/.6),'لآلئ وفرائد أم مالك',()=>{const v=eo((u-1)/.6)*(1-sw),w=eo((u-2.4)/.6)*(1-sw),L=lg(0,-90,0,80,[[0,'#8d3fa0'],[1,'#5a1236']]);if(v>0)sv(()=>{c.globalAlpha=v;T('لآلئُ تُضيء',4,100,L)});if(w>0)sv(()=>{c.globalAlpha=w;T('وفرائدُ لا تتكرر',116,100,'#0f6e4e')});if(sw>0)sv(()=>{const q=(.75+.25*back((t-EE)/.6))*(1+.02*Math.sin(t*3));c.globalAlpha=sw;c.translate(540,42);c.scale(q,q);c.translate(-540,0);T('نفخر بكنّ',32,150,lg(0,-90,0,60,G7.tt))})},50);burst(540,1580,(u-.8)/1,50,820,SPK);burst(540,1580,(t-EE-.1)/1.1,70,900,SPK);burst(540,800,(t-EE-.4)/1.4,80,1100,SPK)}
const SC=[[0,s1],[A1,t=>cls(t,0)],[A3,t=>grd(t,0)],[F0,s2],[F1,t=>cls(t,1)],[F3,t=>grd(t,1)],[C0,tot],[E0,fin10]];
draw=t=>{start();c.direction='rtl';const i=SC.findLastIndex(s=>t>=s[0]),d=.8,e=(t-SC[i][0])/d;
 if(i&&e<1){const E=io(e);SC[i-1][1](t);start();if(i%2){const r=lp(0,1260,E),y=800;sv(()=>{c.beginPath();c.arc(540,y,r,0,7);c.clip();SC[i][1](t)});start();sv(()=>{c.beginPath();c.arc(540,y,r+4,0,7);c.shadowColor='#ffcf6a';c.shadowBlur=50;c.strokeStyle=GD(0,H);c.lineWidth=20;c.stroke()});for(let k=0;k<34;k++){const a=R(k)*6.28;star4(540+Math.cos(a)*r,y+Math.sin(a)*r,14+R(k+6)*32,.9*(1-e*.5),SPK[k%3])}}
  else{const X=lp(W+260,-260,E),x=y=>X+Math.sin(y/H*6.3+E*3)*170;sv(()=>{c.beginPath();c.moveTo(W+600,-10);for(let y=-10;y<=H+20;y+=20)c.lineTo(x(y),y);c.lineTo(W+600,H+20);c.closePath();c.clip();SC[i][1](t)});start();sv(()=>{c.beginPath();for(let y=-10;y<=H+20;y+=20)c.lineTo(x(y),y);c.shadowColor='#ffcf6a';c.shadowBlur=50;c.strokeStyle='#ffe7a0';c.lineWidth=24;c.stroke();c.shadowColor='transparent';c.strokeStyle=GD(0,H);c.lineWidth=15;c.stroke()});for(let k=0;k<34;k++){const y=R(k)*H;star4(x(y)+R(k+4)*160,y,12+R(k+6)*32,.9*(1-e*.5),SPK[k%3])}}}
 else SC[i][1](t);start();white(1-t/.5);white(seg(t,DD-.6,DD)*.0)};
const plate2=async()=>{LM=await im1('lgm.png');LV=await im1('lgv.png');start();c.clearRect(0,0,W,H);sv(hd2);sv(bar);return cv.toDataURL('image/png')};
// --- still poster
async function poster4(){BG.p9=BG.p9||await im1('th/p9.jpg');BG.f1=BG.f1||await im1('nw/f1.jpg');LM=await im1('lgm.png');LV=await im1('lgv.png');cv.width=W*KS;cv.height=H*KS;c.setTransform(KS,0,0,KS,0,0);const tall=H>1600;
 const L=tall?{hd:[236,56],c:[592,132,226],lb:[868,44],st:[958,1042],g:[37,12,25.2],gy:1238,p:[1580,960,264],pt:[-48,92,28,58,100,50]}:{hd:[180,48],c:[437,112,182],lb:[660,38],st:[728,780],g:[74,6,12.8],gy:870,p:[1108,960,282],pt:[-44,92,34,60,106,48]};
 cover(BG.f1,0,0,W,H,.72,1.08);sv(()=>{c.beginPath();c.moveTo(W+20,-10);for(let y=-10;y<=H+20;y+=16)c.lineTo(SM(y,0),y);c.lineTo(W+20,H+20);c.closePath();c.clip();cover(BG.p9,0,0,W,H,1,1.02)});c.fillStyle='rgba(10,12,50,.42)';c.fillRect(0,0,W,H);sv(()=>{c.beginPath();for(let y=-10;y<=H+20;y+=16)c.lineTo(SM(y,0),y);c.shadowColor='#ffcf6a';c.shadowBlur=60;c.strokeStyle=GD(0,H);c.lineWidth=9;c.stroke()});
 spark(tall?36:26,510,60,H*.95);const y=L.c[0];
 [[800,G5,224,139,'p','62%','الصف الخامس'],[280,G6,220,144,'g','65%','الصف السادس']].forEach(([x,Q,N,m,k,pc,nm])=>{c.fillStyle=rg(x,y,L.c[2]*1.35,[[0,'rgba(10,10,46,.85)'],[.72,'rgba(10,10,46,.7)'],[1,'rgba(10,10,46,0)']]);c.fillRect(x-400,y-400,800,800);glow(x,y,L.c[2]*1.3,'#ffe6a8',.3);ring(x,y,L.c[1],L.c[2],4,N,[[m,k,0,0]],50,0,1);const z=tall?100:84;sv(()=>{c.translate(x,y);say('نحو',-z*.68,z*.32,undefined,undefined,0);say(pc,z*.26,z,undefined,undefined,0);say(`${m} من ${N}`,z*.72,z*.36,[[0,'#ffe9a8'],[1,'#ffc95e']],undefined,0)});thm(Q);sv(()=>{c.translate(x,L.lb[0]);ribbon(nm,0,L.lb[1])})});
 thm(G7);sv(()=>{c.translate(540,L.hd[0]);ribbon('لآلئ وفرائد أم مالك',0,L.hd[1])});
 // the whole school in rows: pearls, gems, then the rest
 const [nx,ny,d]=L.g,w=nx*d,h=ny*d,x0=540+w/2-d/2,y0=L.gy-h/2+d/2;if(nx*ny!=444)throw Error('grid');say('ومدرستُنا كلُّها… 444 طالبة',L.gy-h/2-(tall?42:36),tall?58:46);
 sv(()=>{rr(540-w/2-22,L.gy-h/2-18,w+44,h+36,34,'rgba(12,12,50,.82)');rr(540-w/2-22,L.gy-h/2-18,w+44,h+36,34,null,GD(L.gy-h/2,L.gy+h/2),6)});let q={p:0,g:0,o:0};
 for(let i=0;i<444;i++){const X=x0-Math.floor(i/ny)*d,Y=y0+(i%ny)*d,s=d/2*.93;if(i<139){q.p++;bead(X,Y,s,'p',PG[(i*5+Math.floor(i/ny)*3)%8])}else if(i<283){q.g++;bead(X,Y,s,'g',JG[(i*5+Math.floor(i/ny))%6])}else{q.o++;c.fillStyle='rgba(240,208,144,.42)';c.beginPath();c.arc(X,Y,s*.62,0,7);c.fill()}if(i<283&&i%17==0)star4(X-3,Y-4,tall?22:16,.95,'#fff')}
 const P=L.pt;box(L.p[0],L.p[1],L.p[2],()=>{T('283 من 444 طالبة… نحو 64%',P[0],P[1]*.86,lg(0,P[0]-70,0,P[0]+10,G7.tt));T('حصلن على نسبة 90% فأعلى، ما شاء الله تبارك الرحمن',P[2],P[3]*.84,'#0f6e4e');T('لآلئُ تُضيء، وفرائدُ لا تتكرر… نفخر بكنّ',P[4],P[5]*1.06,'#6a35a0')});
 sv(hd2);sv(bar);return[cv.toDataURL('image/png'),q]}
window.plate2=plate2;window.poster4=poster4}
