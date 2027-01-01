// the necklace: every student is one bead; 224 pearls + 220 gems = 444
{
const B=8*60/118/2,Q0=3*B,ST=2*B,C=13*B,X=19.5*B,RT=22.3*B,E=24*B,M2=26.7*B,E2=29.8*B,GG=32.2*B,PR=34.5*B,SE=[0,1.64,1.78,2.24,1.61,1.71],DD=PR+2.55;
const q3=x=>{x=cl(x);return x<.5?4*x*x*x:1-Math.pow(-2*x+2,3)/2},pop=x=>x<=0?0:back(x);
const WSH='rgba(34,2,18,.9)',GT=[[0,'#fffdf0'],[.5,'#ffe7a6'],[1,'#f0b64a']],WT=[[0,'#ffffff'],[1,'#ffeede']];
let SILK,NK;
setup=(f=>async()=>{await f();
 const w=720,h=1280;SILK=document.createElement('canvas');SILK.width=w;SILK.height=h;const x=SILK.getContext('2d'),I=x.createImageData(w,h),d=I.data;
 for(let b=0;b<h;b++)for(let a=0;a<w;a++){const u=a/w*6,v=b/h*6,wp=u*2.3+v*.55+.9*Math.sin(v*.9+u*.35)+.45*Math.sin(u*1.7-v*.7),s=Math.sin(wp*1.55),s2=Math.sin(wp*3.3+v*.8+1.2*Math.sin(u*.8)),l=Math.pow(.5+.5*s,2.2)*.72+Math.pow(.5+.5*s2,4)*.2,g=1-.5*Math.hypot(a/w-.5,(b/h-.45)*1.1),k=(.13+l*.62)*g,i=(b*w+a)*4;d[i]=46+k*196;d[i+1]=3+k*k*62;d[i+2]=28+k*92;d[i+3]=255}
 x.putImageData(I,0,0);{const q=document.createElement('canvas');q.width=W;q.height=H;const y=q.getContext('2d');y.imageSmoothingQuality='high';y.filter='blur(5px)';y.drawImage(SILK,-12,-12,W+24,H+24);SILK=q;}NK=neck()})(setup);
const silk=t=>{const z=1.07+.03*Math.sin(t*.22),w=W*z,h=H*z;c.imageSmoothingQuality='high';c.drawImage(SILK,(W-w)/2+Math.sin(t*.3)*16,(H-h)/2+Math.cos(t*.26)*18,w,h);c.fillStyle=rg(540,820,1250,[[0,'rgba(40,0,22,0)'],[.6,'rgba(40,0,22,.12)'],[1,'rgba(20,0,12,.72)']]);c.fillRect(0,0,W,H)};
// large bead, crisp, with an unlit twin
const BGS={},big=(x,y,r,k,P,lit=1,rot=0)=>{if(r<=0)return;const key=k+P[2],s=BGS[key]=BGS[key]||(()=>{const a=cvs(620,620,()=>{if(k=='g'){c.shadowColor='rgba(20,0,10,.6)';c.shadowBlur=26;c.drawImage(gemC(P),40,40,540,540);c.shadowColor='transparent';c.strokeStyle=lg(0,0,620,620,[[0,'#fff1bd'],[.5,'#d9992b'],[1,'#ffe39a']]);c.lineWidth=24;c.beginPath();c.arc(310,310,262,0,7);c.stroke()}else PRL(310,310,258,P)}),b=cvs(620,620,()=>{c.filter='brightness(.42) saturate(.45)';c.drawImage(a,0,0)});return[a,b]})(),q=r*1.2;
 sv(()=>{c.translate(x,y);c.rotate(rot);const A=c.globalAlpha;if(lit<1)c.drawImage(s[1],-q,-q,2*q,2*q);c.globalAlpha=A*cl(lit);if(lit>0)c.drawImage(s[0],-q,-q,2*q,2*q)})};
const shine=(x,y,r,t,a=1)=>{if(a<=0)return;sv(()=>{c.globalAlpha=a;rays(x,y,t*1.6,.2*a,'rgba(255,226,160,.9)')});glow(x,y,r*3,'#ffd98a',.55*a)};
const tw=(x,y,r,t,s)=>{const w=Math.pow(Math.max(0,Math.sin(t*2.1+s)),6);if(w>.05)star4(x-r*.38,y-r*.42,r*.62*w,.95,'#fff')};
const txt=(s,y,z,t,a,b,f=GT,o=540)=>{const v=eo((t-a)/.5)*(1-io((t-b)/.28));if(v>0)sv(()=>{c.globalAlpha=v;c.translate(0,(1-eo((t-a)/.5))*34);say(s,y,z,f,WSH,o)})};
// ---- golden thread, one stop for every girl
const TY=1070,ty=(x,t)=>TY+46*Math.sin(x/1080*Math.PI)+6*Math.sin(t*1.1+x*.004),T0=i=>Q0+(i-1)*ST;
const STP=[null,['p',GOLD,'اجتهدت…','فأضاءت'],['g',EMER,'تعثّرت…','ثم نهضت'],['g',RUBY,'ساعدت صديقتها…','فأضاءتا معًا'],['g',SAPH,'سألت…','ولم تخجل'],['p',ROSE,'تحسّنت…','خطوةً خطوة']];
const cam=t=>{let p=0;for(let i=1;i<6;i++)p+=q3((t-T0(i)+.35)/.8);return p*1080};
const line=(f,a,b,w,al=1)=>sv(()=>{c.globalAlpha*=al;c.lineCap='round';c.beginPath();for(let x=a;x<=b;x+=12)c.lineTo(x,f(x));c.shadowColor='rgba(20,0,10,.6)';c.shadowBlur=14;c.shadowOffsetY=10;c.strokeStyle='#b97a1c';c.lineWidth=w;c.stroke();c.shadowColor='transparent';c.strokeStyle='#ffe7a0';c.lineWidth=w*.45;c.stroke()});
function thread(t){const m=cam(t),y=x=>ty(x-m,t),out=q3((t-C+.1)/.7),al=1-out;if(al<=0)return;
 sv(()=>{c.globalAlpha=al;line(y,-20,W+20,9);
 for(let k=-90;k<12;k++){const wx=540+k*64+32,sx=wx+m;if(sx<-40||sx>W+40)continue;const n=Math.round((540-wx)/1080),off=Math.abs(wx-(540-n*1080));if(n>=0&&n<=5&&off<(n==0?470:n==3?400:n==5?330:250))continue;const g=mod(k,2);bead(sx,y(sx),25,g?'g':'p',g?JG[mod(k*5+1,6)]:PG[mod(k*3,8)]);tw(sx,y(sx),30,t,k*1.9)}
 // the question
 if(m<1080){const a=eo((t-.35)/.7),b=eo((t-1.85)/.7),p=1+.03*Math.sin(t*2);shine(790+m,y(790+m),170,t,a*(1-.5*b));big(790+m,y(790+m),172*p,'p',PEAR,.35+.65*a);tw(790+m,y(790+m),172,t,1);if(b>0)shine(290+m,y(290+m),170,t+3,b);big(290+m,y(290+m),172*(1+.03*Math.sin(t*2+2)),'g',AMET,.3+.7*b,.03*Math.sin(t));if(b>0)tw(290+m,y(290+m),172,t,3)}
 for(let i=1;i<6;i++){const x=540-i*1080+m;if(x<-700||x>1780)continue;const u=t-T0(i)-.45,[k,P]=STP[i],y0=y(x),sec=SE[i];
  if(i==1){const l=eo((u-sec)/.5);shine(x,y0,180,t,l);big(x,y0,178*(1+.1*Math.sin(Math.PI*cl((u-sec)/.5))),k,P,l);if(l>.5)tw(x,y0,178,t,0);burst(x,y0,(u-sec)/1.1,50,700,SPK)}
  if(i==2){// slips, falls, bounces, climbs back
   const g=430;let d=0,r=0;if(u>.35){const v=u-.35;if(v<.42)d=g*(v/.42)**2;else if(v<.72){const q=(v-.42)/.3;d=g-90*4*q*(1-q)}else if(v<.88){const q=(v-.72)/.16;d=g-24*4*q*(1-q)}else d=g*(1-pop((u-sec-.05)/.6));r=d/g*-.9}
   const l=u<.35?1:u<sec?lp(1,.15,cl((u-.35)/.4)):lp(.15,1,eo((u-sec)/.6)),yy=y0+d;if(d>40){c.fillStyle=rg(x,y0+g+165,230,[[0,'rgba(20,0,10,.55)'],[1,'rgba(20,0,10,0)']]);c.save();c.translate(0,(y0+g+165)*.8);c.scale(1,.2);c.fillRect(x-240,y0+g-75,480,480);c.restore()}
   shine(x,yy,180,t,u>sec?eo((u-sec-.3)/.5):0);if(u>sec&&u<sec+.5)for(let j=0;j<12;j++)star4(x+(R(j)-.5)*200,yy+170+j*16,24*(1-j/12),.8,'#ffe9a8');big(x,yy,168,k,P,l,r);if(u>sec+.5)tw(x,yy,168,t,0);burst(x,y0,(u-sec-.4)/1.1,46,680,SPK)}
  if(i==3){const l=eo((u-sec-.1)/.5),x1=x+185,x2=x-185;shine(x1,y0,150,t,1-.3*l);shine(x2,y0,150,t+4,l);big(x1+Math.sin(Math.PI*cl((u-.4)/.5))*-34,y0,158,'g',RUBY,1);big(x2,y0,158,'p',PEAR,.06+.94*l);tw(x1,y0,158,t,0);if(l>.5)tw(x2,y0,158,t,2);
   if(u>sec-.9&&u<sec+.35){const f=q=>{const e=q3((q-t+u-sec+.9)/.95);return[lp(x1,x2,e),y0-Math.sin(e*Math.PI)*250,26]};comet(f,t,GOLD,1-io((u-sec)/.3))}burst(x2,y0,(u-sec-.1)/1.1,50,680,SPK)}
  if(i==4){const l=eo((u-sec)/.5);for(let j=0;j<5;j++){const v=cl((u-.2-j*.17)/1.2);if(v>0&&v<1)sv(()=>{c.globalAlpha*=Math.sin(Math.PI*v);c.translate(x+[0,-190,180,-90,110][j],y0-150-v*150);c.rotate(Math.sin(t*2+j)*.18);const z=[120,84,90,64,70][j];say('؟',z*.3,z,GT,WSH,0)})}shine(x,y0,180,t,l);big(x,y0-24*Math.sin(Math.PI*cl((u-.15)/.5)),172,k,P,.3+.7*l,.05*Math.sin(t*2));if(l>.5)tw(x,y0,172,t,0);burst(x,y0-60,(u-sec)/1.1,50,700,SPK)}
  if(i==5){// four golden steps, a little larger and brighter on each
   const s=cl((u-.3)/1.9)*4,n=Math.min(3,Math.floor(s)),f=Math.min(1,s-n),px=j=>x+[330,165,-10,-10][Math.min(j,3)]-(j>2?0:0),H0=[420,300,180,0],hp=q3(f),j0=n,j1=Math.min(3,n+1),rr0=j=>[62,86,114,176][j],X1=s<=0?px(0):lp(px(j0),px(j1),hp),rad=lp(rr0(j0),rr0(j1),hp),yb=j=>j==3?y0:y0+H0[j]-rr0(j)+60,Y1=lp(yb(j0),yb(j1),hp)-Math.sin(Math.PI*f)*(n<3?80:0);
   const fade=1-io((u-2.1)/.4);if(fade>0)sv(()=>{c.globalAlpha*=fade;for(let j=0;j<3;j++){const v=pop((u+.25-j*.1)/.4);if(v>0){const xx=px(j),yy=y0+H0[j]+62;sv(()=>{c.translate(xx,yy);c.scale(v,v);c.shadowColor='rgba(20,0,10,.6)';c.shadowBlur=20;c.shadowOffsetY=12;rr(-84,0,168,34,12,GD(0,34));c.shadowColor='transparent';rr(-84,0,168,34,12,null,'#8a5510',2)})}}});
   const done=eo((u-2.1)/.5);shine(x-10*(1-done),y0,180,t,done);big(lp(X1,x,done),Y1,rad,k,P,.25+.25*Math.min(3,s),(1-s/4)*1.2);if(done>.5)tw(x,y0,176,t,0);burst(x,y0,(u-2.05)/1.1,50,700,SPK)}}
 });
 txt('من هي اللؤلؤة؟',520,128,t,.2,3.75);txt('ومن هي الفريدة؟',690,128,t,1.75,3.75);txt('ليست رقمًا في نتيجة…',620,112,t,3.85,T0(1)-.3);
 for(let i=1;i<6;i++){const a=T0(i)+.2,b=T0(i+1)-.32,two=SE[i]+.4,z=i==3?112:138;txt('هي التي',374,66,t,a,b,WT);txt(STP[i][2],560,z,t,a+.3,b);txt(STP[i][3],i==3?705:715,112,t,a+two-.2,b,WT)}}
// ---- the necklace
const NC=[540,650],NS=7,PD=[540,1318];
function neck(){const S=[];let tot=0;for(let j=0;j<NS;j++){const a=246+j*37,b=362+j*38.5,p=[];let L=0,o=null;for(let q=-28;q<=208;q+=.25){const r=q*Math.PI/180,x=NC[0]+Math.cos(r)*a,y=NC[1]+Math.sin(r)*b;if(o)L+=Math.hypot(x-o[0],y-o[1]);p.push([L,x,y]);o=[x,y]}S.push({p,L});tot+=L}
 const n=S.map(s=>Math.floor(443*s.L/tot));for(let j=NS-1;n.reduce((a,b)=>a+b)<443;j=(j+NS-1)%NS)n[j]++;const O=[];let sp=1e9;S.forEach((s,j)=>{const d=s.L/n[j];sp=Math.min(sp,d);for(let i=0,k=0;i<n[j];i++){const l=(i+.5)*d;while(s.p[k][0]<l)k++;O.push({x:s.p[k][1],y:s.p[k][2],j,i,f:i/n[j]})}});
 // pearls and gems alternate along the strands, 223 + the pendant pearl, and 220 gems
 let P=0,G=0;O.forEach((o,m)=>{const g=G<220&&(G/220<=P/223);o.k=g?'g':'p';o.n=g?G++:P++;o.P=g?JG[(o.n*5+o.j)%6]:PG[(o.n*3+o.j)%8];o.h=R(m*3+1)});if(P!=223||G!=220||O.length!=443)throw Error('count '+P+' '+G);
 O.r=Math.min(sp/2,20.5)*.99;O.S=S;const mk=dim=>cvs(W,H,()=>{if(dim)c.filter='brightness(.34) saturate(.4)';const b=cvs(W,H,()=>O.forEach(o=>bead(o.x,o.y,o.r||O.r,o.k,o.P)));c.drawImage(b,0,0)});O.lit=mk(0);O.dim=mk(1);window.CNT=[P+1,G,O.length+1,O.r];return O}
function frame(t,a){if(a<=0)return;sv(()=>{c.globalAlpha=a;[1,-1].forEach(d=>{const x=j=>{const p=NK.S[j].p;return d>0?p[0]:p[p.length-1]},A=x(0),Z=x(NS-1);sv(()=>{c.strokeStyle='#b97a1c';c.lineWidth=10;c.shadowColor='rgba(20,0,10,.6)';c.shadowBlur=14;c.shadowOffsetY=8;c.beginPath();c.moveTo((A[1]+Z[1])/2,(A[2]+Z[2])/2);c.quadraticCurveTo(540+d*330,240,540+d*300,-20);c.stroke();c.shadowColor='transparent';c.strokeStyle='#ffe7a0';c.lineWidth=4.5;c.stroke()});
  NK.S.forEach(s=>{c.strokeStyle='rgba(236,186,90,.75)';c.lineWidth=3;c.beginPath();s.p.forEach(q=>c.lineTo(q[1],q[2]));if(d>0)c.stroke()});
  sv(()=>{c.lineCap='round';c.shadowColor='rgba(20,0,10,.6)';c.shadowBlur=16;c.strokeStyle=GD(300,520);c.lineWidth=34;c.beginPath();c.moveTo(A[1]-d*12,A[2]);c.lineTo(Z[1]+d*6,Z[2]);c.stroke()});gstar((A[1]+Z[1])/2,(A[2]+Z[2])/2,34,t*.3*d)});
  sv(()=>{c.strokeStyle=GD(PD[1]-70,PD[1]+70);c.lineWidth=7;c.beginPath();c.moveTo(540,PD[1]-104);c.lineTo(540,PD[1]-62);c.stroke()})})}
const socket=(t,a)=>{if(a>0)sv(()=>{c.globalAlpha=a;c.setLineDash([12,13]);c.lineDashOffset=-t*30;c.strokeStyle='#ffe7a0';c.lineWidth=5;c.beginPath();c.arc(...PD,58,0,7);c.stroke()})};
function necklace(t){const u=t-C;if(u<-.1)return;const fr=eo((u-.1)/1),gone=t>X+.25&&t<RT,ds=eo((t-X-.45)/.8);shine(540,780,260,t,.75*eo((u-2.6)/1)*(1-.95*ds*(t<RT?1:1-eo((t-RT)/.8))));
 sv(()=>{c.globalAlpha=.55*fr;c.fillStyle=rg(540,800,640,[[0,'rgba(28,0,16,.85)'],[.7,'rgba(28,0,16,.55)'],[1,'rgba(28,0,16,0)']]);c.fillRect(-100,100,1280,1400)});frame(t,fr);
 let n=0;const D=2.5;if(u<D+1.1){const sp=[];NK.forEach((o,m)=>{const v=(u-.15-o.h*D*.5-Math.abs(o.f-.5)*-.6-.3)/1.15;if(v<=0)return;if(v>=1){n++;bead(o.x,o.y,NK.r*(1+.5*Math.max(0,1-(v-1)*4)),o.k,o.P);return}const e=q3(v),a=o.h*40+m,R0=1250,sx=540+Math.cos(a)*R0*.8,sy=800+Math.sin(a)*R0,z=Math.sin(Math.PI*e);bead(lp(sx,o.x,e)+z*Math.cos(a+1.6)*170,lp(sy,o.y,e)+z*Math.sin(a+1.6)*170,lp(30,NK.r,e),o.k,o.P);if(m%9==0)sp.push([lp(sx,o.x,e)+z*Math.cos(a+1.6)*170,lp(sy,o.y,e)+z*Math.sin(a+1.6)*170])});sp.forEach(p=>star4(...p,26,.9,'#fff'))}
 else{n=443;const d=t<X?0:t<RT?ds:1;if(d<1||t>=RT)0;if(d>0)c.drawImage(NK.dim,0,0);if(t<RT)sv(()=>{c.globalAlpha=1-d;c.drawImage(NK.lit,0,0)});else{const r=eo((t-RT)/1.1)*1500;if(r<1400)sv(()=>{c.beginPath();c.arc(...PD,r,0,7);c.clip();c.drawImage(NK.lit,0,0)});else c.drawImage(NK.lit,0,0);if(r<1400)sv(()=>{c.globalCompositeOperation='screen';c.globalAlpha=1-r/1500;c.strokeStyle='#ffe9a8';c.lineWidth=26;c.beginPath();c.arc(...PD,r,0,7);c.stroke()})}
  if(d<.3||t>RT+.5)NK.forEach((o,m)=>{const w=Math.pow(Math.max(0,Math.sin(t*1.5-o.f*6.28-o.j*.35)),20);if(w>.5&&m%5==0)star4(o.x-4,o.y-5,26*w,.95,'#fff');if(t>E){const v=mod(t-E,6.1)/1.7,z=Math.abs(o.x/1080+.25*(o.y-300)/1000-v*1.35);if(z<.06)bead(o.x,o.y,NK.r*(1+.45*(1-z/.06)),o.k,o.P)}})}
 // the pendant is one girl
 let px=PD[0],py=PD[1],pr=56,pl=1,show=pop((u-3.1)/.5);if(t>=X&&t<RT){const v=t-X-.1;if(v>0){const q=Math.min(1,v/.9);px+=-260*q*q;py+=900*q*q-60*Math.sin(Math.PI*Math.min(1,q*2));pl=1-.5*q}const back0=t-(RT-.95);if(back0>0){const f=x=>{const e=q3((x-RT+.95)/.95);return[540+Math.sin(e*Math.PI)*360,lp(-120,PD[1],e),44]};if(back0<.95){comet(f,t,PEAR,1);const h=f(t);big(h[0],h[1],56,'p',PEAR,1)}show=0}else if(v>1)show=0}
 if(t>X&&t<RT)socket(t,eo((t-X-.5)/.5));if(show>0){if(t<X||t>=RT)glow(px,py,190,'#ffd98a',.6);sv(()=>{c.strokeStyle=GD(py-70,py+70);c.lineWidth=8*show;c.beginPath();c.arc(px,py,pr*show*1.1,0,7);c.stroke()});big(px,py,pr*show*(1+.25*Math.max(0,1-Math.abs(t-RT-.15)*5)),'p',PEAR,pl);if(t<X||t>RT)tw(px,py,pr*1.3,t,1);if(u>3.4&&t<X||t>=RT)n=444}
 burst(540,820,(u-3.5)/1.2,80,950,SPK);burst(...PD,(t-RT)/1.2,90,1000,SPK);if(t>RT)conf(t,t-RT-.2);
 if(u>.5){const s=t<X?1+.08*Math.max(0,1-Math.abs(u-3.55)*4):1+.16*Math.max(0,1-Math.abs(t-RT-.1)*4);sv(()=>{c.globalAlpha=eo((u-.5)/.4)*(t>X+.5&&t<RT?.72:1);c.translate(540,760);c.scale(s,s);const w=io((t-M2-2.85)/.4)*(1-io((t-E2+.1)/.4)),A=c.globalAlpha;c.globalAlpha=A*(1-w);say(String(n),40,190,t>X+.5&&t<RT?[[0,'#e9dfe4'],[1,'#b9a4ae']]:GT,WSH,0);say('طالبة',128,70,WT,WSH,0);if(w>0){c.globalAlpha=A*w;const q=.8+.2*back((t-M2-2.85)/.5);c.scale(q,q);say('الفصل',-10,124,GT,WSH,0);say('الثاني',122,124,GT,WSH,0)}})}
 const Y1=1500,Y2=1630;txt('كلُّكنّ… لآلئ وفرائد',Y1,108,t,C+5.45,X-.25);txt('224 لؤلؤة و220 فريدة',Y2,76,t,C+7.8,X-.25,WT);
 txt('ولو غابت حبّةٌ واحدة…',Y1,96,t,X+.3,RT-.35,WT);txt('خفَتَ بريقُ العِقد كلِّه',Y2,92,t,X+2.45,RT-.35,[[0,'#f4e6ec'],[1,'#cfb3c0']]);
 txt('فلا يكتملُ العِقدُ… إلا بكِ',Y1+50,108,t,RT+.25,E-.25);
 txt('مهما كانت نتائجُكنّ…',Y1,104,t,E+.1,M2-.3,WT);txt('أنتنّ لآلئُ وفرائدُ أم مالك',Y2,100,t,E+2.2,M2-.25);txt('ونحنُ على يقينٍ تامّ…',Y1,104,t,M2+.1,E2-.3,WT);txt('بأنّ القادمَ أجملُ وأفضل',Y2,104,t,M2+2.05,E2-.25);burst(540,760,(t-M2-4.1)/1.2,80,950,SPK);burst(540,820,(t-E-2.2)/1.2,70,950,SPK);txt('أربعمئةٍ وأربعٌ وأربعون طالبة',Y1,88,t,E2+.1,GG-.25);txt('في عِقدٍ واحد',Y2,108,t,E2+3.5,GG-.25,WT);txt('بارك الله جهودكنّ',Y1,112,t,GG+.05,PR-.25);txt('صغيرات أم مالك',Y2,104,t,GG+2.15,PR-.25,WT);burst(540,820,(t-GG-.3)/1.2,70,950,SPK);if(t>GG)conf(t,t-GG-.2);
 {const v=pop((t-PR)/.5);if(v>0)sv(()=>{const q=v*(1+.02*Math.sin(t*3));c.translate(540,1560);c.scale(q,q);say('نفخر بكنّ',44,176,GT,WSH,0)})}txt('مدرسة أم مالك الأنصارية للبنات (5-6)',1706,46,t,PR+.35,99,WT);burst(540,1540,(t-PR-.05)/1.1,70,950,SPK)}
draw=t=>{start();c.direction='rtl';silk(t);dust(t,46,.65);if(t<C+.8)thread(t);necklace(t);start();white(1-t/.35)};
}
