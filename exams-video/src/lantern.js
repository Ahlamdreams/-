// «الرسالة» — 28s
let SP,PTS=[],N=0,LL=[];
const mod=(a,n)=>((a%n)+n)%n;
function lanternShape(r,on,fl=1){ // origin centre, height ≈ 2r
 const p=()=>{c.beginPath();c.moveTo(-r*.52,r*.95);c.bezierCurveTo(-r*.72,r*.3,-r*.98,-r*.1,-r*.80,-r*.62);c.quadraticCurveTo(-r*.55,-r*1.05,0,-r*1.05);c.quadraticCurveTo(r*.55,-r*1.05,r*.80,-r*.62);c.bezierCurveTo(r*.98,-r*.1,r*.72,r*.3,r*.52,r*.95);c.quadraticCurveTo(0,r*1.10,-r*.52,r*.95);c.closePath()};
 p();c.fillStyle=lg(0,-r,0,r,[[0,'#d9b48c'],[1,'#f3dcb4']]);c.fill();
 sv(()=>{c.globalAlpha*=on;p();c.fillStyle=lg(0,-r,0,r,[[0,'#e8542f'],[.45,'#ff9a35'],[.8,'#ffd66e'],[1,'#fff6cf']]);c.fill();p();c.clip();c.fillStyle=rg(0,r*.62,r*1.25,[[0,`rgba(255,255,235,${.95*fl})`],[.4,'rgba(255,232,150,.55)'],[1,'rgba(255,180,70,0)']]);c.fillRect(-2*r,-2*r,4*r,4*r)});
 c.strokeStyle=on>.5?'rgba(170,60,20,.38)':'rgba(120,80,50,.4)';c.lineWidth=r*.022;[-.5,0,.5].forEach(u=>{c.beginPath();c.moveTo(u*r*.9,r*1.0);c.quadraticCurveTo(u*r*2.1,-r*.1,u*r*.75,-r*1.02);c.stroke()});
 p();c.strokeStyle=on>.5?'rgba(255,225,160,.8)':'#a97b4f';c.lineWidth=r*.03;c.stroke();c.strokeStyle='#8c4a20';c.lineWidth=r*.055;c.beginPath();c.ellipse(0,r*.98,r*.52,r*.09,0,0,7);c.stroke()}
async function setup(){
 SP=document.createElement('canvas');SP.width=SP.height=256;let k=c;c=SP.getContext('2d');c.translate(128,128);c.fillStyle=rg(0,0,126,[[0,'rgba(255,190,90,.60)'],[.4,'rgba(255,140,60,.22)'],[1,'rgba(255,120,50,0)']]);c.fillRect(-128,-128,256,256);lanternShape(56,1);c=k;
 // sample 2027
 const q1=document.createElement('canvas');q1.width=W;q1.height=500;const x=q1.getContext('2d');x.font='700 440px TL';x.textAlign='center';x.textBaseline='middle';x.letterSpacing='14px';x.fillText('2027',W/2,270);const d=x.getImageData(0,0,W,500).data,st=27;let a=[],mnx=1e4,mxx=0,mny=1e4,mxy=0;
 for(let y=6;y<500;y+=st*.9){let o=(Math.round(y/(st*.9))%2)*st/2;for(let X=4+o;X<W;X+=st)if(d[(Math.floor(y)*W+Math.floor(X))*4+3]>140){a.push([X,y]);mnx=Math.min(mnx,X);mxx=Math.max(mxx,X);mny=Math.min(mny,y);mxy=Math.max(mxy,y)}}
 const w=G.tall?910:800,s=w/(mxx-mnx),cy=G.tall?800:510;PTS=a.map(([X,y])=>[540+(X-(mnx+mxx)/2)*s,cy+(y-(mny+mxy)/2)*s]);G.ny=cy;G.nh=(mxy-mny)*s;G.nw=w;G.lr=st*s*.54;
 PTS.sort((a,b)=>b[0]-a[0]||a[1]-b[1]);N=PTS.length;
 let hero=PTS.reduce((m,p,i)=>p[0]>PTS[m][0]-200&&p[1]<PTS[m][1]?i:m,0);G.hero=hero;
 LL=PTS.map((p,i)=>({p,x:R(i+11)*1.16*W-.08*W,s:11.0+R(i+77)*5.6,h:.16+.62*R(i+33),z:.55+R(i+5)*.9}));LL[hero].hero=1;
 G.hz=G.tall?1420:1010;G.gx=540;G.gy=G.tall?1865:1370;G.gs=G.tall?1:.78;G.hold=G.tall?[540,1155]:[540,790];G.hr=(G.tall?120:88)}
const spr=(x,y,r,a=1)=>{if(y<-100||y>H+100)return;c.globalAlpha=a;let s=r*128/56;c.drawImage(SP,x-s,y-s,2*s,2*s);c.globalAlpha=1};
function night(t,g){ // g = camera tilt (px the ground has moved down)
 c.fillStyle=lg(0,0,0,H,[[0,'#070d33'],[.42,'#16266a'],[.72,'#43449a'],[.88,'#9a5f9f'],[1,'#e59a8d']]);c.fillRect(0,0,W,H);
 sv(()=>{c.translate(540,H*.36+g*.12);c.rotate(-.75);for(let i=0;i<26;i++){let x=(R(i)-.5)*W*2.1,y=(R(i+60)-.5)*190,r=130+R(i+20)*210;c.fillStyle=rg(x,y,r,[[0,['rgba(140,130,240,.13)','rgba(230,150,210,.10)','rgba(120,190,255,.11)'][i%3]],[1,'rgba(120,120,240,0)']]);c.fillRect(x-r,y-r,2*r,2*r)}});
 for(let i=0;i<240;i++){let y=mod(R(i+300)*H*1.1+g*.10,H*1.1)-20,a=(.35+.65*Math.abs(Math.sin(t*1.3+i)))*cl(1.25-y/(G.hz+g));if(a<=0)continue;c.globalAlpha=a;c.fillStyle=i%4?'#ffffff':'#ffe9b8';c.beginPath();c.arc(R(i+100)*W,y,.9+R(i+500)*2.2,0,7);c.fill();if(i%23==0)star4(R(i+100)*W,y,13,1)}c.globalAlpha=1;
}
function town(t,g,lit){const k=G.k,hz=G.hz+g;
 // moonlit sea to the horizon
 c.fillStyle=lg(0,hz,0,H,[[0,'#d98f97'],[.25,'#5d4c9c'],[1,'#141d55']]);c.fillRect(0,hz,W,H);
 sv(()=>{c.globalCompositeOperation='screen';for(let i=0;i<70;i++){let u=R(i),y=hz+6+u*u*330*k,x=540+(R(i+9)-.5)*(240+u*900)+Math.sin(t*1.4+i)*14,l=8+u*46;c.globalAlpha=(.25+.6*lit)*Math.abs(Math.sin(t*1.7+i*2));c.strokeStyle=i%3?'#ffc46b':'#fff0c0';c.lineWidth=2+u*4;c.lineCap='round';c.beginPath();c.moveTo(x-l,y);c.lineTo(x+l,y);c.stroke()}});
 // mountains framing the bay
 [['#5a4a92','#7a5a9a',300,.0,190],['#352f74','#4f3f86',230,.6,120]].forEach(([a,b,h,o,per],j)=>{c.beginPath();c.moveTo(-10,hz+8);for(let x=-10;x<=W+10;x+=9){let e=Math.pow(Math.abs(x-540)/540,1.1+j*.5);c.lineTo(x,hz-h*k*e*(.55+.35*Math.abs(mod(x/per+o+j*.4,2)-1)+.12*Math.sin(x/47+j)))}c.lineTo(W+10,hz+8);c.closePath();c.fillStyle=lg(0,hz-h*k,0,hz,[[0,a],[1,b]]);c.fill()});
 // town: two banks of white Omani houses stepping down to the water
 for(let r=0;r<3;r++)for(let i=0;i<9;i++)for(const s of[-1,1]){let u=i/8,x=540+s*(230+ (1-r*.25)*60+u*420)*1,y=hz+(14+r*78+u*24)*k+g*.08*r,id=i*7+r*31+(s>0?100:0),w=(78+R(id)*52)*k*(1+r*.25),h=(66+R(id+1)*88)*k*(1+r*.18);if(r==0&&i<2)continue;
  let A=['#8d83c4','#7a6fb4','#a092cc'][id%3];sv(()=>{rr(x-w/2,y-h,w,h+130*k,3,lg(0,y-h,0,y+20,[[0,A],[1,'#4b4290']]));for(let q1=0;q1<5;q1++){c.fillStyle=A;c.fillRect(x-w/2+q1*w/5+2,y-h-9*k,w/5-5,10*k)}
   if(R(id+2)>.72){c.fillStyle='#b7a9dc';c.beginPath();c.arc(x,y-h-6*k,w*.27,Math.PI,0);c.fill();c.fillRect(x-1.5,y-h-6*k-w*.27-14*k,3,14*k)}
   for(let q1=0;q1<4;q1++){if(R(id+q1*5)<.25)continue;let wx=x-w*.32+(q1%2)*w*.36,wy=y-h+(16+Math.floor(q1/2)*38)*k;rr(wx,wy,w*.2,24*k,[w*.1,w*.1,0,0],['#ffd884','#ffbf5e','#fff0b4'][q1%3])}})}
 // minaret
 sv(()=>{let x=205,y=hz+60*k;c.translate(x,y);c.scale(k,k);rr(-17,-330,34,360,3,lg(-17,0,17,0,[[0,'#b9addf'],[1,'#6d62ab']]));rr(-26,-262,52,12,4,'#cfc4ea');rr(-26,-330,52,12,4,'#cfc4ea');rr(-11,-378,22,50,3,'#b9addf');c.fillStyle='#ffd884';c.beginPath();c.ellipse(0,-380,17,24,0,Math.PI,0);c.fill();c.fillRect(-1.5,-424,3,24);c.beginPath();c.arc(0,-429,6,0,7);c.fill()});
}
function girl(t,g,up,lg1){ // from behind, on the roof terrace
 const s=G.gs,x=G.gx,y=G.gy+g*1.25;if(y-760*s>H)return;
 sv(()=>{c.translate(x,y);c.scale(s,s);
  // parapet + floor
  c.fillStyle=lg(0,-250,0,60,[[0,'#6c5a9f'],[1,'#2c2360']]);c.fillRect(-700,-232,1400,700);for(let i=-9;i<9;i++){rr(i*82-34,-286,60,60,[14,14,0,0],lg(0,-286,0,-226,[[0,'#9c86c4'],[1,'#6c5a9f']]))}
  rr(-700,-236,1400,20,0,'#a993cc');c.strokeStyle='rgba(30,20,70,.35)';c.lineWidth=3;for(let r=0;r<4;r++){c.beginPath();c.moveTo(-700,-190+r*50);c.lineTo(700,-190+r*50);c.stroke()}
  // pots
  [-420,430].forEach((o,i)=>{poly([[o-46,-110],[o+46,-110],[o+32,0],[o-32,0]],'#b3616c','#4a2450',4);for(let j=0;j<11;j++){let a=-Math.PI*(.12+.76*j/10),l=90+R(j+i*9)*60;c.strokeStyle='#2f6c74';c.lineWidth=6;c.lineCap='round';c.beginPath();c.moveTo(o,-108);c.quadraticCurveTo(o+Math.cos(a)*l*.5,-108+Math.sin(a)*l*.8,o+Math.cos(a)*l+Math.sin(t+j)*4,-108+Math.sin(a)*l);c.stroke();c.fillStyle=j%2?'#ff8fa8':'#ffc04a';c.beginPath();c.arc(o+Math.cos(a)*l+Math.sin(t+j)*4,-108+Math.sin(a)*l,9,0,7);c.fill()}});
  if(lg1>0)sv(()=>{c.globalCompositeOperation='screen';c.fillStyle=rg(0,-520,620,[[0,`rgba(255,180,80,${.55*lg1})`],[1,'rgba(255,150,60,0)']]);c.fillRect(-700,-1160,1400,1300)});
  const br=Math.sin(t*1.8)*2,rim=`rgba(255,205,120,${.35+.6*lg1})`;
  // arms (raised → lowered to the heart)
  const ax=lp(92,60,up),ay=lp(-545,-352,up),ex=lp(150,158,up),ey=lp(-430,-290,up);
  [-1,1].forEach(q1=>{c.lineCap=c.lineJoin='round';c.strokeStyle='#17357f';c.lineWidth=52;c.beginPath();c.moveTo(q1*74,-338+br);c.quadraticCurveTo(q1*ex,ey,q1*ax,ay);c.stroke();c.strokeStyle='#2a59b8';c.lineWidth=34;c.stroke();if(up<.6){c.fillStyle='#f0bd98';c.beginPath();c.arc(q1*(ax-6),ay-24,19,0,7);c.fill();c.strokeStyle='#ffb800';c.lineWidth=8;c.beginPath();c.moveTo(q1*ax-24,ay-4);c.lineTo(q1*ax+22,ay-2);c.stroke()}});
  // dress
  c.beginPath();c.moveTo(-88,-352+br);c.quadraticCurveTo(-120,-200,-172,20);c.lineTo(172,20);c.quadraticCurveTo(120,-200,88,-352+br);c.quadraticCurveTo(0,-392,-88,-352+br);c.closePath();c.fillStyle=lg(-170,0,170,0,[[0,'#14306f'],[.5,'#2a5cbd'],[1,'#14306f']]);c.fill();c.strokeStyle='#0c1d4c';c.lineWidth=5;c.stroke();
  c.strokeStyle='rgba(10,25,80,.45)';c.lineWidth=5;[-60,-20,22,64].forEach((o,i)=>{c.beginPath();c.moveTo(o*.55,-230);c.quadraticCurveTo(o*.8+Math.sin(t+i)*3,-100,o*1.55,14);c.stroke()});c.strokeStyle='#ffb800';c.lineWidth=9;c.beginPath();c.moveTo(-160,-22);c.quadraticCurveTo(0,4,160,-22);c.stroke();
  // hijab from behind
  c.beginPath();c.moveTo(0,-548+br);c.bezierCurveTo(92,-548+br,96,-440+br,84,-398+br);c.bezierCurveTo(112,-352,128,-290,118,-246);c.quadraticCurveTo(10,-172+Math.sin(t*1.6)*5,-118,-246);c.bezierCurveTo(-128,-290,-112,-352,-84,-398+br);c.bezierCurveTo(-96,-440+br,-92,-548+br,0,-548+br);c.closePath();c.fillStyle=lg(0,-548,0,-200,[[0,'#fffaf0'],[.5,'#e7dff2'],[1,'#b9aedd']]);c.fill();c.strokeStyle='#6d5f9c';c.lineWidth=4;c.stroke();
  c.strokeStyle='rgba(110,95,160,.45)';c.lineWidth=4;[[-70,-400,-60,-300,-20,-222],[62,-404,60,-300,34,-216],[-30,-392,-10,-310,6,-214]].forEach(a=>{c.beginPath();c.moveTo(a[0],a[1]+br);c.quadraticCurveTo(...a.slice(2));c.stroke()});
  c.strokeStyle=rim;c.lineWidth=7;c.beginPath();c.moveTo(-84,-470+br);c.bezierCurveTo(-78,-540+br,-34,-546+br,0,-546+br);c.bezierCurveTo(34,-546+br,78,-540+br,84,-470+br);c.stroke();
 })}
function desk(t){const k=G.k,py=G.tall?1010:660,px=540,z=1+.05*io(seg(t,0,7));
 c.fillStyle=lg(0,0,W,H,[[0,'#3b2145'],[.5,'#5c3150'],[1,'#2a1a40']]);c.fillRect(0,0,W,H);
 sv(()=>{c.translate(540,py);c.scale(z,z);c.translate(-540,-py);
  for(let i=0;i<9;i++){let y=i*250-200;c.fillStyle=i%2?'rgba(255,190,130,.05)':'rgba(20,5,40,.10)';c.fillRect(-200,y,W+400,250);c.strokeStyle='rgba(20,8,35,.5)';c.lineWidth=5;c.beginPath();c.moveTo(-200,y);c.lineTo(W+200,y);c.stroke();for(let j=0;j<3;j++){c.strokeStyle='rgba(255,190,140,.07)';c.lineWidth=3;c.beginPath();for(let x=-200;x<W+200;x+=40)c.lineTo(x,y+60+j*60+Math.sin(x*.008+i*3+j)*12);c.stroke()}}
  const li=.55+.45*io(seg(t,0,1.4)),lx=G.tall?245:200,ly=G.tall?1470:1060;
  glow(lx,ly,900*k*(1+.02*Math.sin(t*9)),'#ffae52',.75*li);
  // candle light
  sv(()=>{c.translate(lx,ly);c.scale(k,k);c.fillStyle='rgba(15,5,30,.4)';c.beginPath();c.ellipse(20,64,128,44,0,0,7);c.fill();c.fillStyle='#c98b3a';c.beginPath();c.ellipse(0,50,112,38,0,0,7);c.fill();c.strokeStyle='#ffd98a';c.lineWidth=4;c.stroke();rr(-42,-70,84,122,[10,10,26,26],lg(-42,0,42,0,[[0,'#ffe9c4'],[.5,'#fffaf0'],[1,'#e8c08a']]));c.fillStyle='#ffe2a0';c.beginPath();c.ellipse(0,-70,42,13,0,0,7);c.fill();c.strokeStyle='#4a2a30';c.lineWidth=5;c.beginPath();c.moveTo(0,-68);c.lineTo(0,-88);c.stroke();let f=Math.sin(t*11)*4+Math.sin(t*7.3)*3;c.fillStyle='#ffb02e';c.beginPath();c.moveTo(-17,-94);c.quadraticCurveTo(-20,-128,f,-168);c.quadraticCurveTo(24,-124,17,-94);c.quadraticCurveTo(0,-78,-17,-94);c.fill();c.fillStyle='#fffbe0';c.beginPath();c.ellipse(f*.2,-104,8,18,0,0,7);c.fill()});glow(lx,ly-120*k,300*k,'#ffd27a',.9);
  // star confetti on desk
  [[860,1480],[930,1330],[770,1600],[150,1200]].forEach(([x,y],i)=>star4(x,G.tall?y:y*.70+20,20*k,.6,'#ffd98a'));
  // paper → rolled scroll
  const ro=q(seg(t,5.9,7.2)),hw=330*k,hh=300*k,fly=q(seg(t,7.3,8.5));
  sv(()=>{c.translate(px,py);c.rotate(-.035*(1-ro));
   const top=-hh,bot=lp(hh,-hh+ -0,ro),yo=ro*hh*.95;c.translate(0,yo-fly*0);
   if(ro<1){sv(()=>{c.fillStyle='rgba(15,5,30,.35)';c.fillRect(-hw+14,top+18,2*hw,bot-top);c.fillStyle=lg(-hw,top,hw,hh,[[0,'#fffaf0'],[1,'#ffe6bd']]);c.fillRect(-hw,top,2*hw,bot-top);c.strokeStyle='#ffb800';c.lineWidth=4*k;c.strokeRect(-hw+16*k,top+16*k,2*hw-32*k,2*hh-32*k>bot-top?bot-top:2*hh-32*k);c.beginPath();c.rect(-hw,top,2*hw,bot-top);c.clip();
     const ln=[['أُمنيتي للعامِ الجديد',-190,58,.7,2.3,'#0a4fb0'],['أن أتعلَّمَ شيئًا جديدًا كلَّ يوم',-55,50,2.4,3.9,'#4a2a4f'],['وأن أتركَ أثرًا جميلًا',65,54,4.0,5.3,'#4a2a4f']];
     for(let i=0;i<4;i++){c.strokeStyle='rgba(10,79,176,.16)';c.lineWidth=2.5;c.beginPath();c.moveTo(-hw+50*k,(-160+i*120)*k);c.lineTo(hw-50*k,(-160+i*120)*k);c.stroke()}
     let tip=null;ln.forEach(([s,y,z1,a,b,col])=>{let p=seg(t,a,b);if(p<=0)return;c.font=`700 ${z1*k}px RQ`;c.direction='rtl';c.textAlign='center';c.textBaseline='alphabetic';let w=c.measureText(s).width,e=w/2-(w+10)*p;sv(()=>{c.beginPath();c.rect(e,(y-90)*k,w/2-e+20,150*k);c.clip();c.fillStyle=col;c.fillText(s,0,y*k)});if(p<1)tip=[e,(y-8+Math.sin(t*22)*9)*k]});
     if(t>5.2){let h=back(seg(t,5.2,5.7));sv(()=>{c.translate(0,185*k);c.scale(h*k*1.5,h*k*1.5);c.fillStyle='#ff6f86';c.beginPath();c.moveTo(0,18);c.bezierCurveTo(-42,-10,-22,-38,0,-16);c.bezierCurveTo(22,-38,42,-10,0,18);c.fill()})}
     G.tip=tip});
    if(G.tip||t<5.6){let e=G.tip||G.lt||[200*k,-190*k];G.lt=e;let out=q(seg(t,5.3,5.9));sv(()=>{c.translate(e[0]-out*760,e[1]-out*60);c.rotate(-.55);c.scale(k*1.15,k*1.15);poly([[0,0],[-26,-20],[-150,-250],[-120,-258]],'rgba(20,8,40,.20)');poly([[0,0],[-11,-40],[11,-40]],'#f8d7a8','#5a3240',2);poly([[0,0],[-4,-14],[4,-14]],'#0a2a66');rr(-11,-270,11,230,0,'#1c66cc');rr(0,-270,11,230,0,'#0a4fb0');rr(-12,-290,24,22,2,'#ffd766');rr(-11,-318,22,30,7,'#ff8fa3')})}}
   // roll
   if(ro>0){let r=lp(8,40,ro)*k,y=bot,sc=1-fly*.86;sv(()=>{c.translate(0,y+(ro>=1?0:0));if(fly>0){c.translate(0,fly*((G.tall?1155:790)-py-yo+hh+70*k));c.rotate(fly*1.2);c.scale(sc,sc)}c.globalAlpha=1-seg(t,8.3,8.6);c.fillStyle='rgba(15,5,30,.3)';c.fillRect(-hw+10,6,2*hw,r+12);rr(-hw-6,-r,2*hw+12,2*r,r*.6,lg(0,-r,0,r,[[0,'#ffe2b0'],[.4,'#fffaf0'],[1,'#d9a868']]),'#b9803f',3);[-1,1].forEach(s=>{c.fillStyle='#e9c088';c.beginPath();c.ellipse(s*(hw+4),0,r*.42,r,0,0,7);c.fill();c.strokeStyle='#a56d33';c.lineWidth=2.5;c.stroke();c.beginPath();c.ellipse(s*(hw+4),0,r*.2,r*.5,0,0,7);c.stroke()});
     let rb=back(seg(t,7.0,7.5));if(rb>0){rr(-13*k,-r-3,26*k,2*r+6,4,'#1c66cc');c.fillStyle='#1c66cc';sv(()=>{c.translate(0,0);c.scale(rb*k,rb*k);[-1,1].forEach(s=>{c.beginPath();c.ellipse(s*40,-10,40,21,s*.35,0,7);c.fill();poly([[0,0],[s*30,62],[s*52,50]],'#0a4fb0')});c.fillStyle='#ffb800';c.beginPath();c.arc(0,0,14,0,7);c.fill()})}})}
  });
 });
 // lantern slides in from below and receives the scroll
 if(t>6.9){let a=q(seg(t,6.9,7.8)),on=io(seg(t,8.15,8.9)),[hx1,hy1]=G.hold;let y=lp(H+260,hy1,a);if(on>0)glow(hx1,y,lp(200,1100,on)*k,'#ffb050',on);sv(()=>{c.translate(hx1,y);lanternShape(G.hr*lp(1.7,1,io(seg(t,8.4,9.4))),on,.9+.1*Math.sin(t*13))})}
}
draw=t=>{start();const k=G.k;
 const cut=seg(t,8.7,9.3); // desk → roof through the lantern's light
 const rise=t-10.6,lift=io(seg(t,10.5,13.8)),ret=q(seg(t,17.4,21)),g=(H*.62)*lift*(1-ret)+(G.tall?70:50)*ret;
 const form=io(seg(t,20.4,21.6));
 if(cut<1)desk(t);
 if(cut>0)sv(()=>{const roof=()=>{night(t,g);
   // far lanterns drifting for depth
   if(t>11.6)for(let i=0;i<70;i++){let u=t-11.6-R(i+900)*7;if(u<0)continue;let y=G.hz+g*.5-40-u*(26+R(i+901)*44)*k,x=R(i+902)*W+Math.sin(t*.5+i)*18;let a=cl(u)*.8*(1-.55*form)*(y<G.txt+60?.25:1);spr(x,y,(7+R(i+903)*8)*k,a)}
   town(t,g,Math.max(io(seg(t,12,15)),form));
   if(form>0){glow(540,G.ny,G.nw*.72,'#ffab4a',.55*form*(1+.08*Math.sin(t*3)));sv(()=>{c.globalAlpha=form*.55;c.shadowColor='#ff9a3a';c.shadowBlur=60;})}
   // the crowd of wishes
   for(let i=0;i<N;i++){let L=LL[i];if(L.hero)continue;let u=t-L.s;if(u<0)continue;let b=eo(u/5.5),x0=L.x+Math.sin(t*.7+i)*26,y0=lp(H+80,H*L.h,b)-u*5,a=q(seg(t,17.3+R(i+44)*1.7,19.8+R(i+44)*1.5)),x=lp(x0,L.p[0]+Math.sin(t*1.3+i)*2,a),y=lp(y0,L.p[1]+Math.cos(t*1.1+i)*2,a)-Math.sin(a*Math.PI)*70;let r=lp(20*L.z*k*1.3,G.lr,a);let v=(a<.5&&y<G.txt+90*k)?.35:1;spr(x,y,r*(1+.25*Math.sin(Math.PI*seg(t,21.2,21.9))),lp(cl(u*1.5)*v,.92+.08*Math.sin(t*5+i),a))}
   girl(t,g,io(seg(t,10.7,11.8)),Math.max((1-seg(t,10.6,12.4)),form*.8));
   // hero lantern
   {let [hx1,hy1]=G.hold,P=LL[G.hero].p,mx=540+Math.sin(t*.9)*40*io(rise/2),my=lp(hy1,H*.52,io(seg(t,10.6,14)))+Math.sin(t*1.5)*8,a=q(seg(t,19.3,21.3)),x=lp(mx,P[0],a),y=lp(my,P[1],a),r=lp(lp(G.hr,G.hr*.86,io(rise/3)),G.lr*1.25,a);glow(x,y,r*lp(4.2,5,a),'#ffb050',.85);sv(()=>{c.translate(x,y);c.rotate(Math.sin(t*1.2)*.05);lanternShape(r,1,.9+.1*Math.sin(t*13))});
    if(rise>0&&t<20)for(let i=0;i<16;i++){let a1=(t*.5+R(i))%1;star4(x+(R(i+3)-.5)*r*1.6,y+r+a1*210*k,(5+R(i+6)*8)*k,(1-a1)*.8)}}
   // burst when the year completes
   let p=seg(t,21.2,22.6);if(p>0&&p<1)for(let i=0;i<60;i++){let a=R(i)*6.283,d=eo(p)*(200+R(i+7)*420)*k;star4(540+Math.cos(a)*d*1.35,G.ny+Math.sin(a)*d*.7,(7+R(i+2)*13)*k,1-p)}
  };
  if(cut<1){c.globalAlpha=1;c.beginPath();let r=lp(0,H*1.05,q(cut));c.arc(G.hold[0],G.hold[1],r,0,7);c.clip()}roof()});
 let f=Math.sin(Math.PI*seg(t,8.55,9.5));if(f>0)sv(()=>{c.globalCompositeOperation='screen';c.globalAlpha=f;c.fillStyle=rg(...G.hold,H*.75,[[0,'#fff3c8'],[.35,'rgba(255,190,95,.75)'],[1,'rgba(255,140,60,0)']]);c.fillRect(0,0,W,H)});
 {let y=G.txt-34*k;c.globalAlpha=lp(.35,1,cut);c.fillStyle=rg(540,y,560*k,[[0,'rgba(8,8,45,.55)'],[.6,'rgba(8,8,45,.28)'],[1,'rgba(8,8,45,0)']]);c.fillRect(0,0,W,H);c.globalAlpha=1}
 text('كتبتُ أُمنيتي…',G.txt,G.ts,.6,5.4,t,0,1.3);text('خبّأتُها في فانوس',G.txt,G.ts*1.05,5.8,9.4,t,0,1.2);text('وأرسلتُها إلى السماء',G.txt,G.ts*1.05,9.8,13.2,t,0,1.2);
 text('ولم تكن وحدَها…',G.txt,G.ts*1.08,13.6,17.9,t,0,1.2);text('فاجتمعَ الضوء',G.txt,G.ts*1.1,18.4,22.4,t,0,1.2);text('كلُّ عامٍ وأحلامُكم تُضيء',G.txt,G.ts*1.02,22.9,60,t,0,1.3);finish(t)};
