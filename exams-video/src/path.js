text=eval('('+text.toString().replaceAll('px RQ, TL`','px AR, AL, TL`').replaceAll('px RQ`','px AR, AL, TL`')+')');
async function setup(){for(const [n,u] of [['AR','am-ar.woff2'],['AL','am-la.woff2']]){const f=new FontFace(n,`url(${u})`,{weight:700});await f.load();document.fonts.add(f)}await document.fonts.ready}
bar=()=>{const y=1765,h=70,B='@ahlamtrainer',bl='#0a4fb0';c.font='700 38px TL';c.textBaseline='middle';c.direction='ltr';const wb=c.measureText(B).width,w=wb+138+92,x=(W-w)/2;
 c.shadowColor='rgba(5,12,45,.35)';c.shadowBlur=18;c.shadowOffsetY=4;rr(x,y-h/2,w,h,h/2,'rgba(255,255,255,.96)');c.shadowColor='transparent';rr(x,y-h/2,w,h,h/2,null,'#ffb800',3);
 c.fillStyle=bl;c.textAlign='left';c.fillText(B,x+46+138,y+2);c.strokeStyle=bl;c.lineWidth=3;c.lineCap=c.lineJoin='round';let i=x+44;c.beginPath();c.roundRect(i,y-15,30,30,9);c.stroke();c.beginPath();c.arc(i+15,y,7,0,7);c.stroke();c.beginPath();c.arc(i+23,y-8,2,0,7);c.fill();
 i+=44;c.lineWidth=2.8;c.beginPath();c.moveTo(i+1,y-13);c.lineTo(i+7.5,y-13);c.lineTo(i+27,y+13);c.lineTo(i+20.5,y+13);c.closePath();c.stroke();c.beginPath();c.moveTo(i+26,y-13);c.lineTo(i+15.7,y-2);c.moveTo(i+12,y+2.2);c.lineTo(i+2,y+13);c.stroke();
 i+=42;c.lineWidth=5;c.beginPath();c.arc(i+9,y+6,7.5,0,6.3);c.stroke();c.beginPath();c.moveTo(i+16.5,y+6);c.lineTo(i+16.5,y-15);c.quadraticCurveTo(i+18,y-6,i+27,y-5);c.stroke()};
// «2026… شكرًا / 2027… أهلًا» — 85s personal reel, 1080x1920. Narration time w → film time T(w)
const T=w=>.6+w/1.05, mod=(a,n)=>((a%n)+n)%n;
const SS=[0];for(let i=1;i<=2700;i++){let t=i/30,v=150*io(seg(t,0,1.5))*(1-.35*io(seg(t,25,26.5))*(1-io(seg(t,31,33))))*(1-io(seg(t,55.8,57.6)))+112*io(seg(t,58.2,59.2))*(1-io(seg(t,64.6,65.8)));SS.push(SS[i-1]+v/30)}
const S=t=>{let f=cl(t,0,89.9)*30,i=Math.floor(f);return lp(SS[i],SS[i+1],f-i)};
const P1=S(57)+90,P2=P1+7*104,SW=104,SH=50,GY=1500;
const bump=p=>.16*p+20*Math.sin(p/230)+7*Math.sin(p/71);
const hs=p=>p<P1-300?bump(p):p<P1?bump(P1-300)+(p-P1+300)*.02:p<P2?bump(P1-300)+6+(p-P1)/SW*SH:bump(P1-300)+6+7*SH;
const hh=p=>p>=P1&&p<P2?bump(P1-300)+6+(Math.floor((p-P1)/SW)+1)*SH:hs(p);
let s0=0,cam=0;const gy=x=>GY-(hh(s0+540-x)-cam),X=(ta,off=0)=>540-(S(ta)+off-s0);
function skyY(t,d,st){c.fillStyle=lg(0,0,0,1500,[[0,mk(['#070d33','#2b3a86','#3f8fe0'],d)],[.4,mk(['#1b2869','#9a6bb0','#93cbf4'],d)],[.72,mk(['#4b4697','#f39a86','#ffe0b8'],d)],[1,mk(['#8a5c9d','#ffd08a','#fff0cf'],d)]]);c.fillRect(-300,-600,1680,2800);
 let n=1-io(d*1.8);if(n>0)for(let i=0;i<190;i++){let y=R(i+300)*1150;c.globalAlpha=n*(1-y/1300)*(.35+.65*Math.abs(Math.sin(t*1.3+i)))*(1-st*.8);c.fillStyle=i%4?'#fff':'#ffe9b8';c.beginPath();c.arc(R(i+100)*1500-200,y,.9+R(i+500)*2.2,0,7);c.fill();if(i%21==0)star4(R(i+100)*1500-200,y,13,1)}c.globalAlpha=1;
 if(n>0)sv(()=>{c.globalAlpha=n*(1-st*.85)*io(seg(t,5.6,7.2))*(1-io(seg(t,45.8,47)));glow(865,860,260,'#ffe9b8',.7);moon(865,860,62)});
 if(d>.15){let u=io(seg(d,.15,1)),sy=lp(1330,lp(930,850,io(seg(t,74,79))),u);glow(540,sy,980,'#ffcf86',u);sv(()=>{c.translate(540,sy);c.rotate(t*.04);c.globalAlpha=.17*u;c.fillStyle='#fff6d2';for(let i=0;i<16;i++){c.rotate(Math.PI/8);c.beginPath();c.moveTo(0,0);c.lineTo(1900,-115);c.lineTo(1900,115);c.fill()}});c.fillStyle=rg(540,sy,150,[[0,'#fffef4'],[.8,'#ffeaa6'],[1,'#ffd873']]);c.beginPath();c.arc(540,sy,146,0,7);c.fill()}
 for(let i=0;i<10;i++){let dep=.5+R(i+70)*.9,x=mod(R(i+20)*1900+s0*.05*dep+t*9,1900)-400,y=130+1000*R(i+31);for(let b=0;b<8;b++){let bx=x+(b-3.5)*56*dep,by=y+Math.sin(b*2.1+i)*16,r=(66+52*Math.sin((b+.5)/8*Math.PI))*dep;c.fillStyle=rg(bx,by,r,[[0,mk(['#6a62b0','#ffc0a8','#ffffff'],d,lp(.30,.72,d))],[1,mk(['#6a62b0','#ffc0a8','#ffffff'],d,0)]]);c.fillRect(bx-r,by-r,2*r,2*r)}}}
function ridge(sp,y,am,per,A,B,sd,d,rough){c.beginPath();c.moveTo(-300,2300);for(let x=-300;x<=1380;x+=10){let u=x-s0*sp+sd*997;c.lineTo(x,y+s0*sp*.05-(Math.abs(mod(u/per,2)-1)*rough+Math.sin(u/per*2.3+sd)*.2+Math.sin(u/31)*.02)*am)}c.lineTo(1380,2300);c.closePath();c.fillStyle=lg(0,y-am,0,y+am,[[0,mk(A,d)],[1,mk(B,d)]]);c.fill()}
function palmY(x,y,s,col,t,i,w){sv(()=>{c.translate(x,y);c.scale(s,s);c.strokeStyle=col;c.lineCap='round';c.lineWidth=11;c.beginPath();c.moveTo(0,30);c.quadraticCurveTo(10+w*10,-90,w*26,-190);c.stroke();c.lineWidth=6.5;for(let a=0;a<10;a++){let g=-Math.PI*a/9,q1=Math.sin(t*(1.4+w*4)+i+a)*(4+w*6);c.beginPath();c.moveTo(w*26,-190);c.quadraticCurveTo(w*26+Math.cos(g)*52+w*20,-192+Math.sin(g)*54-16,w*26+Math.cos(g)*92+q1+w*44,-184+Math.sin(g)*44+34);c.stroke()}})}
function ground(t,d,fl){
 c.beginPath();c.moveTo(-300,2400);for(let x=-300;x<=1380;x+=6)c.lineTo(x,GY-(hs(s0+540-x)-cam)+6);c.lineTo(1380,2400);c.closePath();c.fillStyle=lg(0,1400,0,2000,[[0,mk(['#3c3a80','#b9798a','#8fc98e'],d)],[.25,mk(['#2a2a66','#8d5a80','#5fae86'],d)],[1,mk(['#141642','#4a2f60','#3a8a78'],d)]]);c.fill();
 // path ribbon
 c.beginPath();for(let x=-300;x<=1380;x+=8)c.lineTo(x,GY-(hs(s0+540-x)-cam)+4);for(let x=1380;x>=-300;x-=8)c.lineTo(x,GY-(hs(s0+540-x)-cam)+46+8*Math.sin((x-s0)/90));c.closePath();c.fillStyle=lg(0,1450,0,1600,[[0,mk(['#8f86c8','#ffd0a0','#ffe9c0'],d)],[1,mk(['#5a5298','#d99a86','#efc890'],d)]]);c.fill();
 for(let i=0;i<40;i++){let p=Math.floor(s0/90)-9+i,x=540-(p*90-s0)+R(p)*40;if(x<-300||x>1380||p*90>P1-60&&p*90<P2)continue;let y=GY-(hs(s0+540-x)-cam)+70+R(p+9)*190;c.fillStyle=mk(['#4d4a94','#a8708a','#78bd8c'],d);c.beginPath();c.ellipse(x,y,16+R(p+3)*30,8+R(p+3)*13,0,0,7);c.fill()}
 // flowers bloom with gratitude
 for(let p=Math.floor((s0-900)/34);p<(s0+900)/34;p++){let pp=p*34+R(p)*24;if(pp>P1-70&&pp<P2+20)continue;let x=540-(pp-s0),b=back(cl((fl-(R(p+5)*.45+Math.abs(x-540)/2400))*2.4));let front=R(p+2)>.5,y=GY-(hs(pp)-cam)+(front?64+R(p+8)*150:4);let l=26+R(p+7)*34;c.strokeStyle=mk(['#4b5fa0','#7a8f7a','#3f9a6a'],d);c.lineWidth=4.5;c.lineCap='round';let sw=Math.sin(t*1.6+p)*4;c.beginPath();c.moveTo(x,y);c.quadraticCurveTo(x+2,y-l*.6,x+sw,y-l);c.stroke();if(b>.03)sv(()=>{c.translate(x+sw,y-l);c.scale(b,b);const q1=['#ffb800','#ff7f9c','#ffffff','#7fb4ff','#ffd0dc'][mod(p,5)];for(let k=0;k<6;k++){c.rotate(Math.PI/3);c.fillStyle=q1;c.beginPath();c.ellipse(0,-10,6.5,11,0,0,7);c.fill()}c.fillStyle=mod(p,5)==0?'#fff':'#ffb800';c.beginPath();c.arc(0,0,6,0,7);c.fill()})}
 // steps made of everything learned
 for(let i=0;i<7;i++){let x1=540-(P1+i*SW-s0),x0=x1-SW,y=GY-(bump(P1-300)+6+(i+1)*SH-cam);if(x1<-300||x0>1400)continue;for(let j=0;j<=i;j++){let q1=[['#1c66cc','#0a3f94'],['#ffb800','#d98a00'],['#ff7f8e','#cf4a68'],['#35bfae','#168a80']][(i*3+j)%4],yy=y+j*SH,ox=(R(i*7+j)-.5)*12;rr(x0-7+ox,yy,SW+14,SH-3,7,lg(0,yy,0,yy+SH,[[0,q1[0]],[1,q1[1]]]),'#2a2350',3.5);c.fillStyle='#fff6e2';c.fillRect(x0-5+ox+(j%2?0:SW-16),yy+8,24,SH-19);c.fillStyle='rgba(255,255,255,.7)';c.fillRect(x0+26+ox,yy+SH/2-5,46,7)}
  let on=io(seg(s0,P1+i*SW-40,P1+i*SW+40));if(on>0)sv(()=>{c.globalAlpha=on;glow(x0+SW/2,y,90,'#ffe39a',.6);star4(x0+SW/2,y-16,13+4*Math.sin(t*4+i),.9)})}
}

// the traveller: a lantern that goes on by itself, leaving footsteps of light
const SP=62;
function steps(t,d){const kn=Math.floor(s0/SP);for(let k=kn-13;k<=kn;k++){const p=k*SP,age=(s0-p)/SP,x=540+(s0-p),b=back(cl(age*1.6)),al=b*cl(1.15-age/13);if(k<0&&k<-9||al<=0)continue;const y=GY-(hh(p)-cam)+(p>=P1-20&&p<P2+20?7:(mod(k,2)?14:33)),sl=p>=P1-20&&p<P2+20?0:Math.atan((hs(p+20)-hs(p-20))/40);
 sv(()=>{c.globalAlpha=al;glow(x,y,70,'#ffc95e',.75);c.translate(x,y);c.rotate(sl);c.scale(b,b*.5);c.shadowColor='#ffb52e';c.shadowBlur=16;c.fillStyle=mk(['#ffe9a8','#fff0b8','#ffb21f'],d);c.beginPath();c.ellipse(-9,0,19,10.5,0,0,7);c.fill();c.beginPath();c.ellipse(20,0,9.5,8.5,0,0,7);c.fill()});
 if(age<5)for(let i=0;i<3;i++){let u=cl((age-i*.3)/4.5);if(u>0&&u<1)star4(x+(R(k*3+i+50)-.5)*50,y-u*(60+R(k+i+90)*60),7+R(k+i)*7,(1-u)*al)}}}
function lamp(t,d,wind,dua,walk,st){const ph=s0/SP*Math.PI,bob=-Math.abs(Math.sin(ph))*12*walk,sw=Math.sin(ph)*.05*walk+wind*(.16+.07*Math.sin(t*6.3))+Math.sin(t*1.5)*.018,up=dua*150,fl=1+.05*Math.sin(t*12)+.04*Math.sin(t*19)-st*.12*Math.abs(Math.sin(t*9)),y=GY-46-up+bob;
 sv(()=>{c.globalAlpha=.3*(1-dua*.6);c.fillStyle='#140c3a';c.beginPath();c.ellipse(544,GY+10,86*(1-dua*.3),12,0,0,7);c.fill()});
 glow(540,y-150,lp(560,430,d)*(1+dua*.35),'#ffc45c',(lp(.95,.6,d)+dua*.3)*fl);glow(540,GY+4,260,'#ffc45c',.5*fl*(1-dua*.6));
 sv(()=>{c.translate(540,y-352);c.rotate(sw);c.translate(0,352);c.scale(1.08,1.08);const g=lg(-90,0,90,0,[[0,'#a8660f'],[.3,'#ffd873'],[.55,'#f0a81e'],[1,'#8a4d0c']]),o='#5b3208';
  c.strokeStyle=o;c.lineWidth=13;c.beginPath();c.arc(0,-312,25,0,7);c.stroke();c.strokeStyle='#ffcf5a';c.lineWidth=7;c.stroke();
  // dome
  c.beginPath();c.moveTo(-66,-214);c.bezierCurveTo(-66,-258,-22,-262,-9,-288);c.lineTo(9,-288);c.bezierCurveTo(22,-262,66,-258,66,-214);c.closePath();c.fillStyle=g;c.fill();c.strokeStyle=o;c.lineWidth=4;c.stroke();
  c.fillStyle='#fff0b0';for(let i=-2;i<3;i++){c.beginPath();c.ellipse(i*22,-229,5,9,0,0,7);c.fill()}
  rr(-80,-216,160,17,6,g,o,4);
  // glass
  const body=()=>{c.beginPath();c.moveTo(-68,-199);c.lineTo(68,-199);c.lineTo(84,-122);c.lineTo(62,-36);c.lineTo(-62,-36);c.lineTo(-84,-122);c.closePath()};
  body();c.fillStyle=rg(0,-108,120,[[0,'#fffdf0'],[.4,'#ffe48e'],[1,'#ff9f35']]);c.fill();
  // flame
  const f=Math.sin(t*11)*3+wind*16;c.fillStyle='#ff8a1e';c.beginPath();c.moveTo(0,-54);c.bezierCurveTo(-30,-76,-15,-112,f,-158*lp(1,.97,fl));c.bezierCurveTo(16,-112,30,-76,0,-54);c.fill();c.fillStyle='#fffbe0';c.beginPath();c.moveTo(0,-56);c.bezierCurveTo(-15,-72,-8,-94,f*.6,-120);c.bezierCurveTo(9,-94,15,-72,0,-56);c.fill();rr(-12,-56,24,20,3,'#fff6dc','#c98a3a',2);
  // lattice
  sv(()=>{body();c.clip();c.strokeStyle='rgba(122,66,10,.8)';c.lineWidth=4;[-1,1].forEach(q1=>{c.beginPath();c.moveTo(q1*34,-199);c.lineTo(q1*42,-122);c.lineTo(q1*31,-36);c.stroke();[-172,-122,-70].forEach(yy=>{sv(()=>{c.translate(q1*61,yy);c.lineWidth=2.6;c.fillStyle=['rgba(28,102,204,.55)','rgba(220,60,90,.45)','rgba(30,170,150,.5)'][(yy+172)/50|0];[0,Math.PI/4].forEach(a=>sv(()=>{c.rotate(a);c.beginPath();c.rect(-11,-11,22,22);c.fill();c.stroke()}))})})});c.beginPath();c.moveTo(-90,-122);c.lineTo(-42,-122);c.moveTo(42,-122);c.lineTo(90,-122);c.stroke()});
  body();c.strokeStyle=o;c.lineWidth=9;c.lineJoin='round';c.stroke();c.strokeStyle='#ffc94d';c.lineWidth=4.5;c.stroke();
  rr(-74,-40,148,18,6,g,o,4);poly([[-60,-22],[60,-22],[78,0],[-78,0]],g,o,4);[-58,58].forEach(x=>{c.fillStyle='#ffc94d';c.strokeStyle=o;c.lineWidth=3;c.beginPath();c.arc(x,5,8,0,7);c.fill();c.stroke()});
  sv(()=>{c.globalAlpha=.55;c.strokeStyle='#fff';c.lineWidth=5;c.lineCap='round';c.beginPath();c.moveTo(-56,-184);c.lineTo(-68,-126);c.stroke()})});
 // little moths of light keeping company
 for(let i=0;i<9;i++){let a=t*(.7+R(i)*.6)+i*2.1,rx=130+R(i+3)*90,ry=70+R(i+6)*80;star4(540+Math.cos(a)*rx,y-160+Math.sin(a*1.3)*ry,9+5*Math.sin(t*4+i),.85)}}
function sign(x,s,t,ta){let a=back(seg(t,ta-1.4,ta-.7));if(a<=0||x>1400||x<-300)return;let y=gy(x);sv(()=>{c.translate(x,y+8);c.scale(a,a);rr(-9,-240,18,250,4,'#8a5a3c','#3a2350',4);glow(0,-240,200,'#ffcf7a',.45);poly([[-124,-300],[112,-300],[112,-206],[-124,-206],[-160,-253]],'#ffdf9e','#6b3f22',6);c.font='700 56px RQ';c.textAlign='center';c.textBaseline='alphabetic';c.direction='rtl';c.fillStyle='#0a3f94';c.fillText(s,-14,-236)})}
function photo(i,t,ta){let u=t-ta;if(u<0||u>4.6)return;let a=back(cl(u/.8))*(1-io(seg(u,3.2,4.6))),x=[190,560,900,330][i]+Math.sin(t+i)*14,y=[960,860,960,800][i]-u*9+Math.sin(t*1.3+i)*8;sv(()=>{c.translate(x,y);c.rotate([-.13,.05,.14,-.04][i]+Math.sin(t*.9+i)*.03);c.scale(a*.92,a*.92);glow(0,0,190,'#ffd98a',.5);rr(-82,-94,164,196,8,'#fffaf0','#d9b46a',3);rr(-68,-80,136,132,4,[lg(0,-80,0,52,[[0,'#ffb98a'],[1,'#ff7f8e']]),lg(0,-80,0,52,[[0,'#8fd0f5'],[1,'#1c66cc']]),lg(0,-80,0,52,[[0,'#ffe08a'],[1,'#ffb800']]),lg(0,-80,0,52,[[0,'#a7ead8'],[1,'#35bfae']])][i]);c.translate(0,-14);
 if(i==0){c.fillStyle='#fff';c.beginPath();c.moveTo(0,38);c.bezierCurveTo(-74,-12,-38,-62,0,-24);c.bezierCurveTo(38,-62,74,-12,0,38);c.fill()}
 if(i==1){poly([[-50,-26],[0,-12],[0,38],[-50,24]],'#fff','#0a3f94',4);poly([[50,-26],[0,-12],[0,38],[50,24]],'#e8f2ff','#0a3f94',4);star4(0,-36,18,1,'#ffe08a')}
 if(i==2){c.fillStyle='#fff';c.beginPath();c.moveTo(-30,-44);c.lineTo(30,-44);c.quadraticCurveTo(28,10,0,12);c.quadraticCurveTo(-28,10,-30,-44);c.fill();c.fillRect(-5,10,10,20);c.fillRect(-24,28,48,10);c.strokeStyle='#fff';c.lineWidth=7;[-1,1].forEach(s=>{c.beginPath();c.arc(s*31,-24,13,0,7);c.stroke()})}
 if(i==3){poly([[-56,40],[-14,-28],[8,8],[24,-12],[56,40]],'#fff');c.fillStyle='#ffe08a';c.beginPath();c.arc(32,-34,14,0,7);c.fill()}})}
function dove(x,y,s,t,o,al){sv(()=>{c.globalAlpha*=al;c.translate(x,y);c.scale(s,s);let f=Math.sin(t*8+o);glow(0,0,80,'#fff0c0',.35);c.fillStyle='#fff';c.strokeStyle='rgba(130,140,190,.6)';c.lineWidth=2;c.beginPath();c.moveTo(4,0);c.quadraticCurveTo(24,-60*f-14,66,-62*f-8);c.quadraticCurveTo(50,-14*f,20,8);c.closePath();c.fill();c.stroke();c.beginPath();c.moveTo(-46,-4);c.quadraticCurveTo(-34,-20,-16,-10);c.quadraticCurveTo(20,-6,58,14);c.lineTo(48,24);c.quadraticCurveTo(-6,24,-34,6);c.closePath();c.fill();c.stroke();poly([[-46,-4],[-58,0],[-44,3]],'#ffb800');c.beginPath();c.moveTo(0,0);c.quadraticCurveTo(14,-70*f-10,48,-80*f-14);c.quadraticCurveTo(40,-20*f,16,8);c.closePath();c.fillStyle='#f4f1ff';c.fill();c.stroke()})}
function big(s,y,z,a,A,B,gl){if(a<=0)return;sv(()=>{c.globalAlpha=a;glow(540,y,520,gl,.5);c.font=`700 ${z}px AL`;c.direction='ltr';c.textAlign='center';c.textBaseline='alphabetic';c.lineJoin='round';c.strokeStyle='rgba(255,255,255,.9)';c.lineWidth=11;c.shadowColor=gl;c.shadowBlur=40;c.strokeText(s,540,y+z*.31);c.shadowBlur=0;c.fillStyle=lg(0,y-z*.33,0,y+z*.33,[[0,A],[1,B]]);c.fillText(s,540,y+z*.31)})}
// her words, phrase by phrase (narration word times)
const LN=[[2.6,5.1,'عامٌ لم يكن عابرًا'],[5.2,7.45,'كان عامًا مليئًا بالتجارب'],[7.45,8.75,'والتحديات'],[8.75,10.05,'والإنجازات'],[10.1,13.85,'والمحطات التي أعادت','تشكيل رؤيتي للحياة'],[14,16.32,'عامٌ اختبرتُ فيه قوتي'],[16.36,20.27,'واكتشفتُ في نفسي','إمكاناتٍ لم أكن أدركها'],[20.3,22.62,'وخضتُ تجارب استثنائية'],[22.65,25.9,'وصنعتُ ذكريات','تستحق أن تبقى'],[26.05,28.2,'لم يكن كل شيء سهلًا'],[28.22,31.32,'لكنّ كل تجربة أضافت إليّ'],[31.34,34.1,'وكل تحدٍّ صنع مني نسخة'],[34.15,37.1,'أكثر نضجًا ووعيًا وطموحًا'],[37.2,39.3,'ممتنة لكل فرصة'],[39.3,40.82,'ولكل إنجاز'],[40.84,44.2,'ولكل روحٍ جميلة','رافقتني في الطريق'],[44.22,48.4,'وحتى لتلك اللحظات الصعبة','التي علمتني الكثير'],[48.6,50.98,'أما 2027…'],[51,53.44,'فأستقبلك بقلبٍ مطمئن'],[53.45,55.73,'وطموحٍ لا يعرف الحدود'],[55.74,57.32,'وأحلامٍ أكبر'],[57.33,60.8,'ويقينٍ بأن القادم أجمل','بإذن الله'],[61,62.36,'لا أبدأ من الصفر'],[62.38,65.48,'بل أبدأ من حصيلة','كل ما تعلمته'],[65.5,68,'ومن قوة كل ما تجاوزته'],[68.12,71.2,'اللهم عامًا','تتجلى فيه الأمنيات'],[71.22,73.24,'وتتسع فيه الفرص'],[73.26,75.4,'وتزهر فيه مساعينا'],[75.42,77.45,'وتطمئن فيه أرواحنا'],[77.6,81.75,'شكرًا لكل ما كنتِ'],[81.85,99,'أهلًا بكل ما سأكون']];
draw=t=>{start();s0=S(t);cam=hs(s0);
 const st=io(seg(t,24.8,26.8))*(1-io(seg(t,30.6,33))),d=lp(lp(0,.12,io(seg(t,36,46))),1,io(seg(t,46.6,53.5))),fl=seg(t,35.8,41)*.6+.4*io(seg(t,47,51)),dua=io(seg(t,65.6,66.6))*(1-io(seg(t,74.4,75.4))),wind=st+.12;
 const Z=(1+.05*Math.sin(t*.12))*lp(1,.86,io(seg(t,73.8,77))),walk=cl((S(t+.05)-S(t-.05))/11);
 sv(()=>{c.translate(540,GY);c.scale(Z,Z);c.translate(-540,-GY);
  skyY(t,d,st);
  // the years themselves
  big('2026',830,320,io(seg(t,-1.2,.5))*(1-io(seg(t,5,6))),'#ffe9b0','#d99a3a','#ffc46b');
  {let a=io(seg(t,T(48.7),T(49.8)))*(1-io(seg(t,54.3,55.1)));big('2027',lp(970,830,eo(seg(t,T(48.7),T(52)))),330,a,'#1c66cc','#0a3f94','#fff3c0')}
  {let a=io(seg(t,T(77.6),T(78.3))),o=io(seg(t,T(81.3),T(82)));big('2026',840-o*150,330,a*(1-o),'#ffb21f','#c06f00','#fff0c0');big('2027',lp(1000,840,eo(o)),360,o,'#1c66cc','#0a3f94','#fff3c0')}
  ridge(.03,1230,330,330,['#33358a','#8f69a6','#a9c8ea'],['#5a4a9c','#e79a9c','#dfe9f2'],1,d,.8);ridge(.07,1330,260,240,['#28296f','#74508f','#79b5d2'],['#46408c','#c07a90','#bfe3d6'],2,d,.75);
  for(let i=0;i<14;i++){let x=mod(i*171+s0*.2,2394)-500;if(x>1500)continue;palmY(x,1420+R(i)*40,.8+R(i+4)*.5,mk(['#20215c','#5d3f74','#3f9a7c'],d),t,i,st*.9)}
  ridge(.2,1470,90,260,['#2c2c70','#8d5f86','#86cda0'],['#1b1c50','#6b4570','#55a884'],3,d,.5);
  sign(X(T(6.7),130),'تجارب',t,T(6.7));sign(X(T(7.9),300),'تحديات',t,T(8));sign(X(T(9.1),470),'إنجازات',t,T(9.2));
  ground(t,d,fl);
  // light from within
  {let a=io(seg(t,T(14.5),T(16)))*(1-io(seg(t,24.6,25.6)))+io(seg(t,T(31.4),T(33)))*(1-io(seg(t,36,38)))+.9*dua;if(a>0){glow(540,GY-300,430+40*Math.sin(t*2.4),'#ffd27a',.75*a);for(let i=0;i<34;i++){let u=(t*.33+R(i))%1,an=R(i+9)*6.283;star4(540+Math.cos(an)*(70+u*300),GY-300+Math.sin(an)*(60+u*230)-u*90,(7+R(i+3)*12),Math.sin(u*Math.PI)*a)}}}
  steps(t,d);lamp(t,d,wind,dua,walk,st);
  [22.7,23.1,23.6,24.1].forEach((w,i)=>photo(i,t,T(w)-.3));
  // storm
  if(st>0){sv(()=>{c.globalAlpha=st;c.fillStyle='rgba(10,10,45,.42)';c.fillRect(-300,-600,1680,2900);for(let i=0;i<10;i++){let x=mod(i*210+t*120,2100)-450,y=730+R(i)*190;for(let b=0;b<6;b++){let bx=x+(b-2.5)*70,by=y+Math.sin(b*2+i)*22,r=130;c.fillStyle=rg(bx,by,r,[[0,'rgba(62,58,120,.62)'],[1,'rgba(40,40,95,0)']]);c.fillRect(bx-r,by-r,2*r,2*r)}}
   c.strokeStyle='rgba(190,205,255,.5)';c.lineCap='round';for(let i=0;i<120;i++){let u=mod(R(i)+t*(1.1+R(i+5)*.6),1),y=780+u*1100,x=mod(R(i+50)*1700+u*420,1700)-300;c.lineWidth=2+R(i)*2;c.beginPath();c.moveTo(x,y);c.lineTo(x+22,y+56);c.stroke()}});glow(540,GY-200,430,'#ffc766',st*.8)}
  // kindred souls travelling with her
  {let a=io(seg(t,T(40.9),T(42)))*(1-io(seg(t,T(47.5),T(49)))) ;if(a>0)for(let i=0;i<7;i++){let x=lp(1300,[230,390,700,850,300,780,930][i],eo(seg(t,T(40.8)+i*.18,T(43.4)+i*.18)))+Math.sin(t*.8+i)*16,y=[930,1040,900,1010,1130,1140,880][i]+Math.sin(t*1.5+i*2)*14;dove(x,y,.85+R(i)*.4,t,i*1.7,a)}}
  // du'a: birds, petals, light
  if(t>65.4){for(let i=0;i<11;i++){let u=(t-65.6-i*.55)/7.5;if(u<=0||u>=1)continue;dove(lp(1230,-160,u)+Math.sin(i)*40,1180-u*560-R(i)*170+Math.sin(t*1.4+i)*18,.7+R(i+2)*.6,t,i*1.3,1)}}
  if(t>T(73))for(let i=0;i<80;i++){let u=t-T(73)-R(i)*4;if(u<=0)continue;let x=mod(R(i+50)*1500-u*60+Math.sin(u*1.6+i)*40,1500)-200,y=mod(-120+u*(120+R(i+8)*130),2150)-120;sv(()=>{c.globalAlpha=.92;c.translate(x,y);c.rotate(u*1.6+i);c.scale(1,.45+.5*Math.abs(Math.cos(u*2.4+i)));c.fillStyle=['#ffb800','#ff9db2','#ffffff','#ffd0dc','#7fb4ff'][i%5];c.beginPath();c.ellipse(0,0,8,14,0,0,7);c.fill()})}
 });
 const day=t>T(48.5)-.1;{let a=day?io(seg(t,T(50),T(51.5))):1;if(!day){c.fillStyle=rg(540,570,640,[[0,'rgba(8,8,45,.5)'],[.6,'rgba(8,8,45,.24)'],[1,'rgba(8,8,45,0)']]);c.fillRect(0,0,W,H)}else{c.fillStyle=rg(540,570,640,[[0,`rgba(255,255,255,${.35+.4*a})`],[.55,`rgba(255,255,255,${.16+.2*a})`],[1,'rgba(255,255,255,0)']]);c.fillRect(0,0,W,H)}}
 LN.forEach(([a,b,l1,l2],i)=>{let t0=T(a)-.12,t1=T(b)+.02;if(t<t0||t>t1)return;let dur=Math.min(1,(b-a)*.42),z=l2?94:104;text(l1,l2?500:555,z,t0,t1,t,day,l2?dur*.8:dur);if(l2)text(l2,622,z,t0+dur*.7,t1,t,day,dur)});
 finish(t)};
