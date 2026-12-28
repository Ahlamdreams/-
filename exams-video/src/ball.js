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
 if(n>0)sv(()=>{c.globalAlpha=n*(1-st*.85)*io(seg(t,5.6,7.2))*(1-io(seg(t,45.8,47)));glow(900,800,260,'#ffe9b8',.7);moon(900,800,58)});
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


// the traveller: a hot-air balloon. local origin = basket floor, envelope radius 190
const PALS=[['#1c66cc','#ffffff','#ffb800','#ffffff'],['#ff7f9c','#fff3f5','#ffd0dc','#fff3f5'],['#35bfae','#f2fffb','#ffe08a','#f2fffb'],['#8a7be0','#faf7ff','#ffc4a0','#faf7ff']];
function balloon(x,y,s,rot,t,d,P,o={}){const lit=o.lit??1,fl=.75+.25*Math.pow(Math.abs(Math.sin(t*1.7+x)),.5)+.05*Math.sin(t*17);
 glow(x,y-330*s,470*s,'#ffc766',lp(.62,.22,d)*lit*fl);
 sv(()=>{c.translate(x,y-340*s);c.rotate(rot);c.scale(s,s);c.translate(0,340);
  const cy=-340,Rr=190,edge=k=>{c.moveTo(0,cy-Rr);c.bezierCurveTo(k*Rr*1.32,cy-Rr,k*Rr*1.36,cy+Rr*.36,k*46,cy+Rr*1.22)},env=()=>{c.beginPath();c.moveTo(0,cy-Rr);c.bezierCurveTo(Rr*1.32,cy-Rr,Rr*1.36,cy+Rr*.36,46,cy+Rr*1.22);c.lineTo(-46,cy+Rr*1.22);c.bezierCurveTo(-Rr*1.36,cy+Rr*.36,-Rr*1.32,cy-Rr,0,cy-Rr);c.closePath()};
  // ropes
  c.strokeStyle='#6b4a30';c.lineWidth=3.5;[[-44,-44],[-16,-18],[16,18],[44,44]].forEach(([a,b])=>{c.beginPath();c.moveTo(a,cy+Rr*1.22);c.lineTo(b,-66);c.stroke()});
  // gores
  env();c.fillStyle=P[0];c.fill();sv(()=>{env();c.clip();const ks=[-1,-.74,-.4,0,.4,.74,1];const ed=[-1,-.86,-.58,-.2,.2,.58,.86,1];for(let i=0;i<7;i++){c.beginPath();const a=ed[i],b=ed[i+1];c.moveTo(0,cy-Rr-2);c.bezierCurveTo(a*Rr*1.34,cy-Rr,a*Rr*1.38,cy+Rr*.36,a*48,cy+Rr*1.23);c.lineTo(b*48,cy+Rr*1.23);c.bezierCurveTo(b*Rr*1.38,cy+Rr*.36,b*Rr*1.34,cy-Rr,0,cy-Rr-2);c.closePath();c.fillStyle=[P[2],P[1],P[0],P[2],P[0],P[1],P[2]][i];c.fill();c.strokeStyle='rgba(20,30,80,.28)';c.lineWidth=2.5;c.stroke()}
   // embroidered band
   const by=cy-6;c.beginPath();c.moveTo(-210,by-26);c.quadraticCurveTo(0,by+22,210,by-26);c.lineTo(210,by+22);c.quadraticCurveTo(0,by+74,-210,by+22);c.closePath();c.fillStyle='#fffaf0';c.fill();c.strokeStyle=P[2];c.lineWidth=5;c.stroke();for(let i=-5;i<6;i++){let q1=i/5.2,xx=Math.sin(q1*1.45)*182,yy=by+24-24*q1*q1;sv(()=>{c.translate(xx,yy);c.scale(Math.cos(q1*1.35)*.95+.05,1);c.fillStyle=i%2?P[2]:P[0];[0,Math.PI/4].forEach(a=>sv(()=>{c.rotate(a);c.fillRect(-10,-10,20,20)}));c.fillStyle='#fff';c.beginPath();c.arc(0,0,4.5,0,7);c.fill()})}
   // volume + inner light
   c.fillStyle=lg(-200,0,200,0,[[0,'rgba(255,255,255,.34)'],[.35,'rgba(255,255,255,.05)'],[.7,'rgba(20,20,80,.10)'],[1,'rgba(20,20,80,.42)']]);c.fillRect(-260,cy-Rr-10,520,480);c.fillStyle=lg(0,cy-Rr,0,cy+Rr*1.2,[[0,`rgba(14,16,70,${lp(.42,0,d)})`],[.55,`rgba(255,200,90,${.10*lit})`],[1,`rgba(255,190,70,${.72*lit*fl})`]]);c.fillRect(-260,cy-Rr-10,520,480)});
  env();c.strokeStyle='#1c2c66';c.lineWidth=5;c.stroke();rr(-50,cy+Rr*1.22-6,100,15,5,P[2],'#1c2c66',4);
  // burner
  if(lit>0){sv(()=>{c.globalAlpha=lit;glow(0,-92,90,'#ffb04a',.9*fl);c.fillStyle='#ff9a2e';c.beginPath();c.moveTo(-11,-78);c.quadraticCurveTo(-12,-100,0,-78-46*fl);c.quadraticCurveTo(12,-100,11,-78);c.fill();c.fillStyle='#fff6cf';c.beginPath();c.moveTo(-5,-78);c.quadraticCurveTo(-5,-92,0,-78-24*fl);c.quadraticCurveTo(5,-92,5,-78);c.fill()})}rr(-17,-79,34,12,4,'#8b93ad','#1c2c66',3);
  // basket, carrying what was learned: books and flowers
  if(!o.small){[[-34,'#ff7f8e',30],[-18,'#ffb800',38],[-3,'#35bfae',32]].forEach(([bx,q1,h])=>{rr(bx-7,-56-h*.55,14,h+8,2,q1,'#1c2c66',2.5)});for(let i=0;i<3;i++){let fx=17+i*12,fy=-70-(i%2)*10+Math.sin(t*2+i)*1.5;c.strokeStyle='#3f9a6a';c.lineWidth=3;c.beginPath();c.moveTo(fx-2,-48);c.lineTo(fx,fy);c.stroke();c.fillStyle=['#ff9db2','#fff','#ffd45a'][i];for(let k=0;k<5;k++){c.beginPath();c.arc(fx+Math.cos(k*1.257)*6,fy+Math.sin(k*1.257)*6,4.6,0,7);c.fill()}c.fillStyle='#ffb800';c.beginPath();c.arc(fx,fy,3.6,0,7);c.fill()}}
  const bk=()=>{c.beginPath();c.moveTo(-52,-56);c.lineTo(52,-56);c.quadraticCurveTo(50,-10,40,0);c.lineTo(-40,0);c.quadraticCurveTo(-50,-10,-52,-56);c.closePath()};bk();c.fillStyle=lg(-52,0,52,0,[[0,'#d99a5a'],[.5,'#b87540'],[1,'#7a4726']]);c.fill();sv(()=>{bk();c.clip();c.strokeStyle='rgba(80,40,15,.55)';c.lineWidth=2.5;for(let i=0;i<5;i++)for(let j=0;j<9;j++){c.beginPath();c.arc(-54+j*14+(i%2)*7,-46+i*12,7,Math.PI,0);c.stroke()}});bk();c.strokeStyle='#4a2812';c.lineWidth=4;c.stroke();rr(-57,-64,114,14,7,'#e8b06c','#4a2812',3.5);
  // pennant
  c.fillStyle=P[2];c.strokeStyle='#1c2c66';c.lineWidth=3;c.beginPath();c.moveTo(0,cy-Rr);c.lineTo(0,cy-Rr-34);c.stroke();c.beginPath();c.moveTo(0,cy-Rr-36);c.quadraticCurveTo(22,cy-Rr-42+Math.sin(t*5)*5,46,cy-Rr-26+Math.sin(t*5+1)*6);c.lineTo(0,cy-Rr-15);c.closePath();c.fill();c.stroke()})}
const BY=GY-150;
function traveller(t,d,wind,dua,st){const y=BY-dua*120+Math.sin(t*1.15)*13+st*Math.sin(t*2.7)*16,x=540+Math.sin(t*.5)*12+st*Math.sin(t*1.9)*26,rot=-.035+Math.sin(t*.8)*.02+wind*(.13+.07*Math.sin(t*2.3))*(st>0?1:.3);
 sv(()=>{c.globalAlpha=.24;c.fillStyle='#140c3a';c.beginPath();c.ellipse(x+8,GY+24,120,15,0,0,7);c.fill()});
 for(let i=0;i<46;i++){let u=mod(t*.2+R(i),1);star4(x+50+u*620,y-150+(R(i+8)-.5)*(50+u*300)+Math.sin(t+i)*10+u*70,8+R(i+3)*13,Math.sin(u*Math.PI)*.95,d>.6?'#ffb52a':'#ffe2a0')}
 balloon(x,y,.9,rot,t,d,PALS[0])}
function friends(t,d){const T0=T(40.6);[[170,1010,.40,1],[925,1130,.44,2],[215,1330,.30,3],[880,850,.26,1],[80,830,.22,2]].forEach(([x,y,s,p],i)=>{let a=io(seg(t,T0+i*.35,T0+1+i*.35))*(1-io(seg(t,63,66)));if(a<=0)return;let u=eo(seg(t,T0+i*.35,T0+4+i*.35)),x0=x<540?-160:1240;sv(()=>{c.globalAlpha=a;balloon(lp(x0,x,u)+Math.sin(t*.5+i)*14,lp(y+170,y,u)+230*s+Math.sin(t*.9+i*1.7)*14-Math.max(0,t-58)*24,s,Math.sin(t*.7+i)*.035,t+i*2,d,PALS[p],{small:1})})})}
function sign(x,s,t,ta){let a=back(seg(t,ta-1.4,ta-.7));if(a<=0||x>1400||x<-300)return;let y=gy(x);sv(()=>{c.translate(x,y+8);c.scale(a,a);rr(-9,-240,18,250,4,'#8a5a3c','#3a2350',4);glow(0,-240,200,'#ffcf7a',.45);poly([[-124,-300],[112,-300],[112,-206],[-124,-206],[-160,-253]],'#ffdf9e','#6b3f22',6);c.font='700 56px RQ';c.textAlign='center';c.textBaseline='alphabetic';c.direction='rtl';c.fillStyle='#0a3f94';c.fillText(s,-14,-236)})}
function photo(i,t,ta){let u=t-ta;if(u<0||u>4.6)return;let a=back(cl(u/.8))*(1-io(seg(u,3.2,4.6))),x=[150,215,935,880][i]+Math.sin(t+i)*14,y=[1040,770,1000,750][i]-u*9+Math.sin(t*1.3+i)*8;sv(()=>{c.translate(x,y);c.rotate([-.13,.05,.14,-.04][i]+Math.sin(t*.9+i)*.03);c.scale(a*.92,a*.92);glow(0,0,190,'#ffd98a',.5);rr(-82,-94,164,196,8,'#fffaf0','#d9b46a',3);rr(-68,-80,136,132,4,[lg(0,-80,0,52,[[0,'#ffb98a'],[1,'#ff7f8e']]),lg(0,-80,0,52,[[0,'#8fd0f5'],[1,'#1c66cc']]),lg(0,-80,0,52,[[0,'#ffe08a'],[1,'#ffb800']]),lg(0,-80,0,52,[[0,'#a7ead8'],[1,'#35bfae']])][i]);c.translate(0,-14);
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
 const Z=(1+.05*Math.sin(t*.12))*lp(1,.93,io(seg(t,73.8,77))),walk=cl((S(t+.05)-S(t-.05))/11);
 sv(()=>{c.translate(540,GY+92);c.scale(Z,Z);c.translate(-540,-GY);
  skyY(t,d,st);
  // the years themselves
  big('2026',690,265,io(seg(t,-1.2,.5))*(1-io(seg(t,5,6))),'#ffe9b0','#d99a3a','#ffc46b');
  {let a=io(seg(t,T(48.7),T(49.8)))*(1-io(seg(t,54.3,55.1)));big('2027',lp(780,692,eo(seg(t,T(48.7),T(52)))),270,a,'#1c66cc','#0a3f94','#fff3c0')}
  {let a=io(seg(t,T(77.6),T(78.3))),o=io(seg(t,T(81.3),T(82)));big('2026',690-o*50,270,a*(1-o),'#ffb21f','#c06f00','#fff0c0');big('2027',lp(780,682,eo(o)),275,o,'#1c66cc','#0a3f94','#fff3c0')}
  ridge(.03,1230,330,330,['#33358a','#8f69a6','#a9c8ea'],['#5a4a9c','#e79a9c','#dfe9f2'],1,d,.8);ridge(.07,1330,260,240,['#28296f','#74508f','#79b5d2'],['#46408c','#c07a90','#bfe3d6'],2,d,.75);
  for(let i=0;i<14;i++){let x=mod(i*171+s0*.2,2394)-500;if(x>1500)continue;palmY(x,1420+R(i)*40,.8+R(i+4)*.5,mk(['#20215c','#5d3f74','#3f9a7c'],d),t,i,st*.9)}
  ridge(.2,1470,90,260,['#2c2c70','#8d5f86','#86cda0'],['#1b1c50','#6b4570','#55a884'],3,d,.5);
  sign(X(T(6.7),130),'تجارب',t,T(6.7));sign(X(T(7.9),300),'تحديات',t,T(8));sign(X(T(9.1),470),'إنجازات',t,T(9.2));
  ground(t,d,fl);
  // light from within
  {let a=io(seg(t,T(14.5),T(16)))*(1-io(seg(t,24.6,25.6)))+io(seg(t,T(31.4),T(33)))*(1-io(seg(t,36,38)))+.9*dua;if(a>0){glow(540,BY-330,430+40*Math.sin(t*2.4),'#ffd27a',.75*a);for(let i=0;i<34;i++){let u=(t*.33+R(i))%1,an=R(i+9)*6.283;star4(540+Math.cos(an)*(70+u*300),BY-330+Math.sin(an)*(60+u*230)-u*90,(7+R(i+3)*12),Math.sin(u*Math.PI)*a)}}}
  friends(t,d);traveller(t,d,wind,dua,st);
  [22.7,23.1,23.6,24.1].forEach((w,i)=>photo(i,t,T(w)-.3));
  // storm
  if(st>0){sv(()=>{c.globalAlpha=st;c.fillStyle='rgba(10,10,45,.42)';c.fillRect(-300,-600,1680,2900);for(let i=0;i<10;i++){let x=mod(i*210+t*120,2100)-450,y=730+R(i)*190;for(let b=0;b<6;b++){let bx=x+(b-2.5)*70,by=y+Math.sin(b*2+i)*22,r=130;c.fillStyle=rg(bx,by,r,[[0,'rgba(62,58,120,.62)'],[1,'rgba(40,40,95,0)']]);c.fillRect(bx-r,by-r,2*r,2*r)}}
   c.strokeStyle='rgba(190,205,255,.5)';c.lineCap='round';for(let i=0;i<120;i++){let u=mod(R(i)+t*(1.1+R(i+5)*.6),1),y=780+u*1100,x=mod(R(i+50)*1700+u*420,1700)-300;c.lineWidth=2+R(i)*2;c.beginPath();c.moveTo(x,y);c.lineTo(x+22,y+56);c.stroke()}});glow(540,BY-230,460,'#ffc766',st*.7)}
  // du'a: birds, petals, light
  if(t>65.4){for(let i=0;i<11;i++){let u=(t-65.6-i*.55)/7.5;if(u<=0||u>=1)continue;dove(lp(1230,-160,u)+Math.sin(i)*40,1180-u*560-R(i)*170+Math.sin(t*1.4+i)*18,.7+R(i+2)*.6,t,i*1.3,1)}}
  if(t>T(73))for(let i=0;i<80;i++){let u=t-T(73)-R(i)*4;if(u<=0)continue;let x=mod(R(i+50)*1500-u*60+Math.sin(u*1.6+i)*40,1500)-200,y=mod(-120+u*(120+R(i+8)*130),2150)-120;sv(()=>{c.globalAlpha=.92;c.translate(x,y);c.rotate(u*1.6+i);c.scale(1,.45+.5*Math.abs(Math.cos(u*2.4+i)));c.fillStyle=['#ffb800','#ff9db2','#ffffff','#ffd0dc','#7fb4ff'][i%5];c.beginPath();c.ellipse(0,0,8,14,0,0,7);c.fill()})}
 });
 const day=t>T(48.5)-.1;{let a=day?io(seg(t,T(50),T(51.5))):1;if(!day){c.fillStyle=rg(540,570,640,[[0,'rgba(8,8,45,.5)'],[.6,'rgba(8,8,45,.24)'],[1,'rgba(8,8,45,0)']]);c.fillRect(0,0,W,H)}else{c.fillStyle=rg(540,570,640,[[0,`rgba(255,255,255,${.35+.4*a})`],[.55,`rgba(255,255,255,${.16+.2*a})`],[1,'rgba(255,255,255,0)']]);c.fillRect(0,0,W,H)}}
 LN.forEach(([a,b,l1,l2],i)=>{let t0=T(a)-.12,t1=T(b)+.02;if(t<t0||t>t1)return;let dur=Math.min(1,(b-a)*.42),z=l2?94:104;text(l1,l2?500:555,z,t0,t1,t,day,l2?dur*.8:dur);if(l2)text(l2,622,z,t0+dur*.7,t1,t,day,dur)});
 finish(t)};
