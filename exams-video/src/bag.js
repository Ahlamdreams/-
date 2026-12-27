// «حقيبة الأحلام» — generic end-of-exams film. Logo badge + bottom bar are static overlays.
let SINK=0,G;
sky=eval('('+sky.toString().replace('H*.87','H*(.80+SINK)').replace('i<7;i++){let k=lp(V.k*.55','i<0;i++){let k=lp(V.k*.55')+')');
const init0=init;
init=async h=>{await init0(h);const tall=H>1600;
 G=tall?{bdg:[540,205,.55],txt:510,ts:118,board:[90,585,900,560],desk:1330,R:170,cy:800,fR:205,fcy:810,k:1}
       :{bdg:[540,122,.35],txt:318,ts:88,board:[150,372,780,400],desk:880,R:122,cy:515,fR:158,fcy:560,k:.74};
 V.win=G.board;V.c=[540,G.board[1]+G.board[3]/2];V.k=G.k};
const PC=['#f7a072','#f9c74f','#6cc5b9','#8f9be8','#f28ba8','#fff3df','#7cc7ef'];
// envelope profile: v 0 top .. 1 mouth
const prof=v=>{const a1=1.92;if(v<.6){let a=v/.6*a1;return[Math.sin(a),-Math.cos(a)]}let u=(v-.6)/.4,p=[Math.sin(a1),-Math.cos(a1)],q1=[.75,.86],e=[.2,1.42],w=1-u;return[w*w*p[0]+2*w*u*q1[0]+u*u*e[0],w*w*p[1]+2*w*u*q1[1]+u*u*e[1]]};
const ept=(u,v)=>{let [x,y]=prof(v);let s=Math.sin(u*Math.PI/2);return[x*s,y+x*.10*(1-s*s)*(v<.5?-.4:1)]};
const NC=8,NR=7;
function envPath(){c.beginPath();for(let i=0;i<=40;i++){let [x,y]=prof(i/40);c.lineTo(x,y)}for(let i=40;i>=0;i--){let [x,y]=prof(i/40);c.lineTo(-x,y)}c.closePath()}
function cellCol(r,k,set){if(set<0)return PC[(k+r*3)%7];const P=[['#f28ba8','#fff3df'],['#6cc5b9','#fff3df'],['#8f9be8','#fbe3a0'],['#f9c74f','#fff3df'],['#f7a072','#ffe3cf'],['#7cc7ef','#ffffff'],['#b48be0','#fff3df']][set%7];return (r==2||r==3)?P[(k+r)%2]:P[k%2]}
function shade(a){sv(()=>{c.globalAlpha*=a;envPath();c.clip();c.fillStyle=rg(-.35,-.45,2.1,[[0,'rgba(255,255,255,.42)'],[.35,'rgba(255,255,255,0)'],[1,'rgba(90,30,90,.42)']]);c.fillRect(-2,-2,4,4)});sv(()=>{c.globalAlpha*=a;envPath();c.strokeStyle='#c48a35';c.lineWidth=.02;c.stroke();for(let k=1;k<NC;k++){c.beginPath();for(let i=0;i<=24;i++)c.lineTo(...ept(-1+2*k/NC,i/24));c.lineWidth=.009;c.stroke()}})}
function ropes(a,by){sv(()=>{c.globalAlpha*=a;c.strokeStyle='#a5712c';c.lineWidth=.022;[-.2,-.07,.07,.2].forEach(x=>{c.beginPath();c.moveTo(x,1.42);c.lineTo(x*2.6,by);c.stroke()});rr(-.23,1.38,.46,.1,.04,'#d9a441','#9a6a26',.015)})}
function envelope(set,t){for(let r=0;r<NR;r++)for(let k=0;k<NC;k++){let u0=-1+2*k/NC,u1=u0+2/NC,v0=r/NR,v1=(r+1)/NR;poly([ept(u0,v0),ept((u0+u1)/2,v0),ept(u1,v0),ept(u1,(v0+v1)/2),ept(u1,v1),ept((u0+u1)/2,v1),ept(u0,v1),ept(u0,(v0+v1)/2)],cellCol(r,k,set),cellCol(r,k,set),.006)}shade(1)}
const BC=[['#e4576b','#b93a55','#ff8d8f'],['#3f9aa6','#2a7484','#6cc5c4'],['#6f74d2','#5053a8','#a3a6f0'],['#e79a3c','#bd7424','#ffc36e'],['#d9699d','#ae4679','#f59cc2'],['#4a93d8','#2f6cab','#86bdf0'],['#58a86b','#3b8150','#8fd09b']];
function bag(set,op,t,gl=0){ // origin bottom centre, 260x310
 const [A,B,C]=BC[set%7],L='#5d2a45';c.lineJoin='round';
 c.strokeStyle=L;c.lineWidth=20;c.beginPath();c.arc(0,-300,34,Math.PI,0);c.stroke();c.strokeStyle=B;c.lineWidth=12;c.stroke();
 [-1,1].forEach(s=>{rr(s*134-26,-150,52,128,20,B,L,5);c.fillStyle=C;c.fillRect(s*134-20,-132,40,8)});
 sv(()=>{c.translate(142,-140);c.rotate(.12);rr(-9,-88,18,92,3,'#f9c74f','#a86f22',3);poly([[-9,-88],[9,-88],[0,-112]],'#ffe6c4','#a86f22',3)});
 sv(()=>{c.translate(-140,-140);c.rotate(-.1);rr(-12,-84,24,90,3,'#bfe6f2','#4c8ba3',3);c.fillStyle='#4c8ba3';for(let i=0;i<8;i++)c.fillRect(-12,-78+i*10,i%2?8:13,2)});
 rr(-128,-300,256,300,[96,96,34,34],lg(-128,0,128,0,[[0,C],[.35,A],[1,B]]),L,6);
 if(op>0){sv(()=>{let h=50*op;c.fillStyle='#4a1f3d';c.beginPath();c.ellipse(0,-236,104,h*.62,0,0,7);c.fill();c.strokeStyle=L;c.lineWidth=5;c.stroke();if(gl>0){c.fillStyle=rg(0,-236,110,[[0,`rgba(255,247,205,${gl})`],[1,`rgba(255,196,90,${gl*.5})`]]);c.beginPath();c.ellipse(0,-236,98,h*.56,0,0,7);c.fill()}})}
 c.strokeStyle='#ffe2a0';c.lineWidth=5;c.setLineDash([7,6]);c.beginPath();c.moveTo(-116,-206);c.quadraticCurveTo(0,-206+44*op-(1-op)*26,116,-206);c.stroke();c.setLineDash([]);
 rr(-92,-150,184,124,24,lg(0,-150,0,-26,[[0,C],[1,A]]),L,5);c.strokeStyle='rgba(255,255,255,.65)';c.lineWidth=3;c.setLineDash([9,7]);c.beginPath();c.roundRect(-81,-139,162,102,17);c.stroke();c.setLineDash([]);
 c.fillStyle='#ffe08a';c.strokeStyle='#b97f2a';c.lineWidth=4;c.beginPath();for(let i=0;i<10;i++){let a=-Math.PI/2+i*Math.PI/5,r=i%2?15:34;c.lineTo(Math.cos(a)*r,-88+Math.sin(a)*r)}c.closePath();c.fill();c.stroke();
}
function rig(x,y,R,set,t,sw){sv(()=>{c.translate(x,y);c.rotate(sw);c.scale(R,R);ropes(1,1.95);envelope(set,t);c.translate(0,3.9);let b=2.23/330;c.scale(b,b);bag(set<0?0:set,.55,t)})}

function chalk(t){ // on the board
 const [x,y,w,h]=G.board,k=G.k;const D=(a,b,f,len,col='#f6f3e6')=>{let p=io(seg(t,a,b));if(p<=0)return;sv(()=>{c.strokeStyle=col;c.fillStyle=col;c.lineWidth=5;c.lineCap=c.lineJoin='round';c.globalAlpha*=.88;c.setLineDash([len*p,len*2]);f()})};
 const T=(s,X,Y,z,a,rot=0)=>{let p=io(seg(t,a,a+.8));if(p>0)sv(()=>{c.globalAlpha*=p*.85;c.translate(X,Y);c.rotate(rot);c.fillStyle='#f6f3e6';c.font=`700 ${z*k}px TL, TJ`;c.textAlign='center';c.direction='ltr';c.fillText(s,0,0)})};
 // balloon outline (centre)
 D(1.0,4.6,()=>{c.translate(540,G.cy);c.scale(G.R,G.R);c.lineWidth=5/G.R;c.setLineDash([7*io(seg(t,1,4.6)),20]);envPath();c.stroke();[-.5,0,.5].forEach(u=>{c.beginPath();for(let i=0;i<=24;i++)c.lineTo(...ept(u,i/24));c.stroke()})},1);
 const S=(X,Y,f)=>()=>{c.translate(X,Y);c.scale(k,k);f()};
 D(.7,2.2,S(x+w*.13,y+h*.24,()=>{c.beginPath();c.arc(0,0,40,0,6.3);for(let i=0;i<10;i++){let a=i*.628;c.moveTo(Math.cos(a)*54,Math.sin(a)*54);c.lineTo(Math.cos(a)*76,Math.sin(a)*76)}c.stroke()}),260,'#ffe08a');
 const cl2=()=>{c.beginPath();c.moveTo(-70,20);c.arc(-50,-4,26,2,4.6);c.arc(-8,-26,36,3.6,5.9);c.arc(46,-4,28,4.6,7.6);c.lineTo(-60,22);c.stroke()};
 D(1.8,3.2,S(x+w*.86,y+h*.22,cl2),420,'#bfe6f2');D(2.6,4,S(x+w*.15,y+h*.60,cl2),420,'#bfe6f2');
 D(3,4.6,S(x+w*.87,y+h*.62,()=>{for(let i=0;i<3;i++){c.save();c.rotate(i*Math.PI/3);c.beginPath();c.ellipse(0,0,62,22,0,0,6.3);c.stroke();c.restore()}c.beginPath();c.arc(0,0,7,0,7);c.fill()}),320,'#f9b4c4');
 T('a² + b² = c²',x+w*.155,y+h*.88,40,3.4,-.04);T('أ ب ت',x+w*.86,y+h*.90,54,4.0,.03);T('π',x+w*.245,y+h*.42,60,4.4,-.1);T('√9 = 3',x+w*.80,y+h*.42,32,4.7,.05);
}
function klass(t,bd){const k=G.k,dy=G.desk,[x,y,w,h]=G.board;
 c.beginPath();c.rect(-400,-400,W+800,H+800);c.moveTo(x,y);c.lineTo(x,y+h);c.lineTo(x+w,y+h);c.lineTo(x+w,y);c.closePath();c.fillStyle=lg(0,0,0,dy,[[0,'#fbe6d0'],[1,'#f6c9ad']]);c.fill('evenodd');
 sv(()=>{c.beginPath();c.rect(-400,-400,W+800,dy+400);c.rect(x,y,w,h);c.clip('evenodd');
  for(let j=0;j<26;j++){let X=(j%7)*180+((Math.floor(j/7)%2)*90)-20,Y=60+Math.floor(j/7)*dy/3.6;star4(X,Y,9,.35,'#ffffff')}
  c.globalAlpha=.5;c.globalCompositeOperation='screen';for(let i=0;i<3;i++)poly([[-100+i*260,-50],[60+i*260,-50],[620+i*260,dy],[380+i*260,dy]],lg(0,0,0,dy,[[0,'#fff0c4'],[1,'rgba(255,225,170,0)']]))});
 if(bd<1)sv(()=>{c.globalAlpha=1-bd;c.fillStyle=lg(x,y,x+w,y+h,[[0,'#2f7363'],[1,'#1f5148']]);c.fillRect(x,y,w,h);c.beginPath();c.rect(x,y,w,h);c.clip();c.fillStyle='rgba(255,255,255,.035)';for(let i=0;i<9;i++){c.beginPath();c.ellipse(x+R(i+3)*w,y+R(i+12)*h,190,46,-.4,0,7);c.fill()}});
 sv(()=>{c.globalAlpha=1-io(seg(bd,.5,1));chalk(t)});
 c.strokeStyle='#7d4a2c';c.lineWidth=30*k;c.strokeRect(x-8,y-8,w+16,h+16);c.strokeStyle='#d99a5b';c.lineWidth=20*k;c.strokeRect(x-8,y-8,w+16,h+16);
 rr(x+40,y+h+8,w-80,16*k,5,'#d99a5b','#7d4a2c',3);[['#fff',0],['#ffe08a',46],['#f9b4c4',88]].forEach(([q1,o])=>rr(x+80+o,y+h,34,10,4,q1));
 c.fillStyle=lg(0,dy,0,H,[[0,'#e0a06a'],[1,'#b5713f']]);c.fillRect(-400,dy,W+800,H-dy+400);c.fillStyle='#f3c08d';c.fillRect(-400,dy,W+800,10);
 for(let i=0;i<13;i++){let Y=dy+26+i*i*3.6*k+i*18;c.strokeStyle='rgba(130,75,40,.22)';c.lineWidth=2;c.beginPath();for(let X=-400;X<W+400;X+=30)c.lineTo(X,Y+Math.sin(X*.006+i*1.7)*9);c.stroke()}
 const sh=(a,b,rx,ry)=>{c.fillStyle='rgba(110,55,35,.28)';c.beginPath();c.ellipse(a,b,rx,ry,0,0,7);c.fill()};
 // globe
 sv(()=>{c.translate(170,dy+70*k);c.scale(k,k);sh(0,2,92,15);rr(-58,-18,116,20,10,'#d9a441','#8a5a22',4);c.strokeStyle='#8a5a22';c.lineWidth=14;c.beginPath();c.moveTo(0,-18);c.lineTo(0,-48);c.stroke();c.lineWidth=11;c.beginPath();c.arc(0,-140,104,-.9,2.2);c.stroke();c.strokeStyle='#d9a441';c.lineWidth=6;c.stroke();
  c.beginPath();c.arc(0,-140,86,0,7);c.fillStyle=rg(-28,-170,140,[[0,'#a8e0f5'],[1,'#4a9ccc']]);c.fill();c.strokeStyle='#2f6c93';c.lineWidth=4;c.stroke();c.clip();c.fillStyle='#7cc58a';let r=(t*22)%260;[-260,0,260].forEach(o=>{[[-40,-170,40,26],[10,-120,30,44],[80,-175,36,20],[120,-110,28,30],[-20,-85,24,12]].forEach(([a,b,rx,ry])=>{c.beginPath();c.ellipse(a+o+r-60,b,rx,ry,.4,0,7);c.fill()})})});
 // books + apple
 sv(()=>{c.translate(905,dy+74*k);c.scale(k,k);sh(0,4,150,18);let Y=0;[['#e4576b',270,46,0],['#3f9aa6',244,42,12],['#f9c74f',214,38,-8]].forEach(([q1,w1,h1,o])=>{rr(o-w1/2,Y-h1,w1,h1,7,q1,'#6b3440',4);c.fillStyle='#fff4dd';c.fillRect(o-w1/2+7,Y-h1+9,w1-54,h1-18);Y-=h1});
  c.translate(0,Y-36);c.fillStyle=rg(-12,-10,60,[[0,'#ff9a8a'],[1,'#d8404f']]);c.beginPath();c.arc(-15,0,33,0,7);c.arc(15,0,33,0,7);c.fill();c.strokeStyle='#6b3f22';c.lineWidth=6;c.lineCap='round';c.beginPath();c.moveTo(0,-26);c.quadraticCurveTo(2,-44,12,-50);c.stroke();c.fillStyle='#6fb56f';c.beginPath();c.ellipse(24,-46,17,8,-.4,0,7);c.fill()});
}
function school(x,y,s){sv(()=>{c.translate(x,y);c.scale(s,s);let L='#b98a6a';rr(-190,-110,380,112,4,'#fff3e0',L,4);rr(-70,-168,140,170,4,'#ffe6cc',L,4);poly([[-86,-166],[86,-166],[0,-222]],'#e58a6f',L,4);rr(-24,-62,48,64,[24,24,0,0],'#6f9fb0',L,4);c.fillStyle='#fff';c.beginPath();c.arc(0,-126,20,0,7);c.fill();c.strokeStyle=L;c.stroke();c.beginPath();c.moveTo(0,-138);c.lineTo(0,-126);c.lineTo(9,-122);c.stroke();[-160,-112,84,132].forEach(a=>{rr(a,-84,30,38,[15,15,0,0],'#8cc5d6',L,3)});[-230,230].forEach(a=>{c.fillStyle='#6fb58a';c.beginPath();c.arc(a,-44,40,0,7);c.arc(a-20,-20,30,0,7);c.arc(a+22,-20,30,0,7);c.fill()})})}

draw=t=>{c.setTransform(1,0,0,1,0,0);c.globalAlpha=1;c.globalCompositeOperation='source-over';const k=G.k,tall=H>1600;
 const bd=io(seg(t,12.1,13.5)),push=q(seg(t,12.9,15.6)),d=lp(.62,1,io(seg(t,12.5,17))),up=q(seg(t,14.2,22));PUSH=push;SINK=lp(0,.10,up);
 if(bd>0){sky(t,d,push);
  // green hills + school
  let hb=lp(G.board[1]+G.board[3]-30,H*(tall?.80:.79),push)+up*(tall?150:110),z=lp(.4,1,push);
  [['#a9d8a0','#7dbd8c',0,46],['#8fcb8f','#5fa77c',70,34]].forEach(([a,b,o,am],j)=>{c.beginPath();c.moveTo(0,H);for(let x=0;x<=W;x+=20)c.lineTo(x,hb+o*z+80*z-Math.sin((x+j*500)/210)*am*z);c.lineTo(W,H);c.closePath();c.fillStyle=lg(0,hb,0,hb+420,[[0,a],[1,b]]);c.fill();if(!j)school(tall?800:850,hb+98*z,(tall?.72:.55)*z*lp(1,.8,up))})}
 // other balloons
 if(t>15)for(let i=0;i<9;i++){let u=(t-15.2-i*.42);if(u<=0)continue;const px=[.13,.87,.21,.80,.07,.92,.22,.93,.50][i],py=(tall?[.42,.53,.615,.74,.68,.30,.79,.80,.88]:[.44,.53,.68,.76,.74,.27,.88,.86,.90])[i],s=[.36,.40,.24,.22,.28,.24,.18,.17,.13][i];if(i==8)continue;
   let e=1-Math.pow(1-cl(u/6.5),3);let y=lp(H*1.12+200,H*py,e)-u*3+Math.sin(t*.9+i)*10,x=W*px+Math.sin(t*.5+i*2)*16;let R1=G.fR*s*1.25;sv(()=>{c.globalAlpha=lp(1,.82,s<.2?1:0);rig(x,y-R1,R1,i%7==0?6:i%7,t,Math.sin(t*.8+i)*.05)})}
 // room
 if(push<.985)sv(()=>{let s=Math.exp(lp(0,Math.log(4.4),push))*(1+.035*io(seg(t,0,7)));c.translate(...V.c);c.scale(s,s);c.translate(-V.c[0],-V.c[1]);klass(t,bd)});
 // hero rig
 {let z0=1+.035*io(seg(t,0,7)),g=q(seg(t,12.6,15.6)),by0=V.c[1]+(G.cy-V.c[1])*z0;
  let R0=lp(G.R*z0,G.fR,g),x=540+Math.sin(t*.7)*22*g,y=lp(by0,G.fcy,g)-Math.sin(g*Math.PI)*40+Math.sin(t*1.3)*12*g,sw=Math.sin(t*.9)*.035*g;
  if(t>22.4)R0*=1-.05*io(seg(t,22.4,24));
  let wob=Math.sin(t*26)*.05*Math.sin(Math.PI*seg(t,6.3,7.7)),op=back(seg(t,7.3,8.1)),gl=io(seg(t,7.3,8.2))*(1-.6*io(seg(t,12.5,14)));
  let asm=seg(t,11.2,12.3);
  sv(()=>{c.translate(x,y);c.rotate(sw);
   if(push<.5){sv(()=>{c.globalAlpha=(1-push*2)*(1-seg(t,12.6,13.4));c.fillStyle='rgba(100,45,30,.35)';c.beginPath();c.ellipse(0,3.88*R0,1.05*R0,.10*R0,0,0,7);c.fill()})}
   c.scale(R0,R0);
   if(asm>0)ropes(io(asm),lp(1.5,1.95,io(asm)));
   if(t>12.6)envelope(-1,t);
   sv(()=>{let b=2.23/330;c.translate(0,3.9);c.scale(b,b);c.rotate(wob);let sq=1+.05*Math.sin(Math.PI*seg(t,7.2,8));c.scale(1/sq,sq);bag(0,lp(0,.9,op)*lp(1,.6,g),t,gl);
     if(gl>0)sv(()=>{c.globalCompositeOperation='screen';c.globalAlpha=gl*(1-g);poly([[-95,-236],[95,-236],[330,-900],[-330,-900]],lg(0,-236,0,-900,[[0,'rgba(255,232,150,.75)'],[1,'rgba(255,220,130,0)']]))})});
   if(t<=12.6&&t>7.8){for(let i=0;i<NR*NC;i++){ // papers fly out and become patches; bottom rows land first
     let r=NR-1-Math.floor(i/NC),kk=(i*5)%NC,t0=7.8+i*.036+R(i)*.15,u=seg(t,t0,t0+2.15);if(u<=0)continue;let m=q(seg(u,.60,1));
     let u0=-1+2*kk/NC,u1=u0+2/NC,v0=r/NR,v1=(r+1)/NR,Q=[ept(u0,v0),ept(u1,v0),ept(u1,v1),ept(u0,v1)];
     let an=u*7+i*2.4,rad=.15+1.75*Math.sin(Math.min(1,u*1.25)*Math.PI*.62),pcx=Math.cos(an)*rad,pcy=lp(2.4,-.55,eo(u*1.1))+Math.sin(an)*.35,rot=Math.sin(u*9+i)*.9,fw=.17*(.35+.65*Math.abs(Math.cos(u*8+i))),fh=.22,cs=Math.cos(rot),sn=Math.sin(rot),z=lp(.4,1,cl(u*5));
     let P=[[-fw,-fh],[fw,-fh],[fw,fh],[-fw,fh]].map(([a,b])=>[pcx+(a*cs-b*sn)*z,pcy+(a*sn+b*cs)*z]);
     let pts=P.map((p,j)=>[lp(p[0],Q[j][0],m),lp(p[1],Q[j][1],m)]);poly(pts,mix('#fffaf0',cellCol(r,kk,-1),io(seg(u,.55,.95))),m>.98?cellCol(r,kk,-1):'#d9b98a',.008);
     if(m<.6){c.strokeStyle=`rgba(60,70,120,${.55*(1-m/.6)})`;c.lineWidth=.014;for(let l=1;l<5;l++){let a=l/5;c.beginPath();c.moveTo(lp(lp(pts[0][0],pts[3][0],a),lp(pts[1][0],pts[2][0],a),.15),lp(lp(pts[0][1],pts[3][1],a),lp(pts[1][1],pts[2][1],a),.15));c.lineTo(lp(lp(pts[0][0],pts[3][0],a),lp(pts[1][0],pts[2][0],a),.85),lp(lp(pts[0][1],pts[3][1],a),lp(pts[1][1],pts[2][1],a),.85));c.stroke()}}}
    shade(io(seg(t,11.4,12.6)))}
   if(t>11.9&&t<13){let f=seg(t,11.9,13);c.globalAlpha=1-f;c.strokeStyle='#fff0b8';c.lineWidth=.05;c.beginPath();c.arc(0,.1,1+f*1.1,0,7);c.stroke()}
  });
  if(t>7.6)for(let i=0;i<26;i++){let a=(t*.4+R(i))%1,an=R(i+9)*6.28;star4(x+Math.cos(an+t*.4)*(1.1+a*.9)*R0,y+(R(i+4)*3-.8)*R0-a*60,(5+R(i+3)*9)*k,(1-a)*.85*io(seg(t,7.6,9)))}
 }
 // passing clouds while climbing
 if(t>14.6&&t<21.5)for(let i=0;i<5;i++){let u=seg(t,14.6+i*.9,17.4+i*.95);if(u<=0||u>=1)continue;sv(()=>{c.globalAlpha=.8*Math.sin(u*Math.PI);const X=i%2?W*.97:W*.03,Y=lp(H*.22,H*1.12,u);for(let b=0;b<9;b++){let a=b*.7,bx=X+(b-4)*62*k,by=Y+Math.sin(a*2.1+i)*26*k,r0=(95+55*Math.sin((b+.5)/9*Math.PI))*k*1.25;c.fillStyle=rg(bx,by,r0,[[0,'rgba(255,255,255,.75)'],[.5,'rgba(255,246,240,.42)'],[1,'rgba(255,240,232,0)']]);c.fillRect(bx-r0,by-r0,2*r0,2*r0)}})}
 // confetti at the end
 if(t>22.6)for(let i=0;i<70;i++){let u=t-22.6-R(i)*2.6;if(u<=0)continue;let x=R(i+50)*W+Math.sin(u*2+i)*34,y=-30+u*(150+R(i+8)*190);if(y>H)y%=H;sv(()=>{c.globalAlpha=.9;c.translate(x,y);c.rotate(u*3+i);c.scale(1,Math.cos(u*5+i));rr(-9,-5,18*(.7+R(i)*.6),10,2,PC[i%7])})}
 // soft light behind titles in the sky
 if(push>.3){let ty=G.txt-30;c.fillStyle=rg(540,ty,430*k+80,[[0,`rgba(255,250,240,${.38*io(push)})`],[1,'rgba(255,250,240,0)']]);c.fillRect(0,0,W,H)}
 text('في حقيبةٍ صغيرة…',G.txt,G.ts,.3,4.0,t,1,1.3);text('تعبُ عامٍ… وأحلامٌ كبيرة',G.txt,G.ts,4.3,8.2,t,1,1.5);text('انتهت الاختبارات',G.txt,G.ts*1.15,8.7,12.9,t,1,1.2);
 text('وحان وقتُ التحليق',G.txt+28*k,G.ts*1.05,14.2,17.9,t,1,1.2);text('نفخر بكم',G.txt+45*k,G.ts*1.22,18.3,22.2,t,1,1);text('إجازة سعيدة',G.txt+30*k,G.ts*1.35,22.6,60,t,1,1);
 sv(()=>{c.globalCompositeOperation='soft-light';c.globalAlpha=.24;c.drawImage(grain[Math.floor(t*8)%4],0,0,H,H)});
 c.fillStyle=rg(W/2,H*.5,H*.7,[[.6,'rgba(70,25,50,0)'],[1,'rgba(70,25,50,.16)']]);c.fillRect(0,0,W,H);
};
// static identity layer: school=true → logo+text, false → blank plate for any school
function plate(on){c.setTransform(1,0,0,1,0,0);c.globalAlpha=1;c.globalCompositeOperation='source-over';c.clearRect(0,0,W,H);
 const keep=LOGO;if(!on){LOGO=document.createElement('canvas');LOGO.width=LOGO.height=4}medal(...G.bdg,1,0);LOGO=keep;
 if(on)credit();else sv(()=>{const y=H>1600?1765:1302;c.shadowColor='rgba(30,15,50,.28)';c.shadowBlur=18;c.shadowOffsetY=4;rr(86,y-32,908,64,32,'rgba(255,251,241,.95)');c.shadowColor='transparent';rr(86,y-32,908,64,32,null,'#d9a441',2.5)});
 return cv.toDataURL('image/png')}
