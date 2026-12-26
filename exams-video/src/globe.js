let G;const init1=init;
init=async function(h){await init1(h);const tall=H>1600;G=tall?{x:540,y:900,R:345,txt:290,ts:112,medY:905,fl:1530}:{x:540,y:655,R:255,txt:150,ts:92,medY:640,fl:1085};
 G.P=[...Array(46)].map((_,i)=>({r:.18+.74*Math.sqrt(R(i+11)),a:R(i+21)*6.283,y:R(i+31),s:.7+R(i+41)*.6,k:i%3,p:i%6,d:R(i+51)}))};
const ROSE=[['#ffd0d3','#f59aa8','#d9687f'],['#ffe2c4','#ffb98a','#e5895c'],['#fff3f0','#f8cfd6','#dd9db0'],['#e9dcff','#c3a8ee','#9676cc']];
function rose(x,y,s,o,p,rot=0){if(o<=0)return;const [A,B,C]=ROSE[p%4];sv(()=>{c.translate(x,y);c.rotate(rot);c.scale(s*o,s*o);
 for(let k=0;k<2;k++){sv(()=>{c.rotate(k*2.6+.4);c.fillStyle='#6fae7c';c.strokeStyle='#3f7d5c';c.lineWidth=1.5;c.beginPath();c.moveTo(14,0);c.quadraticCurveTo(34,-17,56,0);c.quadraticCurveTo(34,17,14,0);c.fill();c.stroke()})}
 c.strokeStyle=C;c.lineWidth=1.8;[[30,6,B],[21,5,A],[12,4,B]].forEach(([r,n,f],j)=>{for(let i=0;i<n;i++){let a=i*6.283/n+j*.7;c.fillStyle=f;c.beginPath();c.arc(Math.cos(a)*r*.55,Math.sin(a)*r*.55,r*.62,0,7);c.fill();c.stroke()}});c.fillStyle=C;c.beginPath();c.arc(0,0,5,0,7);c.fill()})}
const BF=[['#ffb3c1','#e8688a'],['#ffd58a','#e79a35'],['#a9dfe0','#3f9da6'],['#cdbcf7','#8567c9'],['#ffffff','#e2b65c'],['#ffc6a5','#e07b54']];
function fly(x,y,s,t,p,rot,al=1){const [A,B]=BF[p%6];let f=.25+.75*Math.abs(Math.sin(t*8+p*1.7));sv(()=>{c.globalAlpha*=al;c.translate(x,y);c.rotate(rot);c.scale(s,s);[1,-1].forEach(d=>sv(()=>{c.scale(d*f,1);c.fillStyle=A;c.strokeStyle=B;c.lineWidth=3;c.beginPath();c.moveTo(0,0);c.bezierCurveTo(12,-46,62,-50,56,-14);c.bezierCurveTo(52,8,20,8,0,2);c.fill();c.stroke();c.beginPath();c.moveTo(0,2);c.bezierCurveTo(20,6,46,18,34,38);c.bezierCurveTo(22,50,4,26,0,8);c.fill();c.stroke();c.fillStyle=B;c.beginPath();c.arc(40,-24,6,0,7);c.arc(24,25,4,0,7);c.fill()}));c.strokeStyle='#4a2f4c';c.lineWidth=5;c.lineCap='round';c.beginPath();c.moveTo(0,-12);c.lineTo(0,20);c.stroke();c.lineWidth=1.8;c.beginPath();c.moveTo(0,-12);c.quadraticCurveTo(-4,-28,-12,-32);c.moveTo(0,-12);c.quadraticCurveTo(4,-28,12,-32);c.stroke()})}
function leafPaper(x,y,s,rx,rot,al=1){sv(()=>{c.globalAlpha*=al;c.translate(x,y);c.rotate(rot);c.scale(s*(Math.sign(rx)||1)*Math.max(.12,Math.abs(rx)),s);rr(-20,-26,40,52,2,rx>0?'#fffaf0':'#eaddc4','#cfa95c',1.5);if(rx>0){c.fillStyle='rgba(60,75,130,.6)';for(let i=0;i<5;i++)c.fillRect(-14,-17+i*8.5,i%2?22:28,2.4)}})}
function blob(x,y,r,col){c.fillStyle=rg(x,y,r,[[0,col],[1,'rgba(255,255,255,0)']]);c.fillRect(x-r,y-r,2*r,2*r)}

function backdrop(t,d,k){
 c.fillStyle=lg(0,0,0,H,[[0,mk(['#2a2350','#8f7bb8','#cfe6dc'],d)],[.6,mk(['#4b3a72','#d9a4bd','#fbe3dc'],d)],[1,mk(['#5d4474','#efb9ae','#ffe6cf'],d)]]);c.fillRect(-W,-H,3*W,3*H);
 for(let i=0;i<8;i++)blob(R(i+3)*W,R(i+13)*H,300+R(i)*260,mk(['#8a78d0','#ffc9c4','#ffffff'],d,.13));
 for(let i=0;i<34;i++){let x=R(i+61)*W+Math.sin(t*.35+i)*30,y=((R(i+71)*H-t*(8+R(i)*12))%H+H)%H,r=8+R(i+81)*30;c.fillStyle=mk(['#ffdf9e','#fff0c9','#ffffff'],d,.05+.07*(1+Math.sin(t*1.2+i)));c.beginPath();c.arc(x,y,r,0,7);c.fill()}}

function inside(t,b,swirl,ang){const R0=G.R,tk=R0/345;sv(()=>{c.beginPath();c.arc(0,0,R0,0,7);c.clip();
 c.fillStyle=lg(0,-R0,0,R0,[[0,mk(['#141a45','#7d6bb0','#a9dcdf'],b)],[.65,mk(['#38407f','#f0a9b4','#fbe6d6'],b)],[1,mk(['#4c5598','#ffd0a6','#fff0d2'],b)]]);c.fillRect(-R0,-R0,2*R0,2*R0);c.scale(tk,tk);
 // moon / sun
 sv(()=>{c.globalAlpha=1-b;blob(150,-190,150,'rgba(255,240,200,.5)');c.fillStyle='#fbf0c8';c.beginPath();c.arc(150,-190,34,0,7);c.fill()});sv(()=>{c.globalAlpha=b;blob(0,-20,330,'rgba(255,246,205,.9)')});
 for(let i=0;i<30;i++){c.globalAlpha=(1-b)*(.4+.5*Math.sin(t*2+i));if(c.globalAlpha>0){c.fillStyle='#fff3d0';c.beginPath();c.arc((R(i+5)-.5)*640,-330+R(i+15)*330,1+R(i)*2.2,0,7);c.fill()}}c.globalAlpha=1;
 // hills
 [[70,36,'#2b356f','#9ccbb0'],[125,26,'#37407c','#7fbf97']].forEach(([y,a,n,m],j)=>{c.beginPath();c.moveTo(-360,360);for(let x=-360;x<=360;x+=12)c.lineTo(x,y-Math.sin(x/95+j*2)*a);c.lineTo(360,360);c.fillStyle=mix(n,m,b);c.fill()});
 // tree
 const br=mix('#2a2146','#8a5a4a',b);c.strokeStyle=br;c.lineCap='round';const tips=[];const grow=(x,y,a,l,w,n,s)=>{let x2=x+Math.cos(a)*l,y2=y+Math.sin(a)*l,sw=Math.sin(t*.9+s)*1.5;c.lineWidth=w;c.beginPath();c.moveTo(x,y);c.quadraticCurveTo(x+Math.cos(a+.25)*l*.5,y+Math.sin(a+.25)*l*.5,x2+sw,y2);c.stroke();if(n<4)tips.push([x2+sw,y2,s]);if(n<=0)return;[-.48,.42].forEach((d,i)=>grow(x2+sw,y2,a+d+(R(s+i)-.5)*.25,l*.76,w*.66,n-1,s*2+i+1))};
 grow(0,150,-Math.PI/2,112,24,5,1);
 tips.forEach(([x,y,s],i)=>{let o=back(cl(b*2.3-R(s+7)*.9-.25));if(o<=0)return;if(i%3==0)rose(x,y,.56+R(s)*.2,o,s,R(s)*6);else{c.fillStyle=['#f7b5c0','#ffd9da','#fbc7a8','#8cc79b'][s%4];c.beginPath();c.arc(x,y,(9+R(s+2)*7)*o,0,7);c.fill()}});
 // ground
 c.beginPath();c.moveTo(-360,360);for(let x=-360;x<=360;x+=12)c.lineTo(x,172-Math.cos(x/230)*18);c.lineTo(360,360);c.fillStyle=lg(0,150,0,345,[[0,mix('#e9e6ff','#a9d8a4',b)],[1,mix('#8f93cc','#69ad83',b)]]);c.fill();
 for(let i=0;i<22;i++){let x=-300+i*28+R(i)*12,y=186+R(i+4)*70,o=back(cl(b*2-R(i)*.8-.2));if(o>0){c.strokeStyle='#4f9468';c.lineWidth=3;c.beginPath();c.moveTo(x,y);c.lineTo(x,y-18*o);c.stroke();c.fillStyle=['#ffd36e','#ff9fb0','#ffffff','#c9b1f2'][i%4];c.beginPath();c.arc(x,y-20*o,7*o,0,7);c.fill()}}
 // desk
 sv(()=>{c.translate(-20,214);c.fillStyle='rgba(20,15,60,.22)';c.beginPath();c.ellipse(0,46,165,14,0,0,7);c.fill();const w=mix('#6e4238','#d08a5a',b),e=mix('#3c2433','#96583c',b);rr(-128,-30,14,76,3,w,e,2.5);rr(114,-30,14,76,3,w,e,2.5);rr(-146,-46,292,20,6,w,e,2.5);
  [['#c45b62',86,17],['#3f8f92',76,15],['#e0a94a',66,14]].reduce((y,[k,ww,h])=>{rr(82-ww/2,y-h,ww,h,3,k,e,2);c.fillStyle='#fff2d6';c.fillRect(82-ww/2+4,y-h+4,ww-18,h-8);return y-h},-46);
  c.strokeStyle='#d9a441';c.lineWidth=5;c.beginPath();c.moveTo(-104,-47);c.lineTo(-118,-104);c.lineTo(-82,-140);c.stroke();rr(-124,-52,42,7,3,'#d9a441');sv(()=>{c.translate(-82,-140);c.rotate(-.45);poly([[-9,-4],[9,-4],[27,28],[-27,28]],'#4aa5a2','#1f5c63',2)});
  sv(()=>{c.globalAlpha=1-b;c.globalCompositeOperation='screen';blob(-52,-96,130,'rgba(255,205,120,.75)')});
  rr(-52,-52,64,6,2,'#fffaf0','#cfa95c',1.2);sv(()=>{c.translate(18,-54);c.rotate(1.2);rr(-3,-30,6,34,1,'#f2b14a')})});
 c.scale(1/tk,1/tk);
 // papers → flowers / butterflies
 G.P.forEach((p,i)=>{let dr=t*.06*p.s,yy=((p.y+dr*(1-swirl*.4))%1),a=p.a+ang*(1.15-p.r*.5)+t*.12,q0=lp(0,1,swirl),x=Math.cos(a)*p.r*R0*.92,y=lp(-R0*.9+yy*R0*1.5,Math.sin(a)*p.r*R0*.86,q0);let m=cl(b*2.4-p.d*1.2),sz=p.s*tk*(.8+.2*Math.sin(a)),fade=1-io(seg(b,.86,1))*(i%4?1:.0);if(i>30&&b>.5)fade*=1-io(seg(b,.5,.7));
  if(m<1)leafPaper(x,y,sz*(1-m*.7),Math.cos(t*(1.5+p.s)+i+ang*2),Math.sin(t+i)*.5+ang*.6,1-m);if(m>0){if(m<1)star4(x,y,24*Math.sin(m*3.14)*tk,1);i%2?fly(x,y,.52*sz*back(m),t,p.p,Math.sin(t*2+i)*.4,fade):rose(x,y,.62*sz*fade,back(m),i,t*.6+i)}});
 // edge shade
 c.fillStyle=rg(0,0,R0,[[.62,'rgba(255,255,255,0)'],[.93,mix('#8fa0ee','#ffffff',b,.30)],[1,mix('#dfe6ff','#ffffff',b,.65)]]);c.beginPath();c.arc(0,0,R0,0,7);c.fill()})}

function globe(t,b,swirl,ang,tilt,eng){const r=G.R,k=r/345;sv(()=>{c.translate(G.x,G.y);
 sv(()=>{c.fillStyle='rgba(50,25,60,.25)';c.beginPath();c.ellipse(0,r*1.60,r*1.02,r*.09,0,0,7);c.fill()});
 // books under
 sv(()=>{c.translate(0,r*1.60);c.scale(k,k);[['#a8566a',690,58,6],['#4d9a98',610,50,-14]].reduce((y,[col,w,h,o])=>{rr(o-w/2,y-h+8,w,h,9,col,'#5c3146',3);c.fillStyle='#fff2d6';c.fillRect(o-w/2+9,y-h+19,w-90,h-22);c.fillStyle='rgba(255,236,190,.8)';c.fillRect(o+w/2-52,y-h+8,8,h);c.fillStyle='rgba(120,90,60,.3)';c.fillRect(o-w/2+9,y-h/2+8,w-90,2);return y-h},0)});
 c.translate(0,r*1.25);c.rotate(tilt);c.translate(0,-r*1.25);
 const bt=r*.80,bb=r*1.30;
 // glass
 inside(t,b,swirl,ang);
 c.strokeStyle='rgba(255,255,255,.75)';c.lineWidth=5*k;c.beginPath();c.arc(0,0,r,0,7);c.stroke();c.strokeStyle='rgba(130,120,190,.5)';c.lineWidth=2;c.beginPath();c.arc(0,0,r+3,0,7);c.stroke();
 sv(()=>{c.lineCap='round';c.strokeStyle='rgba(255,255,255,.62)';c.lineWidth=20*k;c.beginPath();c.arc(0,0,r*.86,-2.75,-2.15);c.stroke();c.beginPath();c.arc(0,0,r*.86,-2.02,-1.95);c.stroke();c.strokeStyle='rgba(255,255,255,.3)';c.lineWidth=12*k;c.beginPath();c.arc(0,0,r*.89,.35,.9);c.stroke()});
 // base
 c.beginPath();c.moveTo(-r*.66,bt);c.bezierCurveTo(-r*.92,bt+r*.12,-r*.90,bb-r*.1,-r*.76,bb);c.lineTo(r*.76,bb);c.bezierCurveTo(r*.90,bb-r*.1,r*.92,bt+r*.12,r*.66,bt);c.closePath();c.fillStyle=lg(-r*.9,0,r*.9,0,[[0,'#cfb596'],[.22,'#f7ead6'],[.5,'#fffaf0'],[.78,'#f1e0c6'],[1,'#c2a583']]);c.fill();c.strokeStyle='#a97b35';c.lineWidth=3;c.stroke();
 rr(-r*.80,bb-10*k,r*1.6,26*k,12*k,lg(-r,0,r,0,[[0,'#a9762c'],[.4,'#ffe2a0'],[1,'#a9762c']]),'#8a5f24',2);
 rr(-r*.70,bt-13*k,r*1.4,28*k,13*k,lg(-r,0,r,0,[[0,'#a9762c'],[.4,'#ffe2a0'],[1,'#a9762c']]),'#8a5f24',2);
 for(let i=0;i<11;i++){let u=(i-5)/5;rose(u*r*.70,bt+Math.cos(u*1.4)*14*k,(.62+.16*(i%2))*k,back(cl(b*2.2-Math.abs(u)*.5-.5)),i,i)}
 // engraving
 if(eng>0)sv(()=>{c.direction='rtl';c.textAlign='center';c.font=`700 ${60*k}px RQ`;[['زرعتنَّ تعبًا…',bt+88*k,0],['فأزهر نجاحًا',bt+148*k,.45]].forEach(([s,y,o])=>{let a=cl(eng*1.8-o*1.8);if(a<=0)return;let w=c.measureText(s).width+40;sv(()=>{c.beginPath();c.rect(w/2-w*io(a),y-90*k,w*io(a),130*k);c.clip();c.fillStyle='rgba(255,255,255,.9)';c.fillText(s,0,y+2);c.fillStyle='#8f5a1c';c.fillText(s,0,y)});if(a<1)star4(w/2-w*io(a),y-18*k,18*k,1)})})
})}

draw=function(t){c.setTransform(1,0,0,1,0,0);c.globalAlpha=1;c.globalCompositeOperation='source-over';const tall=H>1600,k=G.R/345;
 const b=seg(t,8.1,12.2),d=io(seg(t,8.2,12.6)),sh=seg(t,5.2,8.2);
 const tilt=Math.sin((t-5.2)*13)*.13*Math.sin(sh*Math.PI),swirl=io(seg(t,5.2,6.6))*lp(1,.85,seg(t,9,13));
 let tt=cl(t-5.2,0,30),ang=tt<3?tt*tt*.75:6.75+(1-Math.exp(-(tt-3)*.7))*6.4+(tt-3)*.12;
 const zin=q(seg(t,.2,4.6)),zout=q(seg(t,15.6,18.2)),med=io(seg(t,17.2,18.6))*(1-io(seg(t,21.6,22.9)));
 let z=lp(tall?.86:.84,1.04,zin)+(tall?.2:.42)*q(seg(t,7.6,10))*(1-q(seg(t,12.8,15)))-0;z=lp(z,tall?.94:.90,zout);z=lp(z,tall?1.14:1.17,q(seg(t,22,24.6)));
 backdrop(t,d,k);
 let cy=lp(G.y+30*k,G.y+G.R*.25,1-zin*0);
 // light burst at bloom
 let bu=seg(t,7.9,9.6);
 sv(()=>{let py=tall?G.y+60:G.y+40;c.translate(G.x,py);c.scale(z,z);c.translate(-G.x,-py);
  c.fillStyle=mk(['#3b2c55','#a9788f','#e2bda4'],d);let ty=G.y+G.R*1.52;c.fillRect(-W,ty,3*W,H*2);c.fillStyle=mk(['#5a457a','#d6a3a8','#fbe2c8'],d);c.fillRect(-W,ty,3*W,8);
  blob(G.x,G.y,G.R*1.9,mk(['#8f9cf0','#ffd9b8','#fff6d6'],d,.38+.3*Math.sin(bu*Math.PI)));
  globe(t,b,swirl,ang,tilt,seg(t,22.6,24.6))});
 if(bu>0&&bu<1){sv(()=>{c.globalAlpha=Math.sin(bu*Math.PI)*.75;c.fillStyle=rg(G.x,G.y,G.R*2.3*(.4+bu),[[0,'rgba(255,250,220,.95)'],[.5,'rgba(255,220,150,.4)'],[1,'rgba(255,220,150,0)']]);c.fillRect(0,0,W,H)})}
 // butterflies escaping & ringing the medallion
 if(t>12.6)for(let i=0;i<16;i++){let u=seg(t,12.7+i*.14,15.6+i*.14);if(u<=0)continue;let e=io(u),a0=R(i+90)*6.28,th=t*.55+i*Math.PI/8,rx=tall?440:435,ry=tall?455:365,x=lp(G.x+Math.cos(a0)*G.R*.5,G.x+Math.cos(th)*rx,e),y=lp(G.y+Math.sin(a0)*G.R*.5,G.medY+Math.sin(th)*ry,e)-Math.sin(e*3.14)*60+Math.sin(t*3+i)*12;let out=io(seg(t,21.6+R(i)*.6,23.6+R(i)*.6));let side=i%2?1:-1;x=lp(x,W/2+side*(W*.40+R(i)*70),out);y=lp(y,H*(.23+.52*R(i+44)),out)+Math.sin(t*2+i)*8*out;fly(x,y,lp(.45,.85,e)*(tall?1:.85)*(.8+R(i)*.35),t,i,Math.cos(th)*.35+Math.sin(t*2.2+i)*.15,io(cl(u*6))*lp(1,i<9?1:0,out))}
 // medallion
 if(med>0)medal(G.x,G.medY,(tall?1.12:.86)*lp(.7,1,med),med,t);
 // petals
 if(t>8.5)for(let i=0;i<26;i++){let u=(R(i+77)+(t-8.5)*(.07+R(i)*.05))%1,x=R(i+87)*W+Math.sin(t*.9+i)*60,y=-40+u*(H+80);sv(()=>{c.globalAlpha=.8*io(seg(t,8.5,10.5));c.translate(x,y);c.rotate(t*(.6+R(i))+i);c.scale(1,.55+.4*Math.sin(t*2+i));c.fillStyle=['#ffc2c9','#ffe0d2','#fbd0e4'][i%3];c.beginPath();c.ellipse(0,0,13+R(i)*7,8,0,0,7);c.fill()})}
 text('بين الأوراق… سهرٌ وحلم',G.txt,G.ts*.9,.5,5,t,0);
 text('انتهت الاختبارات',G.txt,G.ts*1.35,8.7,12.7,t,1,1.2);
 text('وأزهرَ التعب',G.txt,G.ts*1.5,13.2,17,t,1,1.1);
 text('فخورون فيكنّ',tall?235:142,G.ts*(tall?1.2:1.05),18.2,22.6,t,1,.9);
 text('صغيرات أم مالك الأنصارية للبنات',tall?365:232,tall?74:62,18.8,22.6,t,1,1.2);
 text('إجازة سعيدة يا بطلات',G.txt,G.ts*1.2,23.2,40,t,1,1.3);
 sv(()=>{c.globalCompositeOperation='soft-light';c.globalAlpha=.30;c.drawImage(grain[Math.floor(t*8)%4],0,0,H,H)});
 c.fillStyle=rg(W/2,H*.5,H*.68,[[.55,'rgba(20,8,45,0)'],[1,`rgba(20,8,45,${lp(.5,.07,d)})`]]);c.fillRect(0,0,W,H);
 let fb=1-seg(t,0,.5);if(fb>0){c.fillStyle=`rgba(24,16,50,${fb*.6})`;c.fillRect(0,0,W,H)}};
