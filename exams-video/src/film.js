let PUSH=0,W=1080,H=1920,cv,c,LOGO,grain=[],DUR=30,V;
const cl=(x,a=0,b=1)=>Math.min(b,Math.max(a,x)),lp=(a,b,t)=>a+(b-a)*t;
const io=x=>{x=cl(x);return x*x*(3-2*x)},eo=x=>1-Math.pow(1-cl(x),3),q=x=>{x=cl(x);return x<.5?4*x*x*x:1-Math.pow(-2*x+2,3)/2};
const back=x=>{x=cl(x);return 1+2.2*Math.pow(x-1,3)+1.2*Math.pow(x-1,2)};
const seg=(t,a,b)=>cl((t-a)/(b-a));
const R=s=>{let x=Math.sin(s*127.1+3.7)*43758.5453;return x-Math.floor(x)};
const hx=h=>[1,3,5].map(i=>parseInt(h.substr(i,2),16));
const mix=(a,b,t,al=1)=>{a=hx(a);b=hx(b);return `rgba(${a.map((v,i)=>Math.round(lp(v,b[i],t))).join(',')},${al})`};
const mk=(arr,t,al)=>{t=cl(t)*(arr.length-1);let i=Math.min(arr.length-2,Math.floor(t));return mix(arr[i],arr[i+1],t-i,al)};
const rg=(x,y,r,s)=>{let g=c.createRadialGradient(x,y,0,x,y,r);s.forEach(([p,k])=>g.addColorStop(p,k));return g};
const lg=(x,y,x2,y2,s)=>{let g=c.createLinearGradient(x,y,x2,y2);s.forEach(([p,k])=>g.addColorStop(p,k));return g};
const poly=(p,f,s,w=2)=>{c.beginPath();p.forEach((a,i)=>i?c.lineTo(...a):c.moveTo(...a));c.closePath();if(f){c.fillStyle=f;c.fill()}if(s){c.strokeStyle=s;c.lineWidth=w;c.lineJoin='round';c.stroke()}};
const rr=(x,y,w,h,r,f,s,lw=2)=>{c.beginPath();c.roundRect(x,y,w,h,r);if(f){c.fillStyle=f;c.fill()}if(s){c.strokeStyle=s;c.lineWidth=lw;c.stroke()}};
const sv=f=>{c.save();f();c.restore()};

async function init(h){H=h;cv=document.getElementById('c');cv.width=W;cv.height=H;c=cv.getContext('2d');
 const f=new FontFace('RQ','url(ruqaa.woff2)',{weight:700});await f.load();document.fonts.add(f);
 for(const [n,u] of [['TJ','tja.woff2'],['TL','tjl.woff2']]){const q=new FontFace(n,`url(${u})`,{weight:700});await q.load();document.fonts.add(q)} LOGO=new Image();LOGO.src='logo.png';await LOGO.decode();
 for(let k=0;k<4;k++){let g=document.createElement('canvas');g.width=g.height=540;let x=g.getContext('2d'),d=x.createImageData(540,540);let s=k*99+7;
  for(let i=0;i<d.data.length;i+=4){s=(s*1103515245+12345)&0x7fffffff;let v=128+((s>>16)%90-45);d.data[i]=d.data[i+1]=d.data[i+2]=v;d.data[i+3]=255}x.putImageData(d,0,0);grain.push(g)}
 const tall=H>1600;
 V=tall?{win:[230,540,620,700],desk:1280,txt:390,ts:112,k:1,paper:[540,1480],hold:[540,1010],bdg:[540,142,.40],logoC:[540,790],flT:1415}
       :{win:[260,375,560,430],desk:870,txt:262,ts:92,k:.8,paper:[540,1062],hold:[540,700],bdg:[540,90,.27],logoC:[540,500],flT:1065};
 V.c=[V.win[0]+V.win[2]/2,V.win[1]+V.win[3]/2];}

function star4(x,y,r,a,col='#ffe2a0'){sv(()=>{c.globalAlpha*=a;c.translate(x,y);c.fillStyle=col;c.beginPath();for(let i=0;i<8;i++){let q=i*Math.PI/4,k=i%2?r*.16:r;c.lineTo(Math.cos(q)*k,Math.sin(q)*k)}c.closePath();c.fill();c.fillStyle=rg(0,0,r*1.3,[[0,'rgba(255,225,150,.5)'],[1,'rgba(255,225,150,0)']]);c.beginPath();c.arc(0,0,r*1.3,0,7);c.fill()})}
function cloud(x,y,s,col,hi,seed){sv(()=>{c.translate(x,y);c.scale(s,s);
 const b=[];for(let i=0;i<7;i++)b.push([(i-3)*46,-8-58*Math.sin((i+.7)/7.4*Math.PI)-R(seed+i)*22,34+34*Math.sin((i+.7)/7.4*Math.PI)+R(seed*3+i)*14]);
 c.beginPath();b.forEach(([a,d,r])=>{c.moveTo(a+r,d);c.arc(a,d,r,0,7)});c.rect(-170,-22,340,44);c.fillStyle=lg(0,-110,0,40,[[0,hi],[1,col]]);c.fill();
 c.strokeStyle=hi;c.lineWidth=2.5;c.lineCap='round';c.globalAlpha*=.7;b.forEach(([a,d,r],i)=>{if(i%2)return;c.beginPath();c.arc(a,d,r-9,-2.6,-1.3);c.stroke()})})}

function sky(t,d,push){
 c.fillStyle=lg(0,0,0,H,[[0,mk(['#0a1233','#2c2f6e','#6d86c4','#7cc0dd'],d)],[.45,mk(['#1a2858','#8a5488','#eda3a3','#f4d3cf'],d)],[.8,mk(['#3a4a86','#e98d78','#ffc79a','#ffe3bd'],d)],[1,mk(['#46548c','#f7b07c','#ffdba8','#fff0d2'],d)]]);c.fillRect(0,0,W,H);
 for(let i=0;i<9;i++){let x=R(i)*W,y=R(i+40)*H,r=260+R(i+9)*260;c.fillStyle=rg(x,y,r,[[0,mk(['#6f86d8','#ffc2a0','#ffffff'],d,.10)],[1,'rgba(255,255,255,0)']]);c.fillRect(0,0,W,H)}
 const wx=V.win[0],wy=V.win[1],ww=V.win[2],wh=V.win[3],z=1+push*.9;
 sv(()=>{c.globalAlpha=1-io(d*2.2);for(let i=0;i<150;i++){let x=V.c[0]+(R(i+100)-.5)*W*1.1*z,y=V.c[1]+(R(i+300)-.62)*H*z;let r=1+R(i+500)*2.6;c.globalAlpha=(1-io(d*2.2))*(.45+.55*Math.sin(t*2+i));c.globalAlpha=Math.max(0,c.globalAlpha);c.fillStyle='#fff3d0';c.beginPath();c.arc(x,y,r,0,7);c.fill();if(i%19==0)star4(x,y,13,1)}});
 // moon
 let mx=wx+ww*.70,my=wy+wh*.23-d*260*V.k-push*120,ma=1-io((d-.25)*2.2);
 sv(()=>{c.globalAlpha=ma;c.fillStyle=rg(mx,my,270,[[0,'rgba(255,240,200,.55)'],[1,'rgba(255,240,200,0)']]);c.fillRect(mx-270,my-270,540,540);let r=66*V.k;c.fillStyle=rg(mx-14,my-14,r*1.4,[[0,'#fffbe9'],[1,'#f2dfae']]);c.beginPath();c.arc(mx,my,r,0,7);c.fill();c.fillStyle='rgba(205,180,120,.28)';[[-20,-10,13],[18,16,17],[14,-26,8],[-14,26,9]].forEach(([a,b,s])=>{c.beginPath();c.arc(mx+a*V.k,my+b*V.k,s*V.k,0,7);c.fill()})});
 const hy=lp(wy+wh-95*V.k,H*.87,push);
 // sun
 let sa=io((d-.2)*2);let sy=lp(hy+90,hy-190*V.k,io((d-.2)/.8)),sx=lp(V.c[0]-110,W*.5,push);
 sv(()=>{c.globalAlpha=sa;c.fillStyle=rg(sx,sy,900,[[0,'rgba(255,236,180,.85)'],[.25,'rgba(255,205,140,.35)'],[1,'rgba(255,190,140,0)']]);c.fillRect(0,0,W,H);c.fillStyle=rg(sx,sy,92,[[0,'#fffdf0'],[.8,'#ffe9ae'],[1,'#ffdb8c']]);c.beginPath();c.arc(sx,sy,88*lp(.7,1,push),0,7);c.fill();
  c.translate(sx,sy);c.rotate(t*.03);c.globalAlpha=sa*.11*d;c.fillStyle='#fff4cf';for(let i=0;i<14;i++){c.rotate(Math.PI*2/14);c.beginPath();c.moveTo(0,0);c.lineTo(1700,-85);c.lineTo(1700,85);c.fill()}});
 // clouds
 for(let i=0;i<9;i++){let dep=.4+R(i+70)*.9,x=((R(i+20)*1500+t*13*dep)%1500)-210,y=lp(wy+wh*(.12+R(i+31)*.6),H*(.1+.74*R(i+31)),push)+push*30*dep;sv(()=>{c.globalAlpha=lp(.5,.88,d)*(.55+.45*R(i));cloud(x,y,dep*lp(.62,1.15,push),mk(['#2a3a72','#c87f95','#ffd9cc','#ffeade'],d),mk(['#4a5c9c','#f7b7a4','#fff1e4','#ffffff'],d),i)})}
 // mountains
 const L=[['#25305f','#7b5486','#b795b8','#b9b3d6',0,120],['#1b264f','#5a4576','#8f7ba6','#8fa3c4',55,95],['#121b3d','#3b3563','#5f6b91','#5f8f9b',120,60]];
 L.forEach((l,j)=>{let k=lp(V.k*.8,1.35,push);c.beginPath();c.moveTo(0,H);for(let x=0;x<=W;x+=12){let u=(x-540)/k+j*700,y=Math.abs(((u/170)%2+2)%2-1)*l[5]*(.6+.6*R(Math.floor(u/340)+j*9))+Math.sin(u/37)*9;c.lineTo(x,hy+l[4]*k-y*k)}c.lineTo(W,H);c.closePath();c.fillStyle=lg(0,hy-90,0,hy+260,[[0,mk(l.slice(0,4),d)],[1,mk(['#1a2450','#8d5b80','#d9b0b4','#cfd8d4'],d)]]);c.fill()});
 // palms
 for(let i=0;i<7;i++){let k=lp(V.k*.55,1.15,push),x=540+(i-3)*185*k+R(i)*60*k,y=hy+175*k+R(i+5)*26*k,s=k*(.8+R(i+8)*.5);sv(()=>{c.translate(x,y);c.scale(s,s);let col=mk(['#0c1430','#2c2850','#3f5570','#3f7a78'],d);c.strokeStyle=col;c.lineCap='round';c.lineWidth=8;c.beginPath();c.moveTo(0,40);c.quadraticCurveTo(6,-40,0,-92);c.stroke();c.lineWidth=5;for(let a=0;a<9;a++){let g=-Math.PI*(a/8),sw=Math.sin(t*1.3+i+a)*3;c.beginPath();c.moveTo(0,-92);c.quadraticCurveTo(Math.cos(g)*36,-92+Math.sin(g)*40-14,Math.cos(g)*64+sw,-92+Math.sin(g)*34+24);c.stroke()}})}
}

const PAL=[['#fffaf0','#efe2cb','#d8c6a8'],['#ffe3e0','#f4c2c0','#dd9ea4'],['#dff3ee','#b4dcd6','#8bbfbd'],['#fff0c9','#f5d68f','#dcb566'],['#e6e4fb','#c3bdea','#a09ad0'],['#dcefff','#aed3ef','#84b2d6']];
function bird(x,y,s,fl,pal,rot=0,sx=1,al=1,open=1){sv(()=>{c.globalAlpha*=al;c.translate(x,y);c.scale(sx,1);c.rotate(rot);c.scale(s,s);const [A,B,C]=PAL[pal],g='#cf9a3c';const f=fl*open;
 poly([[-14,-4],[36,-6],[26,-96*f]],C,g,1.4);poly([[10,-5],[36,-6],[26,-96*f]],B,g,1);
 poly([[-104,-34],[-26,-2],[0,36]],B,g,1.4);poly([[-104,-34],[-26,-2],[-34,-8]],C,g,1);
 poly([[-28,-4],[52,-6],[2,38]],A,g,1.4);poly([[12,-5],[52,-6],[2,38]],B,g,1);
 poly([[34,-6],[52,-4],[92,-60],[84,-62]],A,g,1.4);poly([[52,-4],[44,8],[92,-60]],C,g,1);
 poly([[84,-62],[94,-60],[122,-44]],'#f3b765',g,1.4);
 let tx=-34,ty=-124*f;poly([[-30,0],[8,8],[tx,ty]],B,g,1.4);poly([[8,8],[38,-2],[tx,ty]],A,g,1.6);
 c.strokeStyle='rgba(120,130,170,.35)';c.lineWidth=1.3;for(let i=1;i<4;i++){let k=i/4.6;c.beginPath();c.moveTo(lp(12,tx,k),lp(6,ty,k));c.lineTo(lp(33,tx,k),lp(0,ty,k));c.stroke()}
})}
const flap=(t,o,sp=9)=>.25+.75*Math.sin(t*sp+o);

function sheet(t){ // drawn lines on the page, local 400x520
 rr(-200,-260,400,520,5,lg(-200,-260,200,260,[[0,'#fffdf6'],[1,'#f3e7cf']]),'#d9c49a',2);
 sv(()=>{c.fillStyle='#33406f';c.font='700 34px RQ';c.textAlign='center';c.direction='rtl';c.fillText('ورقة الاختبار',0,-205);c.strokeStyle='#cf9a3c';c.lineWidth=2.5;c.beginPath();c.moveTo(-70,-185);c.lineTo(70,-185);c.stroke()});
 for(let i=0;i<8;i++){let y=-140+i*46;c.strokeStyle='rgba(120,150,200,.35)';c.lineWidth=1.5;c.beginPath();c.moveTo(-170,y+9);c.lineTo(170,y+9);c.stroke();
  let p=i<6?1:(i==6?seg(t,.6,3.9):seg(t,4.4,6.6)),end=lp(168,i==7?-60:-150+R(i)*70,p);c.strokeStyle='#33406f';c.lineWidth=3.2;c.lineCap=c.lineJoin='round';c.beginPath();let on=false;
  for(let x=168;x>end;x-=3){let w=Math.floor((168-x)/ (38+R(i)*14)),gap=((168-x)%(38+R(i)*14))<7;let yy=y+Math.sin(x*.42+i*2)*5*(.5+R(w+i*7))+Math.sin(x*.13)*2.5;if(gap){on=false;continue}on?c.lineTo(x,yy):c.moveTo(x,yy);on=true}c.stroke();
  if(i==6||i==7)penTip[i]=[end,y+Math.sin(end*.42)*5]}
}
const penTip={};
function pencil(x,y,a,al){sv(()=>{c.globalAlpha=al;c.translate(x,y);c.rotate(a);c.fillStyle='rgba(20,15,40,.0)';poly([[0,0],[-9,-34],[9,-34]],'#f0cf9f');poly([[0,0],[-3,-12],[3,-12]],'#2f3358');rr(-9,-200,9,167,0,'#f2b14a');rr(0,-200,9,167,0,'#d98f35');rr(-9.5,-214,19,16,1,'#d9dbe6');rr(-9,-236,18,23,6,'#ee8f98')})}
function foldPaper(p){ // p 0..1
 const F='#fffaf0',Bk='#f7dcae',S='#cf9a3c';let a=q(seg(p,0,.26)),b=q(seg(p,.30,.60)),d=q(seg(p,.64,.95));
 sv(()=>{c.translate(0,lp(0,60,a));c.rotate(-Math.PI*.75*b);
  let hyp=[[200,-200],[-200,200]];
  const refl=(P,k)=>{let u=[P[0]+0,P[1]+0],m=(u[0]+u[1])/2;/*foot on x=-y*/let fx=(u[0]-u[1])/2,fy=-fx;return[fx+k*(u[0]-fx),fy+k*(u[1]-fy)]};
  c.translate(0,0);sv(()=>{c.translate(0,-0);
   if(b<=0){c.translate(0,0);poly([[-200,-260],[200,-260],[200,140],[-200,140]],F,S,2);let k=lp(1,-1,a);poly([[-200,140],[200,140],[200,140+120*k],[-200,140+120*k]],k>0?F:Bk,S,2)}
   else{ // square centred at 0,-60 -> shift
    c.translate(0,-60*(1-b));let A=[-200,-200];
    if(d<=0){poly([A,hyp[0],hyp[1]],F,S,2);let k=lp(1,-1,b);poly([hyp[0],refl([200,200],k),hyp[1]],k>0?F:Bk,S,2)}
    else{let k=lp(1,-1,d);const m=P=>{let s=(P[0]+P[1])/2,e=(P[0]-P[1])/2;return[s+k*e,s-k*e]};poly([A,[0,0],hyp[1]],Bk,S,2);poly([A,[0,0],m(hyp[0])],k>0?F:'#ffeccb',S,2)}
   }})})}

function flower(x,y,s,b,t,m){sv(()=>{c.translate(x,y);c.scale(s,s);poly([[-42,-70],[42,-70],[32,0],[-32,0]],mix('#8c4a4a','#e08a6d',m),mix('#54283a','#a8563f',m),3);rr(-48,-84,96,20,5,mix('#a05a55','#ef9f80',m),mix('#54283a','#a8563f',m),3);
 const st=[[-22,-150,-.25,0],[4,-190,.05,1],[30,-145,.3,2]];st.forEach(([a,h,r,i])=>{let sw=Math.sin(t*1.1+i)*4;c.strokeStyle=mix('#2f5a57','#5fa06a',m);c.lineWidth=6;c.lineCap='round';c.beginPath();c.moveTo(a*.3,-82);c.quadraticCurveTo(a*.4,h*.7,a+sw,h);c.stroke();c.fillStyle=c.strokeStyle;c.beginPath();c.ellipse(a*.6+14,-112,17,7,-.6,0,7);c.ellipse(a*.6-14,-120,17,7,.6,0,7);c.fill();
  sv(()=>{c.translate(a+sw,h);c.rotate(r);let o=back(cl(b*1.5-i*.22));if(o<.05){c.fillStyle='#b8697e';c.beginPath();c.ellipse(0,-9,9,16,0,0,7);c.fill()}else{for(let k=0;k<6;k++){sv(()=>{c.rotate(k*Math.PI/3);c.fillStyle=k%2?'#f7a9b0':'#ffc4c2';c.strokeStyle='#d9808d';c.lineWidth=1.5;c.beginPath();c.ellipse(0,-18*o,11*o+2,18*o+2,0,0,7);c.fill();c.stroke()})}c.fillStyle='#ffd36e';c.beginPath();c.arc(0,0,9*o,0,7);c.fill()}})})})}

function room(t,m,open,lampA){ // m = morning
 const [wx,wy,ww,wh]=V.win,dy=V.desk,k=V.k,ln=mix('#0c1230','#8a5a45',m);
 // wall with hole
 c.beginPath();c.rect(-300,-300,W+600,H+600);c.moveTo(wx,wy);c.lineTo(wx,wy+wh);c.lineTo(wx+ww,wy+wh);c.lineTo(wx+ww,wy);c.closePath();c.fillStyle=lg(0,0,0,dy,[[0,mix('#141d47','#f6e3d2',m)],[1,mix('#233066','#f9d3bd',m)]]);c.fill('evenodd');
 sv(()=>{c.beginPath();c.rect(-300,-300,W+600,dy+300);c.rect(wx,wy,ww,wh);c.clip('evenodd');c.strokeStyle=mix('#3a4a8a','#ffffff',m,.22);c.lineWidth=3;for(let x=-30;x<W+60;x+=72){for(let y=20;y<dy;y+=96){let o=(Math.round(x/72)%2)*48;c.beginPath();c.moveTo(x,y+o);c.quadraticCurveTo(x+9,y+o-13,x,y+o-26);c.quadraticCurveTo(x-9,y+o-13,x,y+o);c.stroke()}}});
 // panes
 const fr=mix('#7a4a3c','#fff4e6',m),fr2=mix('#53302f','#e7c6a8',m);
 [0,1].forEach(s=>{let hw=ww/2,sx=lp(1,.16,open),h0=s?wx+ww:wx;sv(()=>{c.translate(h0,wy);c.scale(s?-sx:sx,1);let sk=open*46*k;const P=(x,y)=>[x,y+(y<wh/2?-1:1)*sk*(x/hw)];
  poly([P(0,0),P(hw,0),P(hw,wh),P(0,wh)],`rgba(190,215,255,${lp(.07,.14,m)})`);
  c.strokeStyle=fr;c.lineWidth=20*k;c.beginPath();[[0,0],[hw,0],[hw,wh],[0,wh]].forEach((p,i)=>{let a=P(...p);i?c.lineTo(...a):c.moveTo(...a)});c.closePath();c.stroke();c.lineWidth=10*k;[1/3,2/3].forEach(v=>{c.beginPath();c.moveTo(0,wh*v);c.lineTo(hw,wh*v);c.stroke()});c.beginPath();c.moveTo(hw/2,0);c.lineTo(hw/2,wh);c.stroke();
  c.fillStyle='rgba(255,255,255,.07)';c.beginPath();c.moveTo(hw*.15,wh*.3);c.lineTo(hw*.5,0);c.lineTo(hw*.7,0);c.lineTo(hw*.15,wh*.5);c.fill()})});
 c.strokeStyle=fr2;c.lineWidth=40*k;c.strokeRect(wx-10,wy-10,ww+20,wh+20);c.strokeStyle=fr;c.lineWidth=26*k;c.strokeRect(wx-10,wy-10,ww+20,wh+20);
 rr(wx-56*k,wy+wh+6,ww+112*k,34*k,6,fr,fr2,4);
 // curtains
 rr(wx-150*k,wy-66*k,ww+300*k,14*k,7,'#c8963e');[0,1].forEach(s=>sv(()=>{c.translate(s?wx+ww+135*k:wx-135*k,wy-60*k);c.scale(s?-1:1,1);let sw=Math.sin(t*.9+s)*8+open*14*Math.sin(t*2.1+s);let hh=wh+150*k;
  for(let i=0;i<5;i++){let x0=i*36*k,x1=(i+1)*36*k+3;c.beginPath();c.moveTo(x0,0);c.quadraticCurveTo(x0+30*k,hh*.45,x0*.55+sw*(i/4),hh);c.lineTo(x1*.55+sw*(i/4)+3,hh+(i%2?6:-4));c.quadraticCurveTo(x1+30*k,hh*.45,x1,0);c.closePath();c.fillStyle=i%2?mix('#41407c','#f6b9ae',m):mix('#51508f','#ffd0c3',m);c.fill()}
  rr(12*k,hh*.6,148*k,15*k,8,'#d9a441')}));
 // desk
 c.fillStyle=lg(0,dy,0,H,[[0,mix('#6b3f33','#d99a6a',m)],[1,mix('#3a2129','#b87750',m)]]);c.fillRect(-300,dy,W+600,H-dy+300);
 c.fillStyle=mix('#8a5743','#efb98a',m);c.fillRect(-300,dy,W+600,9);
 c.lineWidth=2;for(let i=0;i<13;i++){let y=dy+26+i*i*3.6*k+i*18;c.strokeStyle=mix('#2c171f','#8f5638',m,.22);c.beginPath();for(let x=-300;x<W+300;x+=30)c.lineTo(x,y+Math.sin(x*.006+i*1.7)*9+Math.sin(x*.02+i)*2);c.stroke()}
 // sunlight on desk
 if(m>0)sv(()=>{c.globalAlpha=m*.42;c.globalCompositeOperation='screen';poly([[wx+40,dy],[wx+ww-60,dy],[wx+ww+110,H],[wx-140,H]],lg(0,dy,0,H,[[0,'#ffdc9c'],[1,'rgba(255,200,130,0)']]))});
 const sh=(x,y,rx,ry)=>{c.fillStyle=mix('#140a18','#7a4030',m,.32);c.beginPath();c.ellipse(x,y,rx,ry,0,0,7);c.fill()};
 // books + clock
 sv(()=>{c.translate(895,dy+62*k);c.scale(k,k);sh(-5,6,165,20);[['#c45b62',300,46,-4],['#3f8f92',270,42,10],['#e0a94a',240,40,-8]].reduce((y,[col,w,h,o])=>{rr(o-w/2,y-h,w,h,7,mix(col,col,0),mix('#1b1230','#7a3b30',m),3);c.fillStyle='#fff2d6';c.fillRect(o-w/2+6,y-h+9,w-52,h-18);c.fillStyle='rgba(120,90,60,.35)';for(let j=1;j<3;j++)c.fillRect(o-w/2+6,y-h+9+j*(h-18)/3,w-52,1.5);c.fillStyle='rgba(255,240,200,.75)';c.fillRect(o+w/2-34,y-h,7,h);return y-h},0);
  c.translate(-14,-196);c.strokeStyle='#b57c2c';c.lineWidth=9;c.lineCap='round';c.beginPath();c.moveTo(-34,46);c.lineTo(-46,66);c.moveTo(34,46);c.lineTo(46,66);c.stroke();c.fillStyle='#e7b453';[[-34],[34]].forEach(([a])=>{c.beginPath();c.arc(a,-52,20,0,7);c.fill()});
  c.fillStyle='#e9b957';c.beginPath();c.arc(0,0,62,0,7);c.fill();c.fillStyle='#fff8e6';c.beginPath();c.arc(0,0,50,0,7);c.fill();c.fillStyle='#33406f';for(let i=0;i<12;i++){let a=i*Math.PI/6;c.beginPath();c.arc(Math.cos(a)*41,Math.sin(a)*41,i%3?2:4,0,7);c.fill()}
  let ts=Math.min(t,6.9),tick=Math.floor(ts)+back(cl((ts%1)*5)),H2=(a,l,w,col)=>{c.strokeStyle=col;c.lineWidth=w;c.beginPath();c.moveTo(0,0);c.lineTo(Math.sin(a)*l,-Math.cos(a)*l);c.stroke()};H2(m>.5?4.1:5.8,24,6,'#33406f');H2(m>.5?1:.2,35,4.5,'#33406f');H2((tick-7)*Math.PI/30*5,38,2.5,'#d8545f');c.fillStyle='#d8545f';c.beginPath();c.arc(0,0,5,0,7);c.fill();
  let r=seg(t,7,7.9);if(r>0&&r<1){c.globalAlpha=1-r;c.strokeStyle='#ffe2a0';c.lineWidth=5;c.beginPath();c.arc(0,0,62+r*70,0,7);c.stroke()}});
 // flower pot
 sv(()=>{sh(700,dy+30*k,52*k,9*k)});flower(700,dy+30*k,k,m,t,m);
 // lamp
 sv(()=>{c.translate(150,dy+58*k);c.scale(k,k);sh(6,4,100,16);let g='#d9a441',gd='#96682a';rr(-70,-20,140,24,12,g,gd,3);c.strokeStyle=gd;c.lineWidth=16;c.lineJoin=c.lineCap='round';c.beginPath();c.moveTo(0,-20);c.lineTo(-48,-210);c.lineTo(66,-350);c.stroke();c.strokeStyle=g;c.lineWidth=10;c.stroke();c.fillStyle=g;c.beginPath();c.arc(-48,-210,15,0,7);c.fill();
  c.translate(66,-350);c.rotate(-.42);if(lampA>0){c.fillStyle=`rgba(255,246,205,${lampA})`;c.beginPath();c.ellipse(0,84,66,20,0,0,7);c.fill()}poly([[-24,-14],[24,-14],[78,82],[-78,82]],mix('#3f9a9a','#59b3ad',m),'#1f5c63',4);rr(-26,-34,52,24,8,g,gd,3)});
 // mug
 sv(()=>{c.translate(215,dy+(H>1600?300:200));c.scale(k,k);sh(4,4,72,14);c.strokeStyle=mix('#d97f83','#f39a92',m);c.lineWidth=13;c.beginPath();c.arc(-56,-52,25,1.2,5.1);c.stroke();rr(-52,-104,104,108,[8,8,26,26],mix('#e58f8f','#ffaaa0',m),mix('#6b2f45','#b45a55',m),3);c.fillStyle='#fff0dc';star4(0,-48,22,.9,'#fff0dc');c.fillStyle='#5b3327';c.beginPath();c.ellipse(0,-102,50,10,0,0,7);c.fill();
  c.strokeStyle='rgba(255,245,230,.5)';c.lineWidth=5;c.lineCap='round';for(let j=0;j<3;j++){c.globalAlpha=(1-m)*.6*(.6+.4*Math.sin(t+j));c.beginPath();for(let y=0;y<90;y+=6)c.lineTo((j-1)*20+Math.sin(y*.07-t*2+j)*9*(y/60),-120-y);c.stroke()}});
 // night shade + lamp glow
 if(m<1)sv(()=>{c.globalCompositeOperation='multiply';c.globalAlpha=(1-m)*.5*(1-PUSH);let ly=dy+60*k;c.fillStyle=rg(420,ly,1050*k+150,[[0,'#ffffff'],[.45,'#cdbccd'],[1,'#525a9a']]);c.fillRect(-300,-300,W+600,H+600)});
 if(lampA>0)sv(()=>{c.globalCompositeOperation='screen';c.globalAlpha=lampA*(1-PUSH)*(.93+.07*Math.sin(t*3.1));let lx=150+100*k,ly=dy-225*k;c.fillStyle=rg(lx,ly,620*k,[[0,'rgba(255,205,120,.62)'],[.3,'rgba(255,170,90,.26)'],[1,'rgba(255,150,80,0)']]);c.fillRect(-300,-300,W+600,H+600);poly([[lx-60*k,ly],[lx+70*k,ly+20*k],[900,H+40],[-160,H+40]],lg(0,ly,0,H,[[0,'rgba(255,214,140,.32)'],[1,'rgba(255,190,110,.05)']]))});
}

let tc;
function text(s,y,size,t0,t1,t,day,dur=1.5){let a=seg(t,t0,t0+dur),o=1-io(seg(t,t1-.5,t1));if(a<=0||o<=0)return;
 if(!tc){tc=document.createElement('canvas');tc.width=W}tc.height=Math.round(size*2.6);let x=tc.getContext('2d'),b=size*1.55;x.clearRect(0,0,W,tc.height);x.font=`700 ${size}px RQ`;x.direction='rtl';x.textAlign='center';let w=x.measureText(s).width;if(w>W-130){size*=(W-130)/w;x.font=`700 ${size}px RQ`;w=W-130}
 let g=x.createLinearGradient(0,b-size,0,b+size*.35);(day?['#8a3f3a','#5a2350','#8a3f3a']:['#fff1c4','#eab650','#fbe3a0']).forEach((k,i)=>g.addColorStop(i/2,k));
 x.shadowColor=day?'rgba(255,250,235,.95)':'rgba(6,8,30,.75)';x.shadowBlur=day?26:14;x.shadowOffsetY=day?0:4;x.fillStyle=g;x.fillText(s,W/2,b);if(day)x.fillText(s,W/2,b);
 let e=W/2+w/2+60-(w+200)*io(a);x.shadowColor='transparent';x.globalCompositeOperation='destination-in';let m=x.createLinearGradient(e-10,0,e+80,0);m.addColorStop(0,'rgba(0,0,0,0)');m.addColorStop(1,'#000');x.fillStyle=m;x.fillRect(0,0,W,tc.height);x.globalCompositeOperation='source-over';
 sv(()=>{c.globalAlpha=o;c.drawImage(tc,0,y-b-(1-o)*24);if(a<1){let ex=e+40;for(let i=0;i<12;i++)star4(ex+R(i+Math.floor(t*12))*80,y-size*.3+(R(i*3+Math.floor(t*12))-.5)*size*1.1,5+R(i)*9,.8*Math.sin(a*Math.PI))}})}

function feather(x,y,r,s,al){sv(()=>{c.globalAlpha=al;c.translate(x,y);c.rotate(r);c.scale(s,s);c.beginPath();c.moveTo(-80,8);c.bezierCurveTo(-40,-34,50,-36,96,-6);c.bezierCurveTo(50,22,-30,28,-80,8);c.fillStyle=lg(-80,0,96,0,[[0,'#ffe9b0'],[1,'#e2a23a']]);c.fill();c.strokeStyle='#b97f2a';c.lineWidth=2;c.stroke();c.beginPath();c.moveTo(-120,18);c.quadraticCurveTo(0,-2,92,-6);c.lineWidth=3;c.stroke();c.lineWidth=1.3;for(let i=0;i<9;i++){let u=-60+i*16;c.beginPath();c.moveTo(u,4-i*.9);c.lineTo(u+20,-17);c.moveTo(u,4-i*.9);c.lineTo(u+20,14);c.stroke()}})}

function medal(x,y,s,al,t){if(al<=0)return;sv(()=>{c.globalAlpha=al;c.translate(x,y);c.scale(s,s);c.fillStyle=rg(0,0,520,[[0,'rgba(255,250,228,.95)'],[.5,'rgba(255,240,200,.5)'],[1,'rgba(255,240,200,0)']]);c.beginPath();c.arc(0,0,520,0,7);c.fill();
 sv(()=>{c.rotate(t*.06);for(let i=0;i<28;i++){c.rotate(Math.PI*2/28);c.fillStyle='#fffaf0';c.strokeStyle='#e2b65c';c.lineWidth=2.5;c.beginPath();c.arc(0,-268,33,0,7);c.fill();c.stroke();c.fillStyle='#f3cf87';c.beginPath();c.arc(0,-277,6,0,7);c.fill()}});
 c.fillStyle='#ffffff';c.strokeStyle='#d9a441';c.lineWidth=5;c.beginPath();c.arc(0,0,266,0,7);c.fill();c.stroke();c.lineWidth=1.8;c.beginPath();c.arc(0,0,252,0,7);c.stroke();
 let w=400,h=w*LOGO.height/LOGO.width;if(h>330){w*=330/h;h=330}c.globalCompositeOperation='multiply';c.imageSmoothingQuality='high';c.drawImage(LOGO,-w/2,-h/2,w,h)})}

function draw(t){
 c.setTransform(1,0,0,1,0,0);c.globalAlpha=1;c.globalCompositeOperation='source-over';const k=V.k,tall=H>1600;
 const out=q(seg(t,13.4,16)),ret=q(seg(t,22.3,24.4)),push=out*(1-ret),d=io(seg(t,12.6,18.5)),open=q(seg(t,12.2,13.9));
 const m=t>20?1:0,lamp=t>20?0:1;
 PUSH=push;sky(t,d,push);
 // medallion between sky and room
 let mv=q(seg(t,18.2,19.8));
 let mp=[lp(lp(V.bdg[0],V.logoC[0],mv),V.c[0],ret),lp(lp(V.bdg[1],V.logoC[1],mv),V.c[1]-(tall?55:28),ret)],mS=lp(lp(V.bdg[2],tall?1.08:.86,mv),tall?.70:.50,ret);
 {let a=io(seg(t,18.2,20))*(1-io(seg(t,22.4,23.6)));if(a>0)for(let i=0;i<12;i++){let th=t*.8+i*Math.PI/6,R1=tall?445:425,R2=tall?450:365,x=mp[0]+Math.cos(th)*R1*lp(.6,1,a),y=mp[1]+Math.sin(th)*R2*lp(.6,1,a),vx=-Math.sin(th);let sx=(vx<0?-1:1)*Math.max(.35,Math.min(1,Math.abs(vx)*1.8));bird(x,y,(.62+.1*(i%3))*(tall?1:.85),flap(t,i*1.3,10),i%6,-.15*Math.cos(th)*0-.1,sx,a)}}
 if(t>=18.2)medal(mp[0],mp[1],mS,1,t);
 // room
 let s=Math.exp(lp(0,Math.log(4.2),push));
 let zoom=1+.04*io(seg(t,0,4))+(tall?.045:.03)*q(seg(t,3.8,5.6))*(1-q(seg(t,7.8,9.4)))-.04*io(seg(t,9,12));if(t>20)zoom=1+.03*io(seg(t,25,28));
 if(push<.985)sv(()=>{c.translate(V.c[0],V.c[1]);c.scale(s,s);c.translate(-V.c[0],-V.c[1]);let fx=540,fy=tall?880:560;c.translate(fx,fy);c.scale(zoom,zoom);c.translate(-fx,-fy);
  room(t,m,open,lamp);
  // paper on desk
  if(t<8.2){let L=q(seg(t,7.6,8.2))*0;sv(()=>{c.translate(...V.paper);c.transform(1,0,-.10,.62,0,0);c.rotate(-.07);c.scale((H>1600?1.03:1.12)*k,(H>1600?1.03:1.12)*k);sv(()=>{c.fillStyle='rgba(15,8,25,.35)';c.fillRect(-190,-246,404,522)});sheet(t)});
   let tip=t<4.15?penTip[6]:penTip[7],P=(x,y)=>{x*=(H>1600?1.03:1.12)*k;y*=(H>1600?1.03:1.12)*k;let X=x*Math.cos(.07)+y*Math.sin(.07),Y=-x*Math.sin(.07)+y*Math.cos(.07);return[V.paper[0]+X-.10*Y,V.paper[1]+.62*Y]};
   let p6=P(...penTip[6]),p7=P(...penTip[7]),mv=q(seg(t,3.9,4.4)),p=[lp(p6[0],p7[0],mv),lp(p6[1],p7[1],mv)-Math.sin(mv*Math.PI)*40];if(t<.6)p=P(...penTip[6]);
   let rest=q(seg(t,6.7,7.5));let tx=V.paper[0]+345*k,ty=V.paper[1]+70*k;sv(()=>{c.scale(1,1);let wr=rest>0?0:Math.sin(t*22)*.03;pencil(lp(p[0],tx,rest),lp(p[1],ty,rest)-Math.sin(rest*Math.PI)*70,lp(.55,2.5,rest)+wr,1)})}
  else if(t<20)pencil(V.paper[0]+345*k,V.paper[1]+70*k,2.5,1);
  if(t>20){let f=seg(t,23.9,26.4),e=io(f),fx2=lp(V.c[0]+60,480,e)+Math.sin(f*11)*120*(1-f),fy2=lp(V.c[1]+40,(V.paper[1]-20)-10,e);if(f>=1||f>.95)0;sv(()=>{c.fillStyle='rgba(90,40,30,.25)';c.globalAlpha=e;c.beginPath();c.ellipse(480,(V.paper[1]-20)+14,110*k,16*k,0,0,7);c.fill()});if(t>23.9)feather(fx2,fy2,lp(0,-.12,e)+Math.cos(f*11)*.45*(1-f),1.25*k,io(seg(t,23.9,24.3)));
   if(f>=.97)for(let i=0;i<7;i++)star4(480+Math.cos(i*.9)*150*k,(V.paper[1]-20)-20+Math.sin(i*.9)*60*k,11*k,.5+.5*Math.sin(t*5+i))}
 });
 // rising paper & fold
 if(t>=8.2&&t<11.75){let l=q(seg(t,8.2,9.1));let al=1-io(seg(t,11.45,11.75));sv(()=>{let x=lp(V.paper[0],V.hold[0],l),y=lp(V.paper[1],V.hold[1],l)+Math.sin(t*2.4)*8*l;c.globalAlpha=al;c.fillStyle=rg(x,y,430*k,[[0,`rgba(255,226,150,${.5*l})`],[1,'rgba(255,220,140,0)']]);c.fillRect(0,0,W,H);c.translate(x,y);c.transform(1,0,-.10*(1-l),lp(.62,1,l),0,0);c.rotate(-.07*(1-l));let z=lp(H>1600?1.03:1.12,1.0,l)*k*lp(1,.8,seg(t,10.8,11.7));c.scale(z,z);let fl=seg(t,8.95,9.45);c.scale(Math.max(.02,Math.abs(Math.cos(fl*Math.PI))),1);if(fl<.5)sheet(8);else foldPaper(seg(t,9.4,11.6))})}
 // main bird
 if(t>=11.4&&t<18.6){let b=back(seg(t,11.4,12.3)),g=q(seg(t,12.9,15.2)),h=seg(t,15,18.6);let x=V.hold[0]+Math.sin(t*1.1)*12,y=V.hold[1]+Math.sin(t*3)*16,s=1.75*k*b;
  let p=[lp(x,V.c[0]+30,g),lp(y,V.c[1]-10,g)-Math.sin(g*Math.PI)*60],ss=s*lp(1,.72,g);
  let e=io(h);p[0]+=e*300+Math.sin(h*5)*-130*(1-h);p[1]-=e*(tall?330:230)-Math.sin(h*4)*60;ss*=lp(1,.5,e);
  if(t<12.6)sv(()=>{c.globalAlpha=1-seg(t,11.9,12.6);c.fillStyle=rg(x,y,420*k,[[0,'rgba(255,248,215,.95)'],[.4,'rgba(255,214,120,.45)'],[1,'rgba(255,214,120,0)']]);c.fillRect(0,0,W,H)});
  bird(p[0],p[1],Math.max(.01,ss),flap(t,0,8),0,-.12-.1*Math.sin(h*4),1,1-io(seg(t,18,18.6)),io(seg(t,11.5,12.4)));
  for(let i=0;i<34;i++){let a=(t*.55+R(i))%1,ang=R(i+9)*6.28;star4(p[0]-a*130*k*(g>.1?1.5:0)+Math.cos(ang+t)*(60+a*230)*k,p[1]+Math.sin(ang+t)*(60+a*230)*k*.8,(5+R(i+3)*10)*k,(1-a)*.9*(1-seg(t,17.6,18.6)))}}
 // flock
 if(t>14.2&&t<20.4)for(let i=0;i<17;i++){let u=seg(t,14.3+i*.17+R(i)*.3,17.6+i*.17);if(u<=0||u>=1)continue;let e=1-Math.pow(1-u,1.6),x=lp(-190-R(i+2)*150+(i%4)*130,W*(.55+R(i+4)*.6),e)+Math.sin(u*6+i)*45,y=lp(H*(.80+R(i+6)*.32),H*(.05+R(i+7)*.42),e)-Math.sin(u*3.1)*70;bird(x,y,lp(2.0,.42,e)*k*(.8+R(i)*.4),flap(t,i*1.9,9+R(i)*3),(i%5)+1,-.42+u*.25,1,io(cl(u*8))*(1-io((u-.86)/.14)))}
 // floating dust
 for(let i=0;i<26;i++){let x=(R(i+600)*W+Math.sin(t*.5+i)*40),y=((R(i+700)*H-t*(10+R(i)*18))%H+H)%H;c.globalAlpha=.25+.3*Math.sin(t*1.7+i);if(c.globalAlpha>0){c.fillStyle='#ffe3a0';c.beginPath();c.arc(x,y,1.5+R(i)*3,0,7);c.fill()}}c.globalAlpha=1;
 if(t<18.2)medal(mp[0],mp[1],mS,1,t);
 // texts
 text('خلف كلّ ورقة… حكايةُ سهر',V.txt,V.ts,.5,4.2,t,0);
 text('وآخرُ سطرٍ… كُتِب',V.txt,V.ts*1.05,4.5,8.1,t,0,1.4);
 text('انتهت الاختبارات',V.txt,V.ts*1.35,9.0,13.3,t,0,1.4);
 text('والآن… حلّقنَ',tall?450:300,V.ts*1.5,15.4,18.5,t,1,1.1);
 text('تعبُكنّ أزهر',V.flT,V.ts*1.45,19.4,22.6,t,1,1.1);
 text('إجازة سعيدة',tall?225:130,V.ts*1.45,24.1,60,t,1,1);
 text('نفخر بكنّ جميلات أم مالك',tall?385:248,V.ts*.92,25.4,60,t,1,1.3);
 // grain + vignette + fades
 sv(()=>{c.globalCompositeOperation='soft-light';c.globalAlpha=.30;c.drawImage(grain[Math.floor(t*8)%4],0,0,W,W*H/W>W?H:W);});
 let v=lp(.5,.10,Math.max(d*.999,m));c.fillStyle=rg(W/2,H*.5,H*.68,[[.55,'rgba(8,8,35,0)'],[1,`rgba(8,8,35,${v})`]]);c.fillRect(0,0,W,H);
 let fb=1-seg(t,0,.5);if(fb>0){c.fillStyle=`rgba(10,14,40,${fb*.6})`;c.fillRect(0,0,W,H)}
}

function credit(){c.setTransform(1,0,0,1,0,0);sv(()=>{c.globalAlpha=1;c.globalCompositeOperation='source-over';const tall=H>1600,y=tall?1765:1302,h=64,A='مديرة المدرسة: أ. أحلام الحمدانية',B='@EduGovNBT2264';
 c.font='700 31px TL, TJ';c.textBaseline='middle';c.direction='rtl';const wa=c.measureText(A).width;c.direction='ltr';const wb=c.measureText(B).width,ic=78,gap=34,w=wa+wb+ic+gap*2+76,x=(W-w)/2;
 c.shadowColor='rgba(30,15,50,.28)';c.shadowBlur=18;c.shadowOffsetY=4;rr(x,y-h/2,w,h,h/2,'rgba(255,251,241,.93)');c.shadowColor='transparent';rr(x,y-h/2,w,h,h/2,null,'#d9a441',2.5);
 c.fillStyle='#3a2458';c.direction='rtl';c.textAlign='right';c.fillText(A,x+w-38,y+3);
 const sx=x+38+ic+wb+gap;c.fillStyle='#d9a441';c.fillRect(sx-1,y-17,2.5,34);
 c.direction='ltr';c.textAlign='left';c.fillStyle='#0d6f86';c.fillText(B,x+38+ic,y+3);
 c.strokeStyle='#0d6f86';c.lineWidth=3;let ix=x+38;c.beginPath();c.roundRect(ix,y-14,28,28,8);c.stroke();c.beginPath();c.arc(ix+14,y,6.5,0,7);c.stroke();c.beginPath();c.arc(ix+21.5,y-7.5,1.9,0,7);c.fill();
 ix+=38;c.lineWidth=2.6;c.beginPath();c.moveTo(ix+1,y-12);c.lineTo(ix+7,y-12);c.lineTo(ix+25,y+12);c.lineTo(ix+19,y+12);c.closePath();c.stroke();c.beginPath();c.moveTo(ix+24,y-12);c.lineTo(ix+14.5,y-1.8);c.moveTo(ix+11,y+2);c.lineTo(ix+2,y+12);c.stroke()})}
