// «قطار الأعوام» — 28s
const D=[0];(()=>{for(let i=1;i<=900;i++){let t=i/30,v=900*io(seg(t,2.2,6.5))*(1-io(seg(t,18.6,23)));D.push(D[i-1]+v/30)}})();
const Dt=t=>{let f=cl(t,0,29.9)*30,i=Math.floor(f);return lp(D[i],D[i+1],f-i)};
const Ft=t=>{let a=lp(230,-960,io(seg(t,5.2,10.4)));a=lp(a,235,io(seg(t,10.6,13.8)));return lp(a,-296,io(seg(t,18.6,22.8)))};
const St=t=>Dt(t)+Ft(t);
const E1=540-St(11.8),E2=540-St(17.3),ST2=540-St(27.5);
const RY=()=>G.tall?1310:950, Zt=t=>(G.tall?1:.80)*lp(1,G.tall?.62:.62,io(seg(t,18.6,22.8)))*lp(1.06,1,io(seg(t,0,5)));
const mod=(a,n)=>((a%n)+n)%n;
function hills(sp,y,am,per,cols,seed,t,ext=0){let s=Dt(t)*sp;c.beginPath();c.moveTo(-10,H);for(let x=-10;x<=W+20;x+=10){let u=x-s+seed*997;let h=Math.sin(u/per)*.5+Math.sin(u/per*2.3+seed)*.28+Math.abs(mod(u/per*.9,2)-1)*ext;c.lineTo(x,y-h*am)}c.lineTo(W+20,H);c.closePath();c.fillStyle=lg(0,y-am,0,y+am*2.4,[[0,cols[0]],[1,cols[1]]]);c.fill()}
function palm(x,y,s,col,t,i){sv(()=>{c.translate(x,y);c.scale(s,s);c.strokeStyle=col;c.lineCap='round';c.lineWidth=9;c.beginPath();c.moveTo(0,30);c.quadraticCurveTo(8,-50,0,-120);c.stroke();c.lineWidth=6;for(let a=0;a<9;a++){let g=-Math.PI*a/8,w=Math.sin(t*1.4+i+a)*3;c.beginPath();c.moveTo(0,-120);c.quadraticCurveTo(Math.cos(g)*40,-122+Math.sin(g)*44-14,Math.cos(g)*70+w,-118+Math.sin(g)*36+28);c.stroke()}})}
function house(x,y,s,A,B,lit,i){sv(()=>{c.translate(x,y);c.scale(s,s);const w=120+R(i)*60,h=90+R(i+3)*80;rr(-w/2,-h,w,h+40,3,A);c.fillStyle=B;for(let k=0;k<6;k++)c.fillRect(-w/2+k*w/6+3,-h-12,w/6-7,14);[-.28,.08].forEach((o,j)=>{rr(o*w,-h*.68,24,34,[12,12,0,0],lit)});if(R(i+8)>.6){c.fillStyle=A;c.beginPath();c.arc(0,-h-6,30,Math.PI,0);c.fill()}})}
function bg(t,day){const ry=RY(),k=G.k;
 if(!day){c.fillStyle=lg(0,0,0,ry,[[0,'#141b52'],[.35,'#4a3687'],[.62,'#b2568d'],[.82,'#f58a6b'],[1,'#ffc27a']]);c.fillRect(0,0,W,H);
  for(let i=0;i<130;i++){let y=R(i+300)*ry*.62;c.globalAlpha=(1-y/(ry*.62))*(.4+.6*Math.abs(Math.sin(t*1.6+i)));c.fillStyle='#fff3d0';c.beginPath();c.arc(R(i+100)*W,y,1+R(i+500)*2.4,0,7);c.fill();if(i%17==0)star4(R(i+100)*W,y,12,1)}c.globalAlpha=1;
  let mx=880,my=G.tall?760:560;glow(mx,my,230*k,'#ffe9b8',.7);moon(mx,my,54*k);
  glow(300,ry-120*k,560*k,'#ffb070',.8)}
 else{c.fillStyle=lg(0,0,0,ry,[[0,'#3f8fe0'],[.4,'#8cc8f5'],[.72,'#ffe2c0'],[1,'#ffd28a']]);c.fillRect(0,0,W,H);
  let sx=540,sy=ry-lp(250,430,eo(seg(t,17.2,24)))*k;glow(sx,sy,900*k,'#ffdf9a',1);sv(()=>{c.translate(sx,sy);c.rotate(t*.05);c.globalAlpha=.20;c.fillStyle='#fff3c8';for(let i=0;i<16;i++){c.rotate(Math.PI/8);c.beginPath();c.moveTo(0,0);c.lineTo(1800,-110);c.lineTo(1800,110);c.fill()}});c.fillStyle=rg(sx,sy,120*k,[[0,'#fffef4'],[.8,'#ffe9a0'],[1,'#ffd66b']]);c.beginPath();c.arc(sx,sy,116*k,0,7);c.fill()}
 for(let i=0;i<9;i++){let dep=.5+R(i+70)*.8,x=mod(R(i+20)*1700+Dt(t)*.05*dep+t*10,1700)-300,y=ry*(.10+.66*R(i+31));sv(()=>{c.globalAlpha=day?.85:.55;let r=k*dep;for(let b=0;b<8;b++){let bx=x+(b-3.5)*50*r,by=y+Math.sin(b*2.1+i)*16*r,q1=(60+46*Math.sin((b+.5)/8*Math.PI))*r;c.fillStyle=rg(bx,by,q1,day?[[0,'rgba(255,255,255,.8)'],[1,'rgba(255,246,235,0)']]:[[0,'rgba(255,170,160,.5)'],[1,'rgba(210,110,160,0)']]);c.fillRect(bx-q1,by-q1,2*q1,2*q1)}})}
 const M=day?[['#a9c3e6','#dfe3ee'],['#7fb0cf','#bfe0d4'],['#74c29a','#4f9f82']]:[['#7a4a8d','#d9748a'],['#54377c','#a24f80'],['#33265f','#5a2f63']];
 hills(.03,ry-210*k,170*k,230*k,M[0],1,t,.9);hills(.07,ry-120*k,130*k,190*k,M[1],2,t,.7);
 let s=Dt(t)*.22;for(let i=0;i<16;i++){let x=mod(i*150*k+s,2400*k)-250;if(x>W+200)continue;let y=ry-40*k+Math.sin(i*2)*12;i%3==1?palm(x,y,k*(1+R(i)*.4),day?'#2f8f6d':'#241c4d',t,i):house(x,y,k*(.8+R(i+4)*.4),day?['#fff6e6','#ffe9cf','#f7e0d0'][i%3]:['#4c3272','#5b3a78','#432d69'][i%3],day?'#ffffff':'#5b3a78',day?'#6fb3cf':'#ffd27a',i)}
 hills(.22,ry-12*k,30*k,150*k,M[2],5,t)}
function viaduct(day,Z){const s=St(TT),dep=(H-RY())/Z+30,A=day?'#f0d2a6':'#6f4a76',B=day?'#c99b6e':'#3c2857',L=day?'#a87850':'#2a1b46';
 // water + arches
 c.fillStyle=lg(0,40,0,dep,day?[[0,'#bfe4ec'],[.55,'#7cc4dc'],[1,'#3f93bf']]:[[0,'#e08a86'],[.5,'#7a4488'],[1,'#2a2160']]);
 c.fillRect(-700,G.tall?400:330,W+1400,dep);sv(()=>{c.strokeStyle=day?'rgba(255,255,255,.55)':'rgba(255,190,170,.4)';c.lineCap='round';c.lineWidth=5;for(let i=0;i<60;i++){let y=(G.tall?420:350)+R(i)*dep*.8,x=mod(R(i+9)*2000+s*.5+Math.sin(TT*1.5+i)*22,2000)-500,l=20+R(i+5)*60;c.globalAlpha=.4+.6*Math.abs(Math.sin(TT*2+i));c.beginPath();c.moveTo(x-l,y);c.lineTo(x+l,y);c.stroke()}});
 c.save();c.beginPath();c.rect(-700,26,W+1400,dep);const P=340;for(let x=mod(s,P)-3*P;x<W+900;x+=P){const w=122,top=150;c.moveTo(x-w,dep+60);c.lineTo(x-w,top+w);c.arc(x,top+w,w,Math.PI,0);c.lineTo(x+w,dep+60);c.closePath()}
 c.fillStyle=lg(0,26,0,dep,[[0,A],[1,B]]);c.fill('evenodd');c.restore();
 for(let x=mod(s,P)-3*P;x<W+900;x+=P){const w=122,top=150;c.strokeStyle=L;c.lineWidth=5;c.beginPath();c.moveTo(x-w,dep);c.lineTo(x-w,top+w);c.arc(x,top+w,w,Math.PI,0);c.lineTo(x+w,dep);c.stroke();
  c.lineWidth=3;for(let a=0;a<=10;a++){let g=Math.PI+a*Math.PI/10;c.beginPath();c.moveTo(x+Math.cos(g)*w,top+w+Math.sin(g)*w);c.lineTo(x+Math.cos(g)*(w+26),top+w+Math.sin(g)*(w+26));c.stroke()}
  sv(()=>{c.globalAlpha=.35;c.lineWidth=2.5;for(let r=0;r<9;r++){let y=300+r*52;c.beginPath();c.moveTo(x+w+8,y);c.lineTo(x+P-w-8,y);c.moveTo(x+w+(r%2?30:62),y);c.lineTo(x+w+(r%2?30:62),y+52);c.stroke()}});
  // vines
  let V1=day?['#5fb27a','#ff8fa3']:['#3c4f7a','#c0608f'];for(let j=0;j<5;j++){let vx=x+P/2-50+j*25,l=40+R(j+Math.round((x-s)/P)*7)*90;c.strokeStyle=V1[0];c.lineWidth=5;c.beginPath();c.moveTo(vx,40);c.quadraticCurveTo(vx+8,40+l/2,vx+Math.sin(TT*1.5+j)*5,40+l);c.stroke();c.fillStyle=V1[0];for(let q1=0;q1<l;q1+=16){c.beginPath();c.ellipse(vx+(q1%32?8:-8),44+q1,9,5,q1,0,7);c.fill()}c.fillStyle=V1[1];c.beginPath();c.arc(vx,44+l,7,0,7);c.fill()}}
 // deck
 rr(-700,18,W+1400,24,0,day?'#fff0d0':'#8a5f8a',L,4);c.fillStyle=day?'#8a5a3c':'#2a1b46';for(let x=mod(s,46)-700;x<W+700;x+=46)c.fillRect(x,8,26,12);c.fillStyle=day?'#8fa0b4':'#d59aa0';c.fillRect(-700,0,W+1400,8);
}
let TT=0;
function wheel(x,r,a,col='#ffb800'){sv(()=>{c.translate(x,-r);c.rotate(-a/r);c.fillStyle='#1b2547';c.beginPath();c.arc(0,0,r,0,7);c.fill();c.strokeStyle=col;c.lineWidth=r*.16;c.beginPath();c.arc(0,0,r*.78,0,7);c.stroke();c.lineWidth=r*.12;for(let i=0;i<8;i++){c.rotate(Math.PI/4);c.beginPath();c.moveTo(0,0);c.lineTo(0,-r*.75);c.stroke()}c.fillStyle='#fff1c4';c.beginPath();c.arc(0,0,r*.22,0,7);c.fill()})}
function loco(t,dist){const L='#0b2a66',bl=lg(0,-250,0,-70,[[0,'#4d95ee'],[.35,'#1c66cc'],[1,'#0a3f94']]),go='#ffb800';let b=Math.sin(dist*.05)*1.6;
 sv(()=>{c.translate(0,b);
 poly([[8,-22],[70,-92],[112,-92],[112,-22]],'#ffb800',L,5);for(let i=0;i<4;i++){c.strokeStyle='#a86d00';c.lineWidth=5;c.beginPath();c.moveTo(24+i*22,-24);c.lineTo(72+i*10,-88);c.stroke()}
 rr(60,-112,420,30,6,'#12357a',L,5);
 rr(78,-232,268,126,[44,10,10,44],bl,L,6);c.fillStyle='rgba(255,255,255,.35)';c.beginPath();c.roundRect(104,-220,226,16,8);c.fill();
 [150,232,312].forEach(x=>{c.fillStyle=go;c.fillRect(x,-231,13,124)});
 rr(70,-222,22,106,8,go,L,5);c.fillStyle='#1b2547';c.beginPath();c.arc(66,-169,24,0,7);c.fill();c.strokeStyle=go;c.lineWidth=6;c.stroke();c.fillStyle='#fff6cf';c.beginPath();c.arc(64,-169,15,0,7);c.fill();
 poly([[112,-228],[156,-228],[150,-300],[118,-300]],'#0d3f8f',L,5);rr(102,-324,64,28,8,go,L,5);
 c.fillStyle=go;c.strokeStyle=L;c.lineWidth=5;c.beginPath();c.arc(218,-232,30,Math.PI,0);c.fill();c.stroke();rr(270,-262,18,32,5,go,L,4);rr(264,-272,30,12,5,'#ffd766',L,4);
 rr(340,-304,136,200,8,bl,L,6);rr(326,-328,166,30,12,go,L,5);rr(362,-282,92,84,10,'#ffe9a8',L,5);
 // driver girl
 sv(()=>{c.beginPath();c.roundRect(364,-280,88,80,9);c.clip();c.translate(404,-206);kid(.62,'#fff','#ff7f8e',t,1)});
 num('A',407,-150,56,'#fff');rr(480,-92,30,14,4,'#1b2547')});
 wheel(118,26,dist);[214,304,404].forEach(x=>wheel(x,46,dist));
 let a=-dist/46,px=Math.cos(a)*24,py=Math.sin(a)*24;c.strokeStyle='#dfe7f5';c.lineWidth=13;c.lineCap='round';c.beginPath();c.moveTo(214+px,-46+py);c.lineTo(404+px,-46+py);c.stroke();c.strokeStyle='#8fa3c8';c.lineWidth=3;c.stroke();
}
function kid(s,hj,dr,t,i,wave=0){sv(()=>{c.scale(s,s);let b=Math.sin(t*3+i*2)*3;c.translate(0,b);const L='#7d5a62';if(wave){c.strokeStyle=dr;c.lineWidth=20;c.lineCap='round';let w=Math.sin(t*7+i)*.25;c.beginPath();c.moveTo(38,-4);c.lineTo(66+Math.sin(w)*20,-66);c.stroke();c.fillStyle='#f3c3a0';c.beginPath();c.arc(68+Math.sin(w)*24,-80,12,0,7);c.fill()}
 rr(-50,-20,100,120,[40,40,0,0],dr,L,4);c.fillStyle=hj;c.strokeStyle=L;c.lineWidth=4;c.beginPath();c.moveTo(-50,0);c.quadraticCurveTo(-62,-104,0,-108);c.quadraticCurveTo(62,-104,50,0);c.quadraticCurveTo(0,30,-50,0);c.fill();c.stroke();c.fillStyle='#f8cfae';c.beginPath();c.ellipse(0,-50,31,35,0,0,7);c.fill();c.stroke();
 c.fillStyle='#3b2430';[-12,12].forEach(x=>{c.beginPath();c.ellipse(x,-52,4,mod(t+i,3.1)<.12?1:6,0,0,7);c.fill()});c.fillStyle='rgba(255,120,120,.45)';[-20,20].forEach(x=>{c.beginPath();c.arc(x,-38,7,0,7);c.fill()});c.strokeStyle='#a3484f';c.lineWidth=3.5;c.lineCap='round';c.beginPath();c.arc(0,-44,11,.4,2.74);c.stroke()})}
function wagon(k,t,dist){const C=[['#ffc02e','#e08c00'],['#ff7f8e','#cf4a68'],['#35bfae','#168a80']][k],L='#3a2350',b=Math.sin(dist*.05+k+1)*1.6;sv(()=>{c.translate(0,b);
 if(k==0){ // books, pencils, globe
  let Y=-160;[['#0b57b8',210,46],['#ff7f8e',180,40],['#35bfae',196,38],['#ffc02e',150,36]].forEach(([q1,w,h],i)=>{let x=30+(i%2)*14;rr(x,Y-h,w,h,6,q1,L,5);c.fillStyle='#fff6e2';c.fillRect(x+w-40,Y-h+8,34,h-16);c.fillStyle='rgba(255,255,255,.75)';c.fillRect(x+16,Y-h+h/2-4,70,8);Y-=h});
  [['#ff7f8e',-.12],['#ffb800',.02],['#35bfae',.16]].forEach(([q1,r],i)=>sv(()=>{c.translate(262+i*16,-150);c.rotate(r);rr(-10,-150,20,150,2,q1,L,4);poly([[-10,-150],[10,-150],[0,-184]],'#ffe0b8',L,4);poly([[-4,-171],[4,-171],[0,-184]],L)}));
  sv(()=>{c.translate(118,Y-62);c.strokeStyle='#ffb800';c.lineWidth=8;c.beginPath();c.arc(0,0,62,-1,2.1);c.stroke();c.fillStyle='#ffb800';c.fillRect(-8,54,16,12);c.beginPath();c.arc(0,0,50,0,7);c.fillStyle=rg(-16,-18,80,[[0,'#a8e3ff'],[1,'#2f86d0']]);c.fill();c.strokeStyle=L;c.lineWidth=4;c.stroke();c.clip();c.fillStyle='#7ed08e';let r=mod(t*30,200);[-200,0,200].forEach(o=>{[[-20,-14,24,16],[24,10,18,26],[90,-16,24,14]].forEach(([a,d,x,y])=>{c.beginPath();c.ellipse(a+o+r-50,d,x,y,.4,0,7);c.fill()})})})}
 if(k==1){[[60,-430,'#ffb800'],[128,-500,'#1c66cc'],[196,-430,'#ff7f8e'],[262,-492,'#35bfae'],[312,-410,'#b07be0'],[160,-392,'#fff3df']].forEach(([x,y,q1],i)=>{let sw=Math.sin(t*2+i)*9+24*seg(Dt(t+.1)-Dt(t),0,90);c.strokeStyle='rgba(255,255,255,.8)';c.lineWidth=2.5;c.beginPath();c.moveTo(190,-150);c.quadraticCurveTo(190,-280,x+sw,y+52);c.stroke();c.fillStyle=q1;c.beginPath();c.ellipse(x+sw,y,42,52,.06,0,7);c.fill();c.fillStyle='rgba(255,255,255,.5)';c.beginPath();c.ellipse(x+sw-14,y-20,9,15,.4,0,7);c.fill();poly([[x+sw-7,y+60],[x+sw+7,y+60],[x+sw,y+50]],q1)});
  sv(()=>{c.translate(104,-160);kid(.92,'#fff','#1c66cc',t,1,1)});sv(()=>{c.translate(232,-160);kid(.92,'#ffe3ea','#ffb800',t,2,1)})}
 if(k==2){ // trophy, certificate, cap
  sv(()=>{c.translate(118,-160);const g=lg(-60,0,60,0,[[0,'#ffe48a'],[.5,'#ffc02e'],[1,'#c98200']]);c.strokeStyle='#e0a010';c.lineWidth=12;[-1,1].forEach(s=>{c.beginPath();c.arc(s*56,-150,28,0,7);c.stroke()});rr(-46,-26,92,26,5,'#3a2350');rr(-12,-76,24,56,4,g,L,4);c.beginPath();c.moveTo(-62,-196);c.lineTo(62,-196);c.quadraticCurveTo(58,-74,0,-70);c.quadraticCurveTo(-58,-74,-62,-196);c.fillStyle=g;c.fill();c.strokeStyle=L;c.lineWidth=5;c.stroke();star4(0,-138,30,1,'#fffbe6')});
  sv(()=>{c.translate(258,-160);c.rotate(.05);rr(-62,-150,124,150,6,'#fffaf0','#ffb800',8);c.fillStyle='#1c66cc';c.fillRect(-32,-126,64,9);c.fillStyle='#c7d3e8';[0,1,2].forEach(i=>c.fillRect(-42,-102+i*17,84,6));c.fillStyle='#ff7f8e';c.beginPath();c.arc(0,-30,15,0,7);c.fill();
   c.translate(0,-176);poly([[-78,0],[0,-32],[78,0],[0,32]],'#12357a',L,4);rr(-36,10,72,30,[0,0,14,14],'#0b2a66',L,4);poly([[-78,0],[0,-32],[78,0],[0,32]],'#1c4f9f',L,4);c.strokeStyle='#ffb800';c.lineWidth=5;c.beginPath();c.moveTo(0,0);c.quadraticCurveTo(50,6,60,46+Math.sin(t*5)*4);c.stroke();c.fillStyle='#ffb800';c.beginPath();c.arc(60,52,9,0,7);c.fill()});}
 rr(10,-176,350,100,10,lg(0,-176,0,-76,[[0,C[0]],[1,C[1]]]),L,6);for(let i=1;i<6;i++){c.fillStyle='rgba(60,20,60,.16)';c.fillRect(10+i*58,-172,4,92)}rr(0,-186,370,18,8,'#fff3d8',L,5);
 star4(186,-126,34,1,'#fff7dc');rr(14,-80,342,20,5,'#1b2547');rr(364,-84,44,12,4,'#1b2547')});wheel(82,33,dist,C[0]);wheel(290,33,dist,C[0])}
function station(x,yr,day,t){sv(()=>{c.translate(x,0);const L=day?'#b0763a':'#2e1d4d',A=day?'#fff4df':'#7d5590',B=day?'#ffe0b0':'#62427f',lit=day?'#8fd0ea':'#ffd98a';
 rr(-560,-26,1120,50,6,day?'#f2d6ac':'#6b4a80',L,5);
 rr(-430,-330,860,306,8,lg(0,-330,0,0,[[0,A],[1,B]]),L,6);for(let i=0;i<16;i++)rr(-424+i*54,-356,36,30,3,A,L,4);
 [-350,-240,190,300].forEach(o=>{rr(o-6,-250,88,150,[44,44,0,0],lit,L,6);c.strokeStyle=L;c.lineWidth=4;c.beginPath();c.moveTo(o+38,-250);c.lineTo(o+38,-100);c.moveTo(o,-180);c.lineTo(o+78,-180);c.stroke()});
 rr(-128,-520,256,496,[128,128,0,0],lg(0,-520,0,0,[[0,A],[1,B]]),L,6);c.fillStyle=day?'#ffb800':'#c56f86';c.beginPath();c.arc(0,-470,86,Math.PI,0);c.fill();c.strokeStyle=L;c.lineWidth=5;c.stroke();
 // clock: a minute to midnight → past it
 c.fillStyle='#fffdf3';c.beginPath();c.arc(0,-430,52,0,7);c.fill();c.lineWidth=7;c.strokeStyle='#ffb800';c.stroke();c.strokeStyle='#12357a';c.lineCap='round';let mi=day?.35+t*.02:-.42+t*.03;c.lineWidth=6;c.beginPath();c.moveTo(0,-430);c.lineTo(Math.sin(mi/12)*26,-430-Math.cos(mi/12)*26);c.moveTo(0,-430);c.lineTo(Math.sin(mi)*38,-430-Math.cos(mi)*38);c.stroke();
 // sign
 const SH=day?100:72,sy=day?-690:-585,sw=day?300:200;[-1,1].forEach(s=>{c.fillStyle=L;c.fillRect(s*(sw-40)-5,sy+40,10,day?240:210)});
 if(!day)glow(0,sy,330,'#ffcf7a',.55);rr(-sw,sy-SH,sw*2,SH*2,26,day?lg(0,sy-SH,0,sy+SH,[[0,'#1c66cc'],[1,'#0a3f94']]):'#2b1b52','#ffb800',9);num(yr,0,sy+(day?20:13),day?196:122,day?'#ffffff':'#ffd98a');
 for(let i=0;i<26;i++){let u=i/26*4,e=Math.floor(u),f=u-e,X=[lp(-1,1,f),1,lp(1,-1,f),-1][e]*(sw),Y=[-1,lp(-1,1,f),1,lp(1,-1,f)][e]*SH;c.fillStyle=(i+Math.floor(t*4))%2?'#fff6d0':'#ffb800';c.beginPath();c.arc(X,sy+Y,6,0,7);c.fill()}
 if(day)for(let s of[-1,1])for(let i=0;i<9;i++){let u=i/8,X=s*lp(130,540,u),Y=-420+Math.sin(u*Math.PI)*70+u*60;poly([[X-20,Y],[X+20,Y],[X,Y+44]],['#ffb800','#1c66cc','#ff7f8e','#35bfae'][i%4])}
 // lamps
 [-500,500].forEach(o=>{c.fillStyle=L;c.fillRect(o-5,-250,10,230);if(!day)glow(o,-270,150,'#ffd98a',.9);rr(o-22,-300,44,54,10,'#fff0b8',L,5)});
})}
function rock(t){ // cutaway mountain between E2 and E1 (near-layer coords, rail at 0)
 const s=St(t),x1=E1+s,x0=E2+s;if(x1<-900||x0>W+900)return null;const a=Math.max(x0,-900),b=Math.min(x1,W+900),top=-RY()/Zt(t)-60,bot=(H-RY())/Zt(t)+60;
 const edge=(x,sg)=>{for(let i=0;i<=22;i++){let y=sg>0?lp(top,bot,i/22):lp(bot,top,i/22);let d=y>-400&&y<40?0:(R(i+(sg>0?0:50))*70+Math.min(260,Math.max(0,(-400-y))*.35));c.lineTo(sg>0?x-d:x+d,y)}};
 sv(()=>{c.beginPath();edge(b,1);edge(a,-1);c.closePath();c.fillStyle=lg(0,top,0,bot,[[0,'#1c1f4d'],[.5,'#2a2459'],[1,'#120f33']]);c.fill();c.strokeStyle='#4c4386';c.lineWidth=16;c.stroke();c.clip();
  // strata
  for(let j=0;j<16;j++){let y=top+j*(bot-top)/15;c.strokeStyle=j%2?'rgba(120,105,200,.20)':'rgba(10,8,40,.35)';c.lineWidth=16+R(j)*22;c.beginPath();for(let x=a-20;x<=b+20;x+=30){let u=x-s;c.lineTo(x,y+Math.sin(u/190+j)*26+Math.sin(u/67+j*3)*9)}c.stroke()}
  // crystals
  for(let i=0;i<70;i++){let x=mod(R(i)*2600+s,2600)-700,y=lp(top,bot,R(i+40));if(y>-470&&y<60)continue;let z=10+R(i+7)*22,q1=['#ffd98a','#7fc4ff','#ff9fc0'][i%3];poly([[x,y-z],[x+z*.45,y],[x,y+z*.6],[x-z*.45,y]],q1+'cc');glow(x,y,z*3,q1,.4+.4*Math.sin(t*3+i))}
  // bore
  c.fillStyle=lg(0,-400,0,30,[[0,'#0b0a28'],[1,'#2b2352']]);c.fillRect(a-300,-400,b-a+600,420);c.strokeStyle='#5d5196';c.lineWidth=14;c.beginPath();c.moveTo(a-300,-400);c.lineTo(b+300,-400);c.stroke();
  c.strokeStyle='rgba(125,110,200,.25)';c.lineWidth=3;for(let r=0;r<7;r++){let y=-345+r*56;c.beginPath();c.moveTo(a-300,y);c.lineTo(b+300,y);c.stroke();for(let x=mod(s+(r%2)*50,100)-900;x<W+900;x+=100){c.beginPath();c.moveTo(x,y);c.lineTo(x,y+56);c.stroke()}}
  for(let x=mod(s,430)-900;x<W+900;x+=430){c.fillStyle='#ffb800';c.fillRect(x-4,-398,8,34);rr(x-16,-366,32,34,9,'#fff0b8','#a86d00',4);glow(x,-350,230,'#ffcf7a',.75)}
  c.fillStyle='#8f86c8';c.fillRect(-900,0,W+1800,8);c.fillStyle='#1a1540';for(let x=mod(s,46)-900;x<W+900;x+=46)c.fillRect(x,8,26,12);
 });return[a,b]}
function odo(t){let al=io(seg(t,12.9,13.6))*(1-io(seg(t,16.6,17)));if(al<=0)return;const k=G.k,cx=540,cy=G.tall?760:478,w=150*k,h=196*k,r=q(seg(t,15.1,16.0)),p=seg(t,15.9,16.6);
 sv(()=>{c.globalAlpha=al;glow(cx,cy,620*k*(1+.15*Math.sin(p*Math.PI)),'#ffcf7a',.45+.4*io(seg(t,15.5,16.3)));c.translate(cx,cy+(1-back(al))*40);let z=1+.07*Math.sin(p*Math.PI);c.scale(z,z);
  rr(-2.18*w,-h/2-26*k,4.36*w,h+52*k,34*k,'#0d1c55','#ffb800',7*k);
  '202'.split('').concat('x').forEach((d,i)=>{let x=(i-1.5)*w*1.04;rr(x-w*.47,-h/2,w*.94,h,18*k,lg(0,-h/2,0,h/2,[[0,'#081238'],[.5,'#1b3f94'],[1,'#081238']]),'#3f74d8',3);sv(()=>{c.beginPath();c.roundRect(x-w*.47,-h/2,w*.94,h,18*k);c.clip();c.shadowColor='#ffb800';c.shadowBlur=26*k;if(d!='x')num(d,x,18*k,178*k,'#ffe7a0');else{num('6',x,18*k-r*h,178*k,'#ffe7a0');num('7',x,18*k+(1-r)*h,178*k,'#ffffff')}})});
  for(let i=0;i<44;i++){let u=i/44*4,e=Math.floor(u),f=u-e,X=[lp(-1,1,f),1,lp(1,-1,f),-1][e]*2.18*w,Y=[-1,lp(-1,1,f),1,lp(1,-1,f)][e]*(h/2+26*k);c.fillStyle=(i+Math.floor(t*6))%3?'#ffb800':'#fffbe0';c.beginPath();c.arc(X,Y,6*k,0,7);c.fill()}})}
draw=t=>{TT=t;start();const day=t>14.5,ry=RY(),Z=Zt(t),k=G.k,s=St(t),F=Ft(t),dist=Dt(t),stop=1-io(seg(t,18.6,23))*1;
 bg(t,day);
 if(day&&t>17.6)sv(()=>{c.globalAlpha=io(seg(t,17.6,18.4));let y=G.txt-30;c.fillStyle=rg(540,y,520*k,[[0,'rgba(255,255,255,.72)'],[.5,'rgba(255,255,255,.35)'],[1,'rgba(255,255,255,0)']]);c.fillRect(0,0,W,H)});
 let span;
 sv(()=>{c.translate(540,ry);c.scale(Z,Z);c.translate(-540,0);
  viaduct(day,Z);const s1=300-F+0+s-230+230; // station 2026 sits behind the loco at t=0
  if(!day){let x=s+360;if(x<W+900)station(x,'2026',0,t)}
  if(t>17){let x=ST2+s;if(x>-900)station(x,'2027',1,t)}
  span=rock(t);
  // steam (behind train)
  const vis=[];for(let i=0;i<200;i++){let ti=i*.16-1.2,u=t-ti;if(u<0||u>3.4)continue;let mv=io(seg(ti,1.6,4))*(1-io(seg(ti,21,23.5)));if(ti<2&&R(i)<.4)mv=.35;if(ti>23&&i%3==0)mv=.4;if(mv<=0)continue;let x=134+St(t)+(Ft(ti)-St(ti)),rise=eo(u/3.4)*(200+R(i)*70),y=-336-rise,r=(22+u*46)*(.7+R(i+5)*.6);const tn=span&&x>span[0]&&x<span[1];if(tn)y=Math.max(y,-385+R(i)*30);
   sv(()=>{c.globalAlpha=mv*(1-u/3.4)*(tn?.28:.8);c.fillStyle=rg(x,y,r,day?[[0,'#ffffff'],[.6,'rgba(255,250,240,.75)'],[1,'rgba(255,240,225,0)']]:[[0,'#ffe9e0'],[.6,'rgba(245,190,190,.7)'],[1,'rgba(200,120,160,0)']]);c.beginPath();c.arc(x,y,r,0,7);c.fill()})}
  c.fillStyle='rgba(20,10,50,.25)';c.beginPath();c.ellipse(F+840,6,880,12,0,0,7);c.fill();
  sv(()=>{c.translate(F,0);loco(t,dist);for(let i=0;i<3;i++)sv(()=>{c.translate(520+i*400,0);wagon(i,t,dist)})});
  // tunnel shade & light
  if(span){sv(()=>{c.beginPath();c.rect(span[0],-398,span[1]-span[0],420);c.clip();c.fillStyle='rgba(12,10,50,.34)';c.fillRect(-900,-398,W+1800,420);sv(()=>{c.globalCompositeOperation='screen';poly([[F+62,-180],[F+62,-158],[F-760,20],[F-760,-370]],lg(F+60,0,F-760,0,[[0,'rgba(255,240,180,.85)'],[1,'rgba(255,220,130,0)']]))});for(let x=mod(s,430)-900;x<W+900;x+=430)glow(x,-330,300,'#ffcf7a',.35)});glow(F+62,-169,110,'#fff0b0',1)}
  else if(!day)glow(F+62,-169,130+8*Math.sin(t*9),'#fff0b0',.9);
 });
 // water shimmer
 let g=seg(t,15.6,17.3);if(g>0&&t<19){let a=Math.sin(Math.min(1,g)*Math.PI/2)*(1-io(seg(t,17.4,18.6)));sv(()=>{c.globalCompositeOperation='screen';c.globalAlpha=a;let X=lp(-300,560,io(seg(t,16.2,17.6)));c.fillStyle=rg(X,ry-160*k,lp(500,1500,g*g),[[0,'#fffbe8'],[.4,'rgba(255,220,140,.75)'],[1,'rgba(255,190,100,0)']]);c.fillRect(0,0,W,H)})}
 odo(t);
 if(t>18.2){ // party
  for(let i=0;i<5;i++)for(let n=0;n<2;n++){let t0=18.5+i*.8+n*4.4,u=t-t0;if(u<0||u>1.8)continue;let x=[150,935,230,860,120][i],y=(G.tall?[760,730,900,890,640]:[480,470,590,580,400])[i],q1=['#ffb800','#1c66cc','#ff5f7e','#19b5a2','#ffffff'][(i+n)%5];for(let j=0;j<22;j++){let a=j/22*6.283,r=eo(u/1.1)*(130+30*(j%2))*k*1.2;sv(()=>{c.globalAlpha=1-u/1.8;c.strokeStyle=q1;c.lineWidth=6*k;c.lineCap='round';c.beginPath();c.moveTo(x+Math.cos(a)*r*.72,y+Math.sin(a)*r*.72+u*u*26);c.lineTo(x+Math.cos(a)*r,y+Math.sin(a)*r+u*u*30);c.stroke()})}}
  for(let i=0;i<90;i++){let u=t-18.2-R(i)*3;if(u<=0)continue;let x=R(i+50)*W+Math.sin(u*2+i)*34,y=mod(-30+u*(150+R(i+8)*190),H+60)-30;sv(()=>{c.globalAlpha=.92;c.translate(x,y);c.rotate(u*3+i);c.scale(1,Math.cos(u*5+i));rr(-10,-6,20*(.7+R(i)*.6),12,2,['#ffb800','#1c66cc','#ff7f8e','#35bfae','#ffffff'][i%5])})}
 }
 text('قطارُ الأعوام',G.txt,G.ts*1.2,.4,5.0,t,0,1.3);text('محمَّلٌ بأجملِ الذكريات',G.txt,G.ts,5.5,11,t,0,1.4);text('قد يُظلِمُ الطريقُ قليلًا…',G.txt,G.ts*.95,11.9,13.9,t,0,1);text('والضوءُ في آخرِ النفق',G.txt,G.ts*.95,14.3,16.9,t,0,1.2);
 text('أهلًا 2027',G.txt,G.ts*1.35,17.9,21.8,t,1,1);text('كلُّ عامٍ وأحلامُكم أقرب',G.txt,G.ts*1.02,22.1,60,t,1,1.3);finish(t)};
