// «مُجيدات» — 16 s teaser: three hidden winners, then the title burst.
const HIT=6.1;let K;
setup=(f=>async()=>{await f();K=G.tall?{t:530,by:1500,s:1,ty:1080,ts:268,sub:1320,ss:70,so:1530,cr:800}:{t:338,by:1165,s:.8,ty:770,ts:222,sub:935,ss:60,so:1150,cr:545}})(setup);
const dk=(y,a,r=560)=>{c.fillStyle=rg(540,y,r,[[0,`rgba(6,8,36,${a})`],[1,'rgba(6,8,36,0)']]);c.fillRect(0,0,W,H)};
const beam=(x,y,w,al,k)=>sv(()=>{c.globalCompositeOperation='screen';c.globalAlpha=al;c.fillStyle=lg(0,-40,0,y,[[0,k],[1,'rgba(255,230,160,.06)']]);poly([[540+(x-540)*.35-26,-60],[540+(x-540)*.35+26,-60],[x+w,y],[x-w,y]],c.fillStyle)});
function laurel(x,y,s,u){[-1,1].forEach(q1=>sv(()=>{c.translate(x,y);c.scale(q1*s,s);const n=11;for(let i=0;i<n;i++){let v=eo(seg(u,i/n*.7,i/n*.7+.3));if(!v)continue;const a=Math.PI/2-.72-i*.19,r=465,px=Math.cos(a)*r,py=Math.sin(a)*r*.82;[-.55,.75].forEach((d,j)=>sv(()=>{c.translate(px,py);c.rotate(a-Math.PI/2+d-.2);c.scale(v,v);c.beginPath();c.moveTo(0,0);c.quadraticCurveTo(36,-24,84,0);c.quadraticCurveTo(36,24,0,0);c.fillStyle=lg(0,-14,84,14,[[0,'#b8730f'],[.5,j?'#ffe08a':'#f3bb45'],[1,'#fff3c4']]);c.fill()}))}}))}
draw=t=>{start();const f=io(seg(t,HIT-.2,HIT+1.2));c.fillStyle=lg(0,0,0,H,[[0,mk(['#05061c','#1c1452'],f)],[.5,mk(['#0d0c34','#4a1f70'],f)],[1,mk(['#0a0820','#0d5c7a'],f)]]);c.fillRect(0,0,W,H);
 sv(()=>{c.globalCompositeOperation='screen';for(let k=0;k<4;k++){c.globalAlpha=lp(.10,.34,f);c.strokeStyle=lg(0,0,W,0,[[0,'#1fb0c4'],[.5,'#8a5ae0'],[1,'#e0469a']]);c.lineWidth=70-k*12;c.beginPath();for(let x=-60;x<=W+60;x+=24)c.lineTo(x,H*(.32+.16*k)+Math.sin(x/210+t*(.5+k*.12)+k*1.6)*110);c.stroke()}});
 // dust: drifts, is sucked into the centre, then bursts
 const suck=Math.pow(seg(t,4.7,HIT),3),bu=t-HIT;for(let i=0;i<190;i++){let x=R(i)*W+Math.sin(t*.6+i)*40,y=mod(R(i+7)*H-t*(20+R(i+3)*50),H),cy=K.ty-40;if(bu<0){x=lp(x,540,suck);y=lp(y,cy,suck)}else{let a=R(i+2)*6.283,r=(200+R(i+5)*1000)*eo(bu/1.6);let bx=540+Math.cos(a)*r,by=cy+Math.sin(a)*r+bu*bu*6;let m=io(seg(bu,1,3));x=lp(bx,x,m);y=lp(by,y,m)}
  c.globalAlpha=(.35+.6*Math.abs(Math.sin(t*2+i)));if(i%9==0)star4(x,y,16+R(i)*16,1,'#ffe48e');else{c.fillStyle=i%3?'#ffd98a':'#fff';c.beginPath();c.arc(x,y,1.4+R(i+1)*3.4,0,7);c.fill()}}c.globalAlpha=1;
 if(t<HIT){const go=io(seg(t,5.2,HIT-.05)),P=[[250,250,1.5,ROSE,'3'],[830,310,2.5,SILV,'2'],[540,400,3.6,GOLD,'1']],s=K.s;dk(K.t+30,.45);
  // floor
  c.fillStyle=lg(0,K.by,0,H,[[0,'rgba(90,70,170,.55)'],[1,'rgba(10,8,40,.2)']]);c.fillRect(0,K.by,W,H);
  P.forEach(([x0,h0,a,p,n],i)=>{const x=540+(x0-540)*(G.tall?1:.92),h=h0*s,on=eo(seg(t,a,a+.5)),w=132*s,top=K.by-h,pt=[p==GOLD?'#ffe39a':p==SILV?'#dfe9f6':'#ffc9ba'][0];if(on)beam(x,K.by,170*s,.55*on*(1-go),pt);
   sv(()=>{c.globalAlpha=1-go*.9;c.fillStyle=lg(x-w,0,x+w,0,[[0,mix('#15123c','#5a3f9a',on)],[.5,mix('#1c184a','#8a68cc',on)],[1,mix('#0e0c2c','#3a2a78',on)]]);rr(x-w,top,2*w,h+4,12,c.fillStyle);c.fillStyle=mix('#25205a',p[1],on);rr(x-w-10,top-12,2*w+20,26,10,c.fillStyle);if(on){c.globalAlpha*=on;LNs(n,x,top+h*.5+10,110*s,p[1])}});
   const yy=top-(118*s)-Math.sin(t*2+i)*7,X=lp(x,540,go),Y=lp(yy,K.ty-40,go),r=96*s*lp(1,.5,go);if(on){glow(X,Y,250*s,p[1],.8*on);pearl(X,Y,r*back(on),p,'؟')}else{c.strokeStyle='rgba(190,180,255,.35)';c.lineWidth=3;c.setLineDash([10,12]);c.beginPath();c.arc(X,Y,r,0,7);c.stroke();c.setLineDash([])}if(on)for(let k=0;k<9;k++){let u=mod(t*.5+R(k+i*9),1),g=R(k+i)*6.28;star4(X+Math.cos(g)*(100+u*90)*s,Y+Math.sin(g)*(100+u*90)*s,18*s,Math.sin(u*Math.PI)*on*(1-go))}});
  text('من هنّ؟',K.t+20,G.tall?170:128,.35,5.4,t,0,.8);text('من ستعتلي منصّة التميّز؟',K.t+(G.tall?140:108),G.tall?74:62,2.1,5.4,t,0,1)}
 else{const u=t-HIT,cy=K.ty-40,s=K.s;glow(540,cy,900,'#ffd77a',.75*lp(1,.55,io(u/1.5)));sv(()=>{c.translate(540,cy);c.rotate(t*.12);c.globalCompositeOperation='screen';c.globalAlpha=.42*eo(u/.8);for(let i=0;i<18;i++){c.rotate(Math.PI/9);c.fillStyle=lg(0,0,1200,0,[[0,'#ffe6a0'],[1,'rgba(255,220,140,0)']]);c.beginPath();c.moveTo(0,0);c.lineTo(1200,-80);c.lineTo(1200,80);c.fill()}});
  dk(cy,.62,520);[0,.18].forEach(d=>{let v=eo((u-d)/1.1);if(v>0&&v<1){c.strokeStyle=`rgba(255,235,170,${1-v})`;c.lineWidth=22*(1-v)+2;c.beginPath();c.arc(540,cy,v*1000,0,7);c.stroke()}});
  laurel(540,cy-10*s,s*1.04,seg(u,.25,1.6));
  const z=lp(1.9,1,eo(u/.45))*(1+.012*Math.sin(t*2)+u*.004);sv(()=>{c.globalAlpha=eo(u/.25);c.translate(540,K.ty);c.scale(z,z);c.font=`700 ${K.ts}px AR`;c.direction='rtl';c.textAlign='center';c.textBaseline='alphabetic';c.lineJoin='round';const T='مجيدات';for(let d=11;d>0;d--){c.fillStyle=mix('#8a5210','#4a2408',d/11);c.fillText(T,d*.5,d)}c.shadowColor='rgba(255,210,110,.85)';c.shadowBlur=46;c.fillStyle=lg(0,-K.ts*.8,0,K.ts*.35,[[0,'#fffbe6'],[.42,'#ffdf83'],[.62,'#eda52c'],[1,'#ffe9a8']]);c.fillText(T,0,0)});
  crown(540,K.cr+(1-back(seg(u,.5,1.1)))*-240,1.05*s,seg(u,.5,.8));
  const sw=mod(u-1.2,3.2)/1;if(u>1.2&&sw<1){let x=lp(960,120,sw);star4(x,K.ty-K.ts*.36,70*Math.sin(sw*Math.PI),.9,'#fffbe0')}
  dk(K.t,.35,380);text('ترقّبوا…',K.t+(G.tall?20:0),G.tall?128:96,HIT+1.25,99,t,0,.7);text('أوائلَ مدرسة أم مالك',K.sub+(G.tall?70:52),K.ss*1.15,HIT+1.95,99,t,0,.9);text('الأنصارية للبنات',K.sub+(G.tall?160:130),K.ss*1.05,HIT+2.75,99,t,0,.9);
  const q1=back(seg(t,12.0,12.5));if(q1>0)sv(()=>{const Y=K.so+(G.tall?75:28);c.translate(540,Y);const k=q1*(1+.025*Math.sin(t*5));c.scale(k,k);glow(0,0,260,'#ff7fb8',.6);rr(-165,-50,330,100,50,lg(-165,0,165,0,[[0,'#1f9fbd'],[1,'#c0408f']]),'#ffe39a',5);T1('قريبًا',0,20,66,'#fff')});
  for(let k=0;k<55;k++){let v=u-R(k)*1.4;if(v<0)continue;sv(()=>{c.translate(R(k+50)*W+Math.sin(v*2+k)*34,-60+v*(260+R(k+8)*200));c.rotate(v*2+k);c.scale(1,.4+.6*Math.abs(Math.cos(v*3+k)));c.fillStyle=['#ffd45a','#fff','#ff9db2','#7fe0e8','#cdb9e4'][k%5];c.fillRect(-8,-12,16,24)})}
  if(u<.5){c.fillStyle=`rgba(255,250,225,${1-io(u/.5)})`;c.fillRect(0,0,W,H)}}
 finish(t)};
const LNs=(s,x,y,z,col)=>T1(s,x,y+z*.3,z,col,'center','AL');
