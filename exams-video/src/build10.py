import re,json
n=open('film/thm9.js').read()
def cut(a,b):
    i=n.index(a);return n[i:n.index(b,i)]
def rp(s,a,b,k=1):
    assert s.count(a)==k,(s.count(a),a[:70]);return s.replace(a,b)
band=cut("function band(","const lab=")
band=rp(band,"[[0,'#9c2f72'],[.5,'#5f1540'],[1,'#6a35a0']]","TH.nm")
band=band.replace("k==.40?ZU*.86:ZU","k==.40?ZU*.86:ZU")
num=cut("function pts139(","function num139(").split("const AQUA")[0]+cut("function num139(","// ---- the ranks")
num=rp(num,"rgba(38,18,92","rgba(0,26,18",3)
num=num.replace("${.80*veil}","${.88*veil}").replace("${.62*veil}","${.74*veil}")
num=rp(num,"pearl(x,y,r,[GOLD,AQUA,PEAR,RUBY,GOLD,VIO,BLUE][i%7])","gemS(x,y,r*1.06,[TOPZ,EMER,RUBY,DIAM,SAPH,AMET][i%6])")
num=rp(num,"lg(0,-130,0,20,[[0,'#b83a86'],[1,'#5a1236']])","lg(0,-130,0,20,TH.tt)")
num=rp(num,"'#6a35a0'","'#0f6e4e'")
hero=cut("function hero(k,t,u){","const q3=q;").replace("q3(","io(")
i=hero.index(" if(!back2)shell(");j=hero.index("if(f<=0)return;",i)
hero=hero[:i]+" if(f>0&&v<1.6&&!back2)sv(()=>{c.globalAlpha=Math.sin(Math.PI*cl(v/1.6))*.9;c.globalCompositeOperation='screen';c.drawImage(beamC(),330,250)});"+hero[j:]
hero=rp(hero,"lp(1500,735,back(f))","lp(1340,735,back(f))");hero=rp(hero,"k?262:276","k?238:252")
hero=hero.replace("172","158").replace("128","104").replace("jewel(","token(").replace("Y+262","Y+250").replace("y+262","y+250")
hero=rp(hero,"P==SILV?'rgba(225,240,255,.9)':P==ROSE?'rgba(255,214,200,.9)':'rgba(255,226,140,.95)'","P[1]")
i=hero.index("lab(x,y,Rr,a,");j=hero.index("orb(true)",i)
hero=hero[:i]+"sv(()=>{c.globalAlpha=a;c.translate(x,y);c.scale(Math.max(.06,Math.abs(s2))*Rr/252,Rr/252);if(four&&m>.5)ink(HN[k],0,48,156);else{ink('المركز',0,-62,72);ink(HN[k],0,88,116)}});"+hero[j:]
dr=cut("function drops(t,u){","const E0=")
dr=rp(dr,"P=RP[k%5],Rr=N>8?52:57","P=RG[k%5],Rr=N>8?47:51")
dr=dr.replace("jewel(","token(");i=dr.index("lab(X,y,Rr,");j=dr.index("const w=(z-1)",i)
dr=dr[:i]+"{const la=io((z-.6)/.4);if(la>0)sv(()=>{c.globalAlpha=la;c.font=`700 ${k>9?52:60}px AL`;c.direction='ltr';c.textAlign='center';c.textBaseline='middle';c.lineJoin='round';c.strokeStyle='rgba(30,10,0,.85)';c.lineWidth=8;c.strokeText(k,X,y+4);c.fillStyle='#fff8e2';c.fillText(k,X,y+4)})}\n  "+dr[j:]
al=lambda s:re.sub(r"\b(RK|HP|HN)\b",r"\g<1>9",s)
js=r"""// grade six: the emerald treasury, 144 gems. Loaded after base6.js and nw.js
let ZU=66,PT139;const RK9=L5.slice(0,7).map((q,i,A)=>[+q[0]-1,i>0&&A[i-1][0]==q[0]]),HP9=RK9.map(q=>[TOPZ,SAPH,RUBY][q[0]]),HN9=RK9.map(q=>['الأول','الثاني','الثالث'][q[0]]),U1=14;
const GSM={},gemS=(x,y,r,P)=>{const s=GSM[P[2]]=GSM[P[2]]||cvs(120,120,()=>{c.shadowColor='rgba(0,10,6,.6)';c.shadowBlur=8;c.drawImage(cvs(240,240,()=>c.drawImage(gemC(P),0,0,240,240)),6,6,108,108);c.shadowColor='transparent';c.strokeStyle='#f3cf78';c.lineWidth=5;c.beginPath();c.arc(60,60,51,0,7);c.stroke()});c.drawImage(s,x-r,y-r,2*r,2*r)};
setup=(f=>async()=>{const T=new FontFace('TL','url(TLURL)',{weight:900});await T.load();document.fonts.add(T);await f();PT139=pts139();c.font='700 100px AR, AL';ZU=Math.min(66,...L5.slice(7).map(q=>728/c.measureText(q[1]).width*100))})(setup);
"""+band+al(num)+al(hero)+"let IDX;"+dr+r"""
function opening2(t){const u=t-U1;gallery(t);fall(t,14);
 if(t<U1+.4)caption(['وانفتح الكنز…','عن أغلى الجواهر'],9.75,13.7,t,K.cap,1.3);
 const u2=u-7.1;if(u2>0){const op=eo(u2/1.2);glow(540,900,760,'#fff0b8',.75*(1-eo((u2-.5)/2)));
  GR.slice().sort((a,b)=>a[3]-b[3]).forEach(([n,dx,s,y,d])=>{const e=eo((u2-.35-d)/1.1);if(e<=0)return;const I=SP[n],h=(n=='g0'||n=='g2'?860:800)*lp(.72,1,e)*s,w=h*I.width/I.height;sv(()=>{c.globalAlpha=cl(e*2.2);c.translate(540+dx*e,lp(1340,y+18,e));c.rotate(Math.sin(t*1.5+dx)*.008);c.shadowColor='rgba(60,20,20,.4)';c.shadowBlur=26;c.drawImage(I,-w/2,-h,w,h)})});
  sv(()=>{const s=lp(.9,1,op);c.globalAlpha=eo(u2/.5);c.translate(540,1450);c.scale(s,s);c.shadowColor='rgba(60,20,20,.45)';c.shadowBlur=30;c.drawImage(SP.girl,-300,-915,600,915)});
  for(let j=0;j<8;j++){const P=[RUBY,SAPH,EMER,TOPZ,AMET,DIAM,RUBY,EMER][j],pos=q=>{const a=q*1.2+j*.785,m=eo((u2-1.0)/1);return[540+Math.cos(a)*480*m,900+Math.sin(a)*150*m-60*Math.sin(j*2),(22+j%3*6)*m]},s=Math.sin(t*1.2+j*.785);if(u2>1.1&&s>-.1)comet(pos,t,P,cl((s+.1)*4))}}
 conf(t,u-3.6);num139(t,u);white(1-(t-T1)/.6)}
const EE9=SH.gs.at(-1)[1],CK9=[[0,540,1400,1.04],...SH.hs.map((h,k)=>[h[3],k%2?460:620,1400-k*45,1.14+.05*(k%2)]),...SH.gs.flatMap(([a,b],g)=>{const f=g/(SH.gs.length-1);return[[a+1,[460,640,380,700][g%4],lp(980,600,f),1.34],[b,[560,520,470,600][g%4],lp(940,540,f),1.44]]}),[EE9+1.2,540,420,1.6]].filter((k,i,A)=>!i||k[0]>A[i-1][0]);
function names9(t){const u=t-TS;let j=cl(CK9.findLastIndex(k=>u>=k[0]),0,CK9.length-2);const a=CK9[j],b=CK9[j+1],e=io(seg(u,a[0],b[0]));bv('f1',t,lp(a[1],b[1],e),lp(a[2],b[2],e),lp(a[3],b[3],e)+Math.sin(t*.5)*.012,.45);
 rays(540,120,t*.6,.12,'rgba(255,236,190,.8)');dust(t,64,.8);[1,0,5,4,3,2,6].forEach(k=>hero(k,t,u));drops(t,u);white(Math.pow(seg(t,TE-.45,TE),2))}
function fin9(t){const u=t-TE,e=eo(u/5);bv('f2',t,540,560,lp(1.35,1.04,e),.12);const wx=540,wy=560+(345-560)*CAM.z;sv(()=>{c.globalCompositeOperation='screen';c.translate(wx,wy);for(let i=0;i<16;i++){const P=[RUBY,SAPH,EMER,AMET][i%4];c.save();c.rotate(i*Math.PI/8+t*.14);c.globalAlpha=.24;c.fillStyle=lg(220,0,1500,0,[[0,P[1]],[1,P[1]+'00']]);c.beginPath();c.moveTo(200,-10);c.lineTo(1500,-140);c.lineTo(1500,140);c.lineTo(200,10);c.fill();c.restore()}});glow(wx,wy,520,'#fff3cc',.45);
 for(let i=0;i<13;i++){const P=[TOPZ,SAPH,RUBY,EMER,AMET][i%5],m=back((u-.4-Math.abs(i-6)*.09)/.8),a=Math.PI+(i+.5)/13*Math.PI,x=540+Math.cos(a)*430,y=1240+Math.sin(a)*300+Math.sin(t*1.6+i)*6,r=(i==6?66:42)-(i%2&&i!=6?8:0);if(m>0){const X=lp(540+(i-6)*200,x,cl(m)),Y=lp(2100,y,m);glow(X,Y,r*2.6,P[1],.8);token(X,Y,r,P)}}
 dust(t,50,.8);fall(t,16);conf(t,u-1.2);const k=back((u-.8)/.6);if(k>0)sv(()=>{c.translate(540,1590);c.scale(k,k);glow(0,0,640,'#ffe2a0',.5);panel(930,300);ribbon('فرائد أم مالك… تميّزٌ لا يتكرر',-150,56);[-1,1].forEach(q=>gstar(q*465,-146,48,Math.sin(t*1.5+q)*.12));const v=eo((u-1.3)/.7),q=1+.02*Math.sin(t*3);c.scale(q,q);c.translate(-540,0);tx('نفخر بكنّ',88,150,lg(0,-60,0,100,TH.tt),v)});burst(540,1590,(u-.85)/1,50,820,SPK);burst(540,900,(u-4.3)/1.4,90,1100,SPK);white(1-u/.7)}
grads=opening2;names=names9;fin6=fin9;
"""
m=re.search(r"FontFace\('TL','url\(([^)]*)\)'|\['TL','([^']+)'",n);print('TL',m and m.groups())
js=js.replace("TLURL",(m.group(1) or m.group(2)) if m else 'tjl.woff2')
open('film/far10.js','w').write(js)
S=json.load(open('aud/sched9.json'));S['T1']=9.6;S['sw']=99;S['hit']=4.3;S['vb']=S['TE']+4.3
t=open('film/sched9.js').read();open('film/sched10.js','w').write('const SH='+json.dumps(S)+t[t.index(';const L5='):])
h=open('film/far.html').read().replace('sch_far.js','sched10.js').replace("في الصدارة'","'").replace('<script src=nw.js></script>','<script src=nw.js></script><script src=far10.js></script>')
open('film/far10.html','w').write(h)
