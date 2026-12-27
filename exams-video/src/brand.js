// Identity layer for «أحلام الحمدانية للتدريب الذكي» — static overlay, swappable without re-rendering the film.
let G;
text=eval('('+text.toString().replaceAll('px RQ`','px RQ, TL`')+')'); // Latin digits fall back to Tajawal, not a system serif
init=(f=>async h=>{await f(h);LOGO=new Image();LOGO.src='logo-ahlam.png';await LOGO.decode();const tall=h>1600;
 G=tall?{bdg:[540,212,.60],txt:550,ts:112,k:1,tall}:{bdg:[540,124,.375],txt:340,ts:84,k:.78,tall}; if(window.setup)await setup()})(init);
function badge(){const [x,y,s]=G.bdg;c.translate(x,y);c.scale(s,s);
 c.fillStyle=rg(0,0,420,[[0,'rgba(255,255,255,.75)'],[.62,'rgba(255,240,200,.4)'],[1,'rgba(255,240,200,0)']]);c.fillRect(-420,-420,840,840);
 c.shadowColor='rgba(5,15,50,.35)';c.shadowBlur=22;c.shadowOffsetY=6;c.fillStyle='#fff';c.beginPath();c.arc(0,0,286,0,7);c.fill();c.shadowColor='transparent';
 c.lineWidth=9;c.strokeStyle='#ffb800';c.beginPath();c.arc(0,0,286,0,7);c.stroke();c.lineWidth=3;c.strokeStyle='#0a4fb0';c.beginPath();c.arc(0,0,273,0,7);c.stroke();
 const h=432,w=h*LOGO.width/LOGO.height;c.globalCompositeOperation='multiply';c.imageSmoothingQuality='high';c.drawImage(LOGO,-w/2,-h/2-4,w,h)}
function bar(){const y=G.tall?1765:1302,h=66,A='أحلام الحمدانية للتدريب الذكي',B='@ahlamtrainer',bl='#0a4fb0';c.font='700 32px TL, TJ';c.textBaseline='middle';
 c.direction='rtl';const wa=c.measureText(A).width;c.direction='ltr';const wb=c.measureText(B).width,ic=126,gap=34,w=wa+wb+ic+gap*2+80,x=(W-w)/2;
 c.shadowColor='rgba(5,12,45,.35)';c.shadowBlur=18;c.shadowOffsetY=4;rr(x,y-h/2,w,h,h/2,'rgba(255,255,255,.96)');c.shadowColor='transparent';rr(x,y-h/2,w,h,h/2,null,'#ffb800',3);
 c.fillStyle='#12305f';c.direction='rtl';c.textAlign='right';c.fillText(A,x+w-40,y+3);
 c.fillStyle='#ffb800';c.fillRect(x+40+ic+wb+gap-1,y-18,3,36);c.direction='ltr';c.textAlign='left';c.fillStyle=bl;c.fillText(B,x+40+ic,y+2);
 c.strokeStyle=bl;c.lineWidth=3;c.lineCap=c.lineJoin='round';let i=x+40;c.beginPath();c.roundRect(i,y-14,28,28,8);c.stroke();c.beginPath();c.arc(i+14,y,6.5,0,7);c.stroke();c.beginPath();c.arc(i+21.5,y-7.5,1.9,0,7);c.fill();
 i+=40;c.lineWidth=2.6;c.beginPath();c.moveTo(i+1,y-12);c.lineTo(i+7,y-12);c.lineTo(i+25,y+12);c.lineTo(i+19,y+12);c.closePath();c.stroke();c.beginPath();c.moveTo(i+24,y-12);c.lineTo(i+14.5,y-1.8);c.moveTo(i+11,y+2);c.lineTo(i+2,y+12);c.stroke();
 i+=38;c.lineWidth=5;c.beginPath();c.arc(i+9,y+6,7,0,6.3);c.stroke();c.beginPath();c.moveTo(i+16,y+6);c.lineTo(i+16,y-14);c.quadraticCurveTo(i+17,y-6,i+26,y-5);c.stroke()}
function plate(on){c.setTransform(1,0,0,1,0,0);c.globalAlpha=1;c.globalCompositeOperation='source-over';c.clearRect(0,0,W,H);if(on){sv(badge);sv(bar)}return cv.toDataURL('image/png')}
const start=()=>{c.setTransform(1,0,0,1,0,0);c.globalAlpha=1;c.globalCompositeOperation='source-over'};
const finish=t=>{sv(()=>{c.globalCompositeOperation='soft-light';c.globalAlpha=.2;c.drawImage(grain[Math.floor(t*8)%4],0,0,H,H)});c.fillStyle=rg(W/2,H*.5,H*.7,[[.55,'rgba(10,10,45,0)'],[1,'rgba(10,10,45,.28)']]);c.fillRect(0,0,W,H)};
const glow=(x,y,r,col,a=1)=>sv(()=>{c.globalCompositeOperation='screen';c.globalAlpha*=a;c.fillStyle=rg(x,y,r,[[0,col+'e0'],[.35,col+'55'],[1,col+'00']]);c.fillRect(x-r,y-r,2*r,2*r)});
const moon=(x,y,r)=>sv(()=>{c.translate(x,y);c.rotate(-.5);const a=.85,d=.5,R2=Math.hypot(Math.cos(a)-d,Math.sin(a)),b=Math.atan2(Math.sin(a),Math.cos(a)-d);c.fillStyle='#fff4d2';c.beginPath();c.arc(0,0,r,a,-a);c.arc(d*r,0,R2*r,-b,b,true);c.closePath();c.fill()});
const num=(s,x,y,z,col)=>{c.font=`700 ${z}px TL`;c.direction='ltr';c.textAlign='center';c.textBaseline='middle';c.fillStyle=col;c.fillText(s,x,y)};
