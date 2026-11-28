// Usage: node renderw.js <page.html> <Ti> <D> <origDur> <audio.wav> <out.mp4> [bgVideo] [cfgJSON] [--snap t1,t2]
const {chromium}=require('playwright');const {spawn}=require('child_process');const fs=require('fs');const path=require('path');
const [page,Ti,D,dur,audio,out,bg,cfg]=process.argv.slice(2);const snapArg=process.argv.indexOf('--snap');
const ti=+Ti,d=+D,od=+dur,total=od+d;
(async()=>{const b=await chromium.launch();const p=await b.newPage({viewport:{width:1080,height:1920}});
p.on('pageerror',e=>console.log('ERR',e.message));
await p.goto('file://'+path.resolve(page));await p.waitForFunction('window.READY');
await p.evaluate(c=>{window.HOSTCFG=JSON.parse(c||'{}');window.HOSTD=window.HOSTCFG.D||6},cfg||'{}');
const hf=(JSON.parse(cfg||'{}').file)||'host.js';await p.addScriptTag({path:path.join(__dirname,'schools.js')});await p.addScriptTag({path:path.join(__dirname,hf)});await p.evaluate(d=>window.HOSTD=d,d);await p.waitForTimeout(600);
const frame=async(t)=>{let tb,x=-1;if(t<ti)tb=t;else if(t<ti+d){tb=ti+(t-ti)*0.06;x=t-ti}else tb=t-d;await p.evaluate(([tb,x])=>{seek(tb);hostSeek(x)},[tb,x])};
const transparent=!!bg&&bg!=='-';
if(snapArg>0){for(const t of process.argv[snapArg+1].split(',').map(Number)){await frame(t);await p.screenshot({path:`${out}_${t}.png`,omitBackground:transparent})}await b.close();return}
const fps=30,n=Math.round(total*fps);
const args=transparent?['-y','-i',bg,'-f','image2pipe','-framerate',''+fps,'-c:v','png','-i','-','-i',audio,'-filter_complex','[0:v][1:v]overlay=format=auto,format=yuv420p[v]','-map','[v]','-map','2:a']
 :['-y','-f','image2pipe','-framerate',''+fps,'-i','-','-i',audio,'-map','0:v','-map','1:a','-pix_fmt','yuv420p'];
const ff=spawn('ffmpeg',[...args,'-c:v','libx264','-crf','20','-preset','medium','-c:a','aac','-b:a','192k','-t',''+total,'-movflags','+faststart',out],{stdio:['pipe','ignore','inherit']});
for(let i=0;i<n;i++){await frame(i/fps);const buf=await p.screenshot(transparent?{type:'png',omitBackground:true}:{type:'jpeg',quality:94});
 if(!ff.stdin.write(buf))await new Promise(r=>ff.stdin.once('drain',r));}
ff.stdin.end();await new Promise(r=>ff.on('close',r));await b.close();console.log('done',out)})();
