// node rov.js page bg.mp4 audio.wav out.mp4 [--snap t1,t2]
const {chromium}=require('playwright');const {spawn,execFileSync}=require('child_process');const path=require('path');
const [page,bg,audio,out]=process.argv.slice(2);const si=process.argv.indexOf('--snap');
(async()=>{const b=await chromium.launch();const p=await b.newPage({viewport:{width:1080,height:1920}});p.on('pageerror',e=>console.log('ERR',e.message));
await p.goto('file://'+path.resolve(page));await p.waitForFunction('window.READY');const D=await p.evaluate('window.DURATION');
if(si>0){for(const t of process.argv[si+1].split(',').map(Number)){await p.evaluate(t=>seek(t),t);await p.screenshot({path:`ov_${t}.png`,omitBackground:true});
 execFileSync('ffmpeg',['-v','error','-y','-ss',''+t,'-i',bg,'-i',`ov_${t}.png`,'-filter_complex','[0:v][1:v]overlay','-frames:v','1',`sn_${t}.jpg`])}await b.close();return}
const fps=30,n=Math.round(D*fps);
const ff=spawn('ffmpeg',['-y','-i',bg,'-f','image2pipe','-framerate',''+fps,'-c:v','png','-i','-','-i',audio,'-filter_complex','[0:v][1:v]overlay=format=auto,format=yuv420p[v]','-map','[v]','-map','2:a','-c:v','libx264','-crf','21','-preset','medium','-c:a','aac','-b:a','192k','-t',''+D,'-movflags','+faststart',out],{stdio:['pipe','ignore','inherit']});
for(let i=0;i<n;i++){await p.evaluate(t=>seek(t),i/fps);const buf=await p.screenshot({type:'png',omitBackground:true});if(!ff.stdin.write(buf))await new Promise(r=>ff.stdin.once('drain',r))}
ff.stdin.end();await new Promise(r=>ff.on('close',r));await b.close();console.log('done',out)})();
