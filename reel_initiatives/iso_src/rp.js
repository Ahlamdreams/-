const {chromium}=require('playwright');const {spawn}=require('child_process');const path=require('path');
const [page,audio,out]=process.argv.slice(2);const si=process.argv.indexOf('--snap');
(async()=>{const b=await chromium.launch();const p=await b.newPage({viewport:{width:1080,height:1920}});p.on('pageerror',e=>console.log('ERR',e.message));
await p.goto('file://'+path.resolve(page));await p.waitForFunction('window.READY');const D=await p.evaluate('window.DURATION');console.log('dur',D,JSON.stringify(await p.evaluate('window.TL')));
if(si>0){for(const t of process.argv[si+1].split(',').map(Number)){await p.evaluate(t=>seek(t),t);await p.screenshot({path:`sn_${t}.jpg`,type:'jpeg',quality:80})}await b.close();return}
const fps=30,n=Math.round(D*fps);
const ff=spawn('ffmpeg',['-y','-f','image2pipe','-framerate',''+fps,'-i','-','-i',audio,'-map','0:v','-map','1:a','-pix_fmt','yuv420p','-c:v','libx264','-crf','20','-preset','medium','-c:a','aac','-b:a','192k','-t',''+D,'-movflags','+faststart',out],{stdio:['pipe','ignore','inherit']});
for(let i=0;i<n;i++){await p.evaluate(t=>seek(t),i/fps);const buf=await p.screenshot({type:'jpeg',quality:93});if(!ff.stdin.write(buf))await new Promise(r=>ff.stdin.once('drain',r))}
ff.stdin.end();await new Promise(r=>ff.on('close',r));await b.close();console.log('done',out)})();
