// node renderm.js page.html spec.json out.mp4 audio.wav [--snap t1,t2]
const {chromium}=require('playwright');const {spawn}=require('child_process');const path=require('path');const fs=require('fs');
const [page,specf,out,audio]=process.argv.slice(2);const spec=JSON.parse(fs.readFileSync(specf));const snapArg=process.argv.indexOf('--snap');
const ins=spec.inserts;const total=spec.dur+ins.reduce((a,b)=>a+b.d,0);
function map(t){let shift=0;for(const s of ins){const st=s.ti+shift;if(t<st)return [t-shift,null,-1];if(t<st+s.d)return [s.ti+Math.min(t-st,4)*0.03,s.key,t-st];shift+=s.d}return [t-shift,null,-1]}
(async()=>{const b=await chromium.launch();const p=await b.newPage({viewport:{width:1080,height:1920}});p.on('pageerror',e=>console.log('ERR',e.message));
await p.goto('file://'+path.resolve(page));await p.waitForFunction('window.READY');
await p.evaluate(s=>{window.INSCUES=s.cues;window.INSD={};s.inserts.forEach(i=>window.INSD[i.key]=i.d)},spec);
for(const f of spec.scripts)await p.addScriptTag({path:path.resolve(f)});await p.waitForTimeout(500);
const frame=async t=>{const [tb,k,x]=map(t);await p.evaluate(([tb,k,x])=>{seek(tb);hostSeek(k,x)},[tb,k,x])};
if(snapArg>0){for(const t of process.argv[snapArg+1].split(',').map(Number)){await frame(t);await p.screenshot({path:`m_${t}.jpg`,type:'jpeg',quality:80})}await b.close();return}
const fps=30,n=Math.round(total*fps);
const ff=spawn('ffmpeg',['-y','-f','image2pipe','-framerate',''+fps,'-i','-','-i',audio,'-map','0:v','-map','1:a','-pix_fmt','yuv420p','-c:v','libx264','-crf','22','-preset','medium','-c:a','aac','-b:a','192k','-t',''+total,'-movflags','+faststart',out],{stdio:['pipe','ignore','inherit']});
for(let i=0;i<n;i++){await frame(i/fps);const buf=await p.screenshot({type:'jpeg',quality:92});if(!ff.stdin.write(buf))await new Promise(r=>ff.stdin.once('drain',r))}
ff.stdin.end();await new Promise(r=>ff.on('close',r));await b.close();console.log('done',total)})();
