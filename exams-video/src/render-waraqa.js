const {chromium}=require('playwright'),fs=require('fs');const [,,h,mode,...a]=process.argv;
(async()=>{const b=await chromium.launch({args:['--allow-file-access-from-files']});const mk=async()=>{const p=await b.newPage();p.on('pageerror',e=>console.log('ERR',e.message));await p.goto('http://127.0.0.1:8123/index.html');await p.evaluate(h=>init(h),+h);return p};
const shot=async(p,t,f)=>{const d=await p.evaluate(t=>{draw(t);credit();return cv.toDataURL('image/jpeg',.95)},t);fs.writeFileSync(f,Buffer.from(d.split(',')[1],'base64'))};
if(mode=='stills'){const p=await mk();for(const t of a){await shot(p,+t,`stills/${h}_${String(t).padStart(5,'0')}.jpg`)}}
else{fs.mkdirSync('fr'+h,{recursive:true});const N=900,n=2;await Promise.all([...Array(n)].map(async(_,k)=>{const p=await mk();for(let i=k;i<N;i+=n)await shot(p,i/30,`fr${h}/${String(i).padStart(4,'0')}.jpg`)}))}
await b.close()})();
