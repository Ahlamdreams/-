// node render.js <1920|1350> stills <t...> | all | plates
const {chromium}=require('playwright'),fs=require('fs');const [,,h,mode,...a]=process.argv;
(async()=>{const b=await chromium.launch();const mk=async()=>{const p=await b.newPage();p.on('pageerror',e=>console.log('ERR',e.message));await p.goto('http://127.0.0.1:8123/bag.html');await p.evaluate(h=>init(h),+h);return p};
const sv=(d,f)=>fs.writeFileSync(f,Buffer.from(d.split(',')[1],'base64'));const shot=async(p,t,f)=>sv(await p.evaluate(t=>{draw(t);return cv.toDataURL('image/jpeg',.95)},t),f);
if(mode=='plates'){const p=await mk();sv(await p.evaluate(()=>plate(true)),`p${h}_school.png`);sv(await p.evaluate(()=>plate(false)),`p${h}_blank.png`)}
else if(mode=='stills'){const p=await mk();for(const t of a)await shot(p,+t,`stills/${h}_${(+t).toFixed(1).padStart(5,'0')}.jpg`)}
else{fs.mkdirSync('fr'+h,{recursive:true});const N=840,n=2;await Promise.all([...Array(n)].map(async(_,k)=>{const p=await mk();for(let i=k;i<N;i+=n)await shot(p,i/30,`fr${h}/${String(i).padStart(4,'0')}.jpg`)}))}
await b.close()})();
