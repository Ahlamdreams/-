const {chromium}=require('playwright');const fs=require('fs');
const L=JSON.parse(fs.readFileSync('ovlist8.json')).filter(x=>['fx','flow','title'].includes(x.o.k));
(async()=>{const b=await chromium.launch();const p=await b.newPage({viewport:{width:1920,height:1080}});
 await p.goto('file://'+process.cwd()+'/ov6.html');await p.evaluate(()=>document.fonts.ready);
 let i=0;for(const it of L){await p.evaluate(o=>setup(o),it.o);await p.evaluate(()=>document.fonts.ready);await p.waitForTimeout(150);
  await p.evaluate(t=>frame(t),it.anim);await p.evaluate(()=>document.body.style.background='#4a5a50');
  await p.screenshot({path:`pt/o${i++}.png`});}
 await b.close();console.log(i)})();
