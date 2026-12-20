const {chromium}=require('playwright');const fs=require('fs');
const L=JSON.parse(fs.readFileSync('tvlabels.json'));
(async()=>{const b=await chromium.launch();const p=await b.newPage({viewport:{width:1920,height:1080}});
 await p.goto('file://'+process.cwd()+'/tvf.html');await p.evaluate(()=>document.fonts.ready);
 for(const [id,t] of Object.entries(L)){await p.evaluate(t=>setup(t),t);await p.waitForTimeout(100);await p.screenshot({path:`ar/w/${id}.png`});console.log(id)}
 await b.close();})();
