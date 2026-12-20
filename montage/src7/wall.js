const {chromium}=require('playwright');const fs=require('fs');
const W=JSON.parse(fs.readFileSync('walls.json'));
(async()=>{const b=await chromium.launch();const p=await b.newPage({viewport:{width:1920,height:1080}});
 await p.goto('file://'+process.cwd()+'/wall.html');await p.evaluate(()=>document.fonts.ready);
 for(const [id,o] of Object.entries(W)){await p.evaluate(o=>setup(o),o);await p.evaluate(()=>document.fonts.ready);await p.waitForTimeout(200);
  await p.screenshot({path:`ar/w/${id}.png`});console.log(id);}
 await b.close();})();
