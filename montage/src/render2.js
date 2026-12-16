const {chromium}=require('playwright');const fs=require('fs');
const spec=JSON.parse(fs.readFileSync('spec2.json'));
(async()=>{const b=await chromium.launch();const p=await b.newPage({viewport:{width:1920,height:1080}});
 await p.goto('file://'+process.cwd()+'/ov.html');fs.mkdirSync('ov',{recursive:true});
 for(const s of spec.segments){if(s.skip||!s.ov)continue;
  for(let i=0;i<s.ov.length;i++){await p.evaluate(o=>show(o),s.ov[i]);await p.evaluate(()=>document.fonts.ready);
   await p.screenshot({path:`ov/${s.id}_${i}.png`,omitBackground:true});}}
 await b.close();})();
