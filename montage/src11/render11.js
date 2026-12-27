const {chromium}=require('playwright');const fs=require('fs');
const list=JSON.parse(fs.readFileSync(process.argv[2]));
(async()=>{const b=await chromium.launch();const p=await b.newPage({viewport:{width:1920,height:1080}});
 await p.goto('file://'+process.cwd()+'/ov11.html');await p.evaluate(()=>document.fonts.ready);
 for(const it of list){const dir='ovf/'+it.id;
  if(fs.existsSync(dir+'/done')) continue; fs.mkdirSync(dir,{recursive:true});
  await p.evaluate(o=>setup(o),it.o);await p.evaluate(()=>document.fonts.ready);
  const n=Math.round(it.anim*30);
  for(let f=0;f<=n;f++){await p.evaluate(t=>frame(t),f/30);
   await p.screenshot({path:`${dir}/${String(f).padStart(4,'0')}.png`,omitBackground:true});}
  fs.writeFileSync(dir+'/done','');console.log(it.id,n);}
 await b.close();})();
