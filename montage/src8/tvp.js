const {chromium}=require('playwright');
(async()=>{const b=await chromium.launch();const p=await b.newPage({viewport:{width:1920,height:1080}});
 await p.goto('file://'+process.cwd()+'/tvf.html');await p.evaluate(()=>document.fonts.ready);
 await p.evaluate(()=>{document.getElementById('ft').remove()});await p.evaluate(t=>setup(t),'بوابةُ منتجاتِ أمِّ مالك الرقميّة — من إبداع الطالبات');await p.waitForTimeout(150);await p.screenshot({path:'ar/w/tfp.png'});await b.close();})();
