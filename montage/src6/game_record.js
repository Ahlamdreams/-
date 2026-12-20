const {chromium}=require('playwright');
const good=['خطة','أوازن','الغذاء','أطفئ','أغلق','أعيد','أدخر','ادخار','بقدر','حاجتي','أقارن','قائمة','أحافظ','أصلح','أشارك','إعادة','أستخدم','أحتفظ','توفير','للمستقبل','مفتوح','الماء','التخطيط','المحافظة'],bad=['إسراف'];
(async()=>{const b=await chromium.launch();
const ctx=await b.newContext({viewport:{width:1600,height:900},recordVideo:{dir:'vid',size:{width:1600,height:900}}});
const p=await ctx.newPage();
await p.goto('https://learnyfy-sd.web.app/?play=game_mxcwk43agfly1q',{waitUntil:'load',timeout:60000});
await p.waitForTimeout(7000);
try{await p.getByText('حسناً، فهمت').click({timeout:5000});}catch(e){}
await p.waitForTimeout(1500);
for(let i=0;i<7;i++){
  const cands=await p.locator('button, [role=button], div').filter({hasText:/^[^\n]{6,80}$/}).all();
  // gather option-like elements near bottom
  const opts=await p.evaluate(()=>{const r=[];document.querySelectorAll('*').forEach(e=>{if(e.children.length==0&&/^[أبجد]$/.test((e.innerText||'').trim())){let c=e;for(let k=0;k<4;k++){c=c.parentElement;const bb=c.getBoundingClientRect();if(bb.width>200){r.push({t:c.innerText.trim(),x:bb.x+bb.width/2,y:bb.y+bb.height/2});break;}}}});return r;});
  const q=await p.evaluate(()=>document.body.innerText.match(/[^\n]*؟[^\n]*/g));
  console.log(i,q&&q.slice(-1),opts.map(o=>o.t.replace(/\n/g,' ')));
  if(!opts.length){await p.waitForTimeout(2000);continue;}
  let best=opts[0],bs=-1;for(const o of opts){const s=good.filter(k=>o.t.includes(k)).length;if(s>bs){bs=s;best=o;}}
  await p.waitForTimeout(2200);
  await p.mouse.move(best.x,best.y,{steps:15});await p.waitForTimeout(400);
  await p.mouse.click(best.x,best.y);
  await p.waitForTimeout(3000);
  await p.screenshot({path:`r${i}.png`});
}
await p.waitForTimeout(3000);await p.screenshot({path:'rend.png'});
await ctx.close();await b.close();})();
