const {chromium}=require('playwright'),fs=require('fs');(async()=>{const b=await chromium.launch();const p=await b.newPage();p.on('pageerror',e=>console.log(e.message));await p.goto('http://127.0.0.1:8123/far.html');await p.evaluate(()=>init(1920));
const r=await p.evaluate(()=>{const o={};const u=c=>c.toDataURL?c.toDataURL():(()=>{const q=document.createElement('canvas');q.width=c.width;q.height=c.height;q.getContext('2d').drawImage(c,0,0);return q.toDataURL()})();
o.keys=Object.keys(SP);for(const k of['g0','g1','g2'])o[k]=u(SP[k]);o.set=u(setC());for(const [n,P] of Object.entries({RUBY,EMER,AMET,SAPH}))o['gem'+n]=u(gemC(P));return o});
console.log(r.keys);for(const k in r)if(k!='keys')fs.writeFileSync(__dirname+'/'+k+'.png',Buffer.from(r[k].split(',')[1],'base64'));await b.close()})()
