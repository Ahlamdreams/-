/* Room adapter for Google Apps Script: same interface the game uses (presence / onPeers / onConnection), synced by polling sync(). */
window.HC_ROOM=function(){if(!(window.google&&google.script&&google.script.run))return Promise.resolve(null);
 return new Promise(res=>{const go=game=>{
  const me='p'+Math.random().toString(36).slice(2,12);let pres={},dirty=true,busy=false,ok=false,fails=0,peers=[],known={};const pf=[],cf=[];
  const mk=(id,p,s)=>Object.freeze({peer:id,by:null,isMe:id===me,sameTab:id===me,kind:'viewer',guest:false,presence:Object.freeze(p),updatedAt:Date.now(),_s:s});
  const setOK=v=>{if(v===ok)return;ok=v;cf.forEach(f=>{try{f(v)}catch(e){}})};
  function apply(raw){let m={};try{m=JSON.parse(raw)||{}}catch(e){}const ms=JSON.stringify(pres);m[me]=ms;
   const joined=[],updated=[],left=[],next={};
   for(const id in m){const s=String(m[id]);let o=known[id];if(!o||o._s!==s){let p={};try{p=JSON.parse(s)||{}}catch(e){}o=mk(id,p,s);(known[id]?updated:joined).push(o)}next[id]=o}
   for(const id in known)if(!next[id])left.push(known[id]);known=next;
   if(joined.length||updated.length||left.length||!peers.length){peers=Object.freeze(Object.values(next));const ch={peers,joined,updated,left};pf.forEach(f=>{try{f(ch)}catch(e){}})}}
  function tick(){if(busy)return;busy=true;const send=dirty?JSON.stringify(pres):null;dirty=false;
   google.script.run.withSuccessHandler(r=>{busy=false;fails=0;setOK(true);apply(r);if(dirty)setTimeout(tick,0)}).withFailureHandler(()=>{busy=false;if(send!==null)dirty=true;if(++fails>=3)setOK(false)}).sync(game,me,send)}
  setInterval(tick,800);tick();
  addEventListener('pagehide',()=>{try{google.script.run.leave(game,me)}catch(e){}});
  res(Object.freeze({
   presence:p=>{for(const k in p){if(p[k]===null)delete pres[k];else pres[k]=p[k]}dirty=true;if(!busy)setTimeout(tick,0);const s=JSON.stringify(pres);known[me]=mk(me,JSON.parse(s),s);peers=Object.freeze(Object.values(known));return Promise.resolve()},
   peers:()=>peers,onPeers:f=>{pf.push(f);if(peers.length)setTimeout(()=>f({peers,joined:peers,updated:[],left:[]}),0);return()=>{}},
   onConnection:f=>{cf.push(f);setTimeout(()=>f(ok),0);return()=>{}},connected:()=>ok,
   emit:()=>Promise.resolve(),on:()=>()=>{}}))};
  try{google.script.url.getLocation(l=>go(String((l&&l.parameter&&l.parameter.g)||'main').replace(/[^A-Za-z0-9_-]/g,'').slice(0,30)||'main'))}catch(e){go('main')}})};
