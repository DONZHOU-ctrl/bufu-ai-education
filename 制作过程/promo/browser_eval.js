const { spawn } = require('child_process');
const fs=require('fs'), os=require('os'), path=require('path'); const {pathToFileURL}=require('url');
const EDGE='C:\\Program Files (x86)\\Microsoft\\Edge\\Application\\msedge.exe';
const SRC=process.argv[2], EXPR=process.argv[3], W=Number(process.argv[4]||1800), H=Number(process.argv[5]||1200);
const TMP=path.join(os.tmpdir(),'nstead_eval_'+Date.now()+'.html'); fs.copyFileSync(SRC,TMP);
const PORT=9460+Math.floor(Math.random()*200); const udd=path.join(os.tmpdir(),'ns-eval-'+Date.now());
const e=spawn(EDGE,['--headless=new','--disable-gpu','--no-first-run','--remote-debugging-port='+PORT,'--user-data-dir='+udd,'--window-size='+W+','+H,'about:blank'],{stdio:'ignore'});
const sleep=ms=>new Promise(r=>setTimeout(r,ms));
(async()=>{let page;for(let i=0;i<60;i++){try{let l=await(await fetch('http://127.0.0.1:'+PORT+'/json/list')).json();page=l.find(x=>x.type==='page');if(page)break}catch(x){}await sleep(200)}
let ws=new WebSocket(page.webSocketDebuggerUrl);await new Promise(r=>ws.onopen=r);let id=0;let pend=new Map();ws.onmessage=ev=>{let m=JSON.parse(ev.data);if(m.id&&pend.has(m.id)){pend.get(m.id)(m.result);pend.delete(m.id)}};
let send=(method,params={})=>new Promise(resolve=>{let i=++id;pend.set(i,resolve);ws.send(JSON.stringify({id:i,method,params}))});
await send('Page.enable');await send('Runtime.enable');await send('Emulation.setDeviceMetricsOverride',{width:W,height:H,deviceScaleFactor:1,mobile:false});await send('Page.navigate',{url:pathToFileURL(TMP).href});await sleep(1500);
let r=await send('Runtime.evaluate',{expression:EXPR,returnByValue:true,awaitPromise:true}); console.log(JSON.stringify(r.result&&r.result.value!==undefined?r.result.value:r,null,1));
ws.close();e.kill();process.exit(0);})().catch(e=>{console.error(e);process.exit(2)});
