const {spawn}=require('child_process');const path=require('path'),os=require('os');const {pathToFileURL}=require('url');
const EDGE='C:\\Program Files (x86)\\Microsoft\\Edge\\Application\\msedge.exe';const port=9450;
const udd=path.join(os.tmpdir(),'dbg35'+Date.now());
const e=spawn(EDGE,['--headless=new','--disable-gpu','--no-first-run','--remote-debugging-port='+port,'--user-data-dir='+udd,'about:blank'],{stdio:'ignore'});
(async()=>{let page;for(let i=0;i<50;i++){try{let l=await (await fetch('http://127.0.0.1:'+port+'/json/list')).json();page=l.find(x=>x.type==='page');if(page)break}catch(x){}await new Promise(r=>setTimeout(r,200))}
let ws=new WebSocket(page.webSocketDebuggerUrl);await new Promise(r=>ws.onopen=r);let id=0;ws.onmessage=ev=>{let m=JSON.parse(ev.data);if(m.method==='Runtime.exceptionThrown')console.log('EXC',JSON.stringify(m.params.exceptionDetails.exception&&m.params.exceptionDetails.exception.description||m.params.exceptionDetails.text));if(m.id===1){console.log('RESULT',JSON.stringify(m.result));}};
let send=(method,params={})=>{let i=++id;ws.send(JSON.stringify({id:i,method,params}));return new Promise(r=>{let h=ev=>{let m=JSON.parse(ev.data);if(m.id===i){ws.removeEventListener('message',h);r(m.result)}};ws.addEventListener('message',h)})};
await send('Runtime.enable');await send('Page.enable');await send('Page.navigate',{url:pathToFileURL(path.join(os.tmpdir(),'fubudemo.html')).href+'?step=objection'});
await new Promise(r=>setTimeout(r,2500));console.log(await send('Runtime.evaluate',{expression:'({cls:document.querySelector("#step-write").className,bo:document.querySelector("#step-objection").className,html:document.body.innerText.slice(0,50)})',returnByValue:true}));
ws.close();e.kill();process.exit(0);})();
