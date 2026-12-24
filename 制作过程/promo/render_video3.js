const {spawn,spawnSync}=require('child_process');
const fs=require('fs'),os=require('os'),path=require('path');const {pathToFileURL}=require('url');
const ROOT='D:\\工作区\\不服_AI教育第三方案\\制作过程';
const EDGE='C:\\Program Files (x86)\\Microsoft\\Edge\\Application\\msedge.exe';
const FFMPEG=process.env.FFMPEG_PATH||'ffmpeg';
const FR=path.join(ROOT,'frames3'); const OUT=path.join(ROOT,'..','交付文件','不服+30秒实机演示.mp4'); const AUDIO=path.join(ROOT,'promo','mix_final.wav');
fs.mkdirSync(FR,{recursive:true}); for(const f of fs.readdirSync(FR)) fs.unlinkSync(path.join(FR,f));
const htmlFilm=path.join(os.tmpdir(),'fubufilm3.html'), htmlDemo=path.join(os.tmpdir(),'fubudemo3.html');
fs.copyFileSync(path.join(ROOT,'promo','film_text.html'),htmlFilm); fs.copyFileSync(path.join(ROOT,'promo','dishui_demo.html'),htmlDemo);
const PORT=9468; const UDD=path.join(os.tmpdir(),'fubu-render-'+Date.now());
const edge=spawn(EDGE,['--headless=new','--disable-gpu','--hide-scrollbars','--no-first-run','--force-device-scale-factor=1','--allow-file-access-from-files','--remote-debugging-port='+PORT,'--user-data-dir='+UDD,'--window-size=1280,720','about:blank'],{stdio:'ignore'});
const sleep=ms=>new Promise(r=>setTimeout(r,ms));
(async()=>{
 let page; for(let i=0;i<60;i++){try{let l=await(await fetch('http://127.0.0.1:'+PORT+'/json/list')).json();page=l.find(x=>x.type==='page');if(page)break}catch(e){} await sleep(200)}
 let ws=new WebSocket(page.webSocketDebuggerUrl);await new Promise(r=>ws.onopen=r);
 let seq=0;const pend=new Map();let ex=[];
 ws.onmessage=ev=>{let m=JSON.parse(ev.data);if(m.id&&pend.has(m.id)){let p=pend.get(m.id);pend.delete(m.id);if(m.error)p.reject(new Error(JSON.stringify(m.error)));else p.resolve(m.result)}if(m.method==='Runtime.exceptionThrown')ex.push(m.params.exceptionDetails.text)};
 let send=(method,params={})=>new Promise((resolve,reject)=>{let id=++seq;pend.set(id,{resolve,reject});ws.send(JSON.stringify({id,method,params}))});
 let ev=async expression=>{let r=await send('Runtime.evaluate',{expression,returnByValue:true,awaitPromise:true});if(r.exceptionDetails)throw new Error(r.exceptionDetails.text+' '+(r.exceptionDetails.exception&&r.exceptionDetails.exception.description||''));return r.result.value};
 let shot=async fn=>{let s=await send('Page.captureScreenshot',{format:'png',fromSurface:true,captureBeyondViewport:false});fs.writeFileSync(path.join(FR,fn),Buffer.from(s.data,'base64'))};
 let load=async url=>{await send('Page.navigate',{url});for(let i=0;i<50;i++){await sleep(100);try{if(await ev('document.readyState')==='complete')break}catch(e){}} await ev('document.fonts?document.fonts.ready.then(()=>true):true'); await sleep(450);};
 await send('Page.enable');await send('Runtime.enable');await send('Emulation.setDeviceMetricsOverride',{width:1280,height:720,deviceScaleFactor:1,mobile:false});
 let idx=0;
 async function film(seg,n){await load(pathToFileURL(htmlFilm).href+'?seg='+seg); for(let i=0;i<n;i++){await ev(`window.renderAt(${i/30})`); await shot('f_'+String(idx++).padStart(4,'0')+'.png');} console.log('film',seg,n,'cum',idx);}
 await film('hook',216);
 await film('title',150);
 await load(pathToFileURL(htmlDemo).href+'?record=1&cursor=1&step=write');
 for(let i=0;i<435;i++){await ev(`window.playDemo(${i/30})`);await shot('f_'+String(idx++).padStart(4,'0')+'.png');if(i%60===0)console.log('demo',i);}
 console.log('demo done cum',idx);
 await film('end',99);
 console.log('TOTAL',idx,'exceptions',JSON.stringify(ex));
 if(idx!==900) throw new Error('wrong frame count '+idx);
 const args=['-y','-hide_banner','-loglevel','error','-framerate','30','-start_number','0','-i',path.join(FR,'f_%04d.png'),'-i',AUDIO,'-map','0:v:0','-map','1:a:0','-c:v','libx264','-preset','medium','-crf','17','-pix_fmt','yuv420p','-r','30','-c:a','aac','-b:a','192k','-ar','48000','-t','30','-movflags','+faststart','-shortest',OUT];
 console.log('ENCODE'); const r=spawnSync(FFMPEG,args,{stdio:'inherit',timeout:300000}); console.log('ffmpeg',r.status); if(r.status!==0)throw new Error('ffmpeg failed');
 console.log('DONE',OUT,'exceptions',JSON.stringify(ex));
 ws.close(); edge.kill(); process.exit(0);
})().catch(e=>{console.error(e.stack||e);try{edge.kill()}catch(_){}process.exit(2)});
