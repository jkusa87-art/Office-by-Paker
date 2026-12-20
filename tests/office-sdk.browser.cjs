'use strict';
// Smoke on the actual built Writer in an isolated Chromium profile. Only loopback assets.
const {mkdtempSync,readFileSync,rmSync,statSync}=require('node:fs');
const {tmpdir}=require('node:os');const {join,resolve,extname,sep}=require('node:path');
const {spawn}=require('node:child_process');const http=require('node:http');const assert=require('node:assert/strict');
const root=resolve(__dirname,'..','dist'),base=mkdtempSync(join(tmpdir(),'paker-office-ui-'));
const script=`(()=>{
 const result=document.getElementById('paker-sdk-test-result');
 function fail(e){result.textContent='FAIL: '+(e.message||e);}
 if(sessionStorage.getItem('sdk-profile-applied')){fail('Unexpected reload');return;}
 const check=(v,m)=>{if(!v)throw Error(m)};
 const get=id=>document.getElementById(id);
 let attempts=0;
 function wait(){
  const editor=document.querySelector('.tiptap[contenteditable=true],.ProseMirror[contenteditable=true]');
  if(!editor||!get('paker-settings')){if(++attempts<100){setTimeout(wait,50);return;}fail('Writer or gear not ready');return;}
  try{
   editor.focus();check(document.execCommand('insertText',false,'SYNTHETIC_OFFICE_DRAFT'),'insert synthetic text');
   check(editor.textContent.includes('SYNTHETIC_OFFICE_DRAFT'),'draft present');
   const old=editor.textContent,language=document.documentElement.lang;
   get('paker-settings').click();get('paker-profile-export').click();
   const field=get('paker-profile-text');const exported=JSON.parse(field.value);
   check(Object.keys(exported).length===4&&!field.value.includes('SYNTHETIC_OFFICE_DRAFT'),'no document in profile');
   field.value=PakerSettings.exportProfile({language:language==='pl'?'en':'pl',theme:'dark'});
   get('paker-profile-preview').click();check(!get('paker-profile-apply').disabled,'preview enabled');
   sessionStorage.setItem('sdk-profile-applied','yes');get('paker-profile-apply').click();
   check(localStorage.getItem('paker-theme')==='dark','profile persisted');
   check(document.documentElement.lang===language,'no immediate language reload');
   check(editor.isConnected&&editor.textContent===old,'draft remains in the same editor');
   check(get('paker-profile-status').textContent.length>0,'save feedback');
   document.querySelector('#paker-set .ps-x').click();
   check(!get('paker-set')&&editor.isConnected&&editor.textContent===old,'close preserves draft');
   result.textContent='PASS: Office unsaved document survives SDK import';
  }catch(e){fail(e);}
 }
 wait();
})();`;
const server=http.createServer((req,res)=>{
 try{
  const path=new URL(req.url,'http://127.0.0.1').pathname;
  if(path==='/paker-test.js'){res.writeHead(200,{'Content-Type':'text/javascript'});res.end(script);return;}
  const file=resolve(root,'.'+(path==='/'?'/index.html':decodeURIComponent(path)));
  if(!file.startsWith(root+sep)||!statSync(file).isFile()){res.writeHead(404);res.end();return;}
  const mime={'.html':'text/html','.js':'text/javascript','.css':'text/css','.json':'application/json','.png':'image/png','.svg':'image/svg','.woff2':'font/woff2'}[extname(file)]||'application/octet-stream';
  res.writeHead(200,{'Content-Type':mime});
  if(file===join(root,'index.html')){
   const html=readFileSync(file,'utf8').replace(/<script[^>]*paker-ads\.js[^>]*><\/script>/,'').replace('</body>','<pre id="paker-sdk-test-result">NOT RUN</pre><script type="module" src="/paker-test.js"></script></body>');
   res.end(html);
  }else res.end(readFileSync(file));
 }catch{res.writeHead(404);res.end();}
});
(async()=>{
 try{
  await new Promise((ok,fail)=>{server.once('error',fail);server.listen(0,'127.0.0.1',ok);});
  const args=['--headless','--no-sandbox','--disable-gpu','--disable-background-networking','--no-first-run','--disable-sync','--user-agent=Mozilla/5.0 Electron/30.0','--user-data-dir='+join(base,'browser'),'--virtual-time-budget=12000','--dump-dom','http://127.0.0.1:'+server.address().port+'/#/dokumenty'];
  const output=await new Promise((ok,fail)=>{
   const p=spawn(process.env.CHROMIUM||'chromium',args,{stdio:['ignore','pipe','pipe']});
   let out='',err='';const timer=setTimeout(()=>{p.kill('SIGKILL');fail(Error('Chromium timeout'));},40000);
   p.stdout.on('data',d=>out+=d);p.stderr.on('data',d=>err+=d);
   p.on('error',e=>{clearTimeout(timer);fail(e);});
   p.on('close',code=>{clearTimeout(timer);if(code!==0)fail(Error(err));else ok(out);});
  });
  assert.equal(output.match(/<pre id="paker-sdk-test-result">([^<]+)<\/pre>/)?.[1],'PASS: Office unsaved document survives SDK import');
  console.log('PASS: Office unsaved document survives SDK import');
 }catch(e){console.error(e);process.exitCode=1;}
 finally{server.close();rmSync(base,{recursive:true,force:true});}
})();
