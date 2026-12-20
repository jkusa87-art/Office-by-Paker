const test=require('node:test');const assert=require('node:assert/strict');
const fs=require('node:fs');const vm=require('node:vm');const path=require('node:path');
const read=f=>fs.readFileSync(path.join(__dirname,'..',f),'utf8').replace(/\r\n/g,'\n');
function load(f){const mod={exports:{}};vm.runInThisContext('(function(module){'+read(f)+'\n})')(mod);return mod.exports;}
const S=load('public/paker-settings-sdk.js'),H=load('public/deferred-profile-host.js');
test('SDK profile host supports 14 languages; saves without automatic reload or editor access',()=>{
 assert.deepEqual([...H.locales].sort(),[...S.LOCALES].sort());
 const elements={'#paker-profile-apply':{},'#paker-profile-status':{},'#paker-profile':{prepend(n){this.note=n}}};
 let params,disposed=false;
 const container={querySelector:s=>elements[s]};const doc={createElement:()=>({})};
 const ui={mount(p){params=p;return ()=>{disposed=true;}}};
 const cleanup=H.mount({container,locale:'pl',storage:{},format:()=>'',ui,doc});
 assert.equal(elements['#paker-profile-apply'].textContent,'Zapisz profil');assert.match(elements['#paker-profile'].note.textContent,/po ponownym otwarciu/);
 params.onApplied();assert.match(elements['#paker-profile-status'].textContent,/Zapisano/);cleanup();assert.ok(disposed);
 assert.doesNotMatch(read('public/deferred-profile-host.js'),/location\.reload|\.setItem|\.getItem|fetch\(/);
});
test('all 45 profile combinations leave document, history and AI keys untouched',()=>{
 for(const language of [...S.LOCALES,'system'])for(const theme of S.THEMES){
  const m=new Map([['draft-writer','SYNTHETIC-DOCUMENT'],['ai-settings','SYNTHETIC-PRIVATE'],['recent-files','SYNTHETIC-HISTORY']]);
  const st=S.createLegacyStore({getItem:k=>m.get(k)??null,setItem:(k,v)=>m.set(k,v),removeItem:k=>m.delete(k)});
  const plan=st.prepareImport(S.exportProfile({language,theme}));assert.equal(m.size,3);assert.equal(st.applyFromUi(plan),'applied');
  assert.equal(m.get('draft-writer'),'SYNTHETIC-DOCUMENT');assert.equal(m.get('ai-settings'),'SYNTHETIC-PRIVATE');assert.equal(m.get('recent-files'),'SYNTHETIC-HISTORY');
  assert.deepEqual(Object.keys(JSON.parse(S.exportProfile(st.read().appearance))),['schemaVersion','kind','language','theme']);
 }
});
test('entrypoint order and real gear wiring, Back checks settings before editor leave guard',()=>{
 const html=read('index.html');const files=['paker-settings-sdk.js','settings-profile-ui.js','deferred-profile-host.js','paker-theme.js','i18n.js'];
 for(let i=1;i<files.length;i++)assert.ok(html.indexOf(files[i-1])>=0&&html.indexOf(files[i-1])<html.indexOf(files[i]));
 assert.match(read('public/paker-theme.js'),/profileCleanup = window.PakerDeferredProfile.mount/);
 const main=read('src/main.ts');assert.ok(main.indexOf('if (closeSdkSettings(document)) return;')<main.indexOf("const overlay = Array.from"));
 assert.match(main,/if \(guard\) void navigate\('#\/'/);
});
