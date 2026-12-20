/* Paker SDK Settings 0.1.0 — only language and theme; no secrets, permissions, network or filesystem. */
(function(root,factory){
  'use strict';
  const sdk=factory();
  if(typeof module==='object'&&module.exports)module.exports=sdk;
  else root.PakerSettings=sdk;
})(typeof globalThis==='undefined'?window:globalThis,function(){
  'use strict';
  const VERSION='0.1.0';
  const LOCALES=Object.freeze('en pl de fr es it pt nl cs sk uk ru tr zh'.split(' '));
  const THEMES=Object.freeze(['system','light','dark']);
  const KEYS=Object.freeze({language:'paker-lang',theme:'paker-theme'});
  const validLanguage=v=>v==='system'||LOCALES.includes(v);
  const validTheme=v=>THEMES.includes(v);
  const DEFAULTS=Object.freeze({language:'system',theme:'system'});
  const normalized=(language,theme)=>Object.freeze({language:validLanguage(language)?language:'system',theme:validTheme(theme)?theme:'system'});
  const fail=()=>{throw Error('Invalid Paker appearance profile');};
  function exportProfile(appearance){
    if(!appearance||!validLanguage(appearance.language)||!validTheme(appearance.theme))fail();
    return JSON.stringify({schemaVersion:1,kind:'paker-appearance',language:appearance.language,theme:appearance.theme});
  }
  function parseProfile(text){
    if(typeof text!=='string'||text.length>512)fail();
    // Canonical field order, JSON whitespace only. Reject duplicate keys, alternate types,
    // escapes, extra fields, and future versions; no generic object merge or execution.
    const re=/^[ \t\r\n]*\{[ \t\r\n]*"schemaVersion"[ \t\r\n]*:[ \t\r\n]*1[ \t\r\n]*,[ \t\r\n]*"kind"[ \t\r\n]*:[ \t\r\n]*"paker-appearance"[ \t\r\n]*,[ \t\r\n]*"language"[ \t\r\n]*:[ \t\r\n]*"([a-z]{2}|system)"[ \t\r\n]*,[ \t\r\n]*"theme"[ \t\r\n]*:[ \t\r\n]*"(system|light|dark)"[ \t\r\n]*\}[ \t\r\n]*$/;
    const m=re.exec(text);
    if(!m||m[0].length!==text.length||!validLanguage(m[1]))fail();
    return Object.freeze({language:m[1],theme:m[2]});
  }
  function resolveAppearance(appearance,systemLanguage,systemDark){
    if(!appearance||!validLanguage(appearance.language)||!validTheme(appearance.theme))fail();
    const base=typeof systemLanguage==='string'?systemLanguage.toLowerCase().split(/[-_]/)[0]:'';
    return Object.freeze({language:appearance.language==='system'?(LOCALES.includes(base)?base:'en'):appearance.language,
      theme:appearance.theme==='system'?(systemDark===true?'dark':'light'):appearance.theme});
  }
  // Existing browser/Electron keys remain source of truth. No write on read/migration.
  // Caller owns the storage origin and explicit trusted UI for applyFromUi.
  function createLegacyStore(storage,{clock=Date.now}={}){
    if(!storage||!['getItem','setItem','removeItem'].every(k=>typeof storage[k]==='function')||typeof clock!=='function')throw Error('Invalid store');
    let pending=null,lastTime=-1;
    const snapshot=()=>{const language=storage.getItem(KEYS.language),theme=storage.getItem(KEYS.theme);
      if(![language,theme].every(v=>v===null||typeof v==='string'))throw Error('Unreadable store');
      return {language,theme};};
    const same=(a,b)=>a.language===b.language&&a.theme===b.theme;
    const tick=()=>{const t=clock();if(!Number.isSafeInteger(t)||t<0||t<lastTime)throw Error('Invalid clock');lastTime=t;return t;};
    function read(){try{const raw=snapshot();return Object.freeze({status:(raw.language!==null&&!validLanguage(raw.language)||raw.theme!==null&&!validTheme(raw.theme))?'invalid-legacy':'ok',appearance:normalized(raw.language,raw.theme)});}
      catch{return Object.freeze({status:'unavailable',appearance:DEFAULTS});}}
    function prepareImport(text){
      pending=null;
      const next=parseProfile(text),before=snapshot(),issued=tick();
      const plan=Object.freeze({before:normalized(before.language,before.theme),after:next});
      pending={plan,before,issued};return plan;
    }
    function applyFromUi(plan){
      const p=pending;pending=null;
      if(!p||p.plan!==plan)return 'stale';
      try{if(tick()-p.issued>=120000||!same(snapshot(),p.before))return 'stale';}catch{return 'unavailable';}
      const changed=[];
      try{
        for(const key of ['language','theme']){
          if(p.before[key]===plan.after[key])continue;
          changed.push(key);storage.setItem(KEYS[key],plan.after[key]);
        }
        if(!same(snapshot(),plan.after))throw Error('Write not verified');
        return 'applied';
      }catch{
        // Multi-key localStorage isn't transactional: best-effort restore only touched keys,
        // refuse to report success if restoration is incomplete or a concurrent write intervenes.
        for(const key of changed.reverse()){
          try{
            const value=storage.getItem(KEYS[key]);
            if(value!==plan.after[key]&&value!==p.before[key])continue;
            if(p.before[key]===null)storage.removeItem(KEYS[key]);else storage.setItem(KEYS[key],p.before[key]);
          }catch{}
        }
        try{return same(snapshot(),p.before)?'failed-restored':'rollback-failed';}catch{return 'rollback-failed';}
      }
    }
    return Object.freeze({read,prepareImport,applyFromUi,cancel(){pending=null;}});
  }
  return Object.freeze({VERSION,LOCALES,THEMES,KEYS,DEFAULTS,exportProfile,parseProfile,resolveAppearance,createLegacyStore});
});
