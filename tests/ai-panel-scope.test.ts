import {afterEach,expect,it,vi} from 'vitest';
import {mountAiPanel} from '../src/ai/panel';
import {defaultSettings,saveAiSettings} from '../src/ai/core';
afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));saveAiSettings(defaultSettings());document.body.replaceChildren();vi.unstubAllGlobals();});
function setup(){
  saveAiSettings({...defaultSettings(),key:'fake',consent:true});
  const root=document.body.appendChild(document.createElement('main'));
  const panel=mountAiPanel(root,{app:'dokumenty',system:'sys',context:()=>({selection:'PRIVATE',document:'PRIVATE DOCUMENT'}),actions:[],quick:[],placeholder:'test'});
  panel.toggle();
  const field=(f:string)=>root.querySelector<HTMLInputElement & HTMLSelectElement>('[data-f="'+f+'"]')!;
  const click=(a:string)=>root.querySelector<HTMLButtonElement>('[data-a="'+a+'"]')!.click();
  const send=(text:string)=>{root.querySelector('textarea')!.value=text;click('send');};
  const done=()=>vi.waitFor(()=>expect(root.querySelector<HTMLButtonElement>('[data-a="send"]')!.disabled).toBe(false));
  return {root,field,click,send,done};
}
it('defaults to no history or document on each request, with history as one-time opt-in',async()=>{
  const sent:any[]=[];
  vi.stubGlobal('fetch',vi.fn(async(_url:string,init:RequestInit)=>{sent.push(JSON.parse(String(init.body)));return new Response(JSON.stringify({choices:[{message:{content:'OK'}}]}));}));
  const {field,send,done}=setup();
  field('context').value='document';send('first');await done();
  expect(JSON.stringify(sent[0])).toContain('PRIVATE DOCUMENT');
  expect(field('context').value).toBe('none');
  send('second');await done();
  expect(JSON.stringify(sent[1])).not.toContain('PRIVATE');
  expect(JSON.stringify(sent[1])).not.toContain('first');
  field('history').checked=true;send('third');await done();
  expect(JSON.stringify(sent[2])).toContain('PRIVATE DOCUMENT');
  expect(field('history').checked).toBe(false);
  send('fourth');await done();
  expect(JSON.stringify(sent[3])).not.toContain('third');
});
it('clearing an in-flight conversation aborts it and rejects a late response from history',async()=>{
  let resolve!:(r:Response)=>void;let signal:AbortSignal|undefined;
  const fetchMock=vi.fn((_url:string,init:RequestInit)=>{signal=init.signal as AbortSignal;return new Promise<Response>(r=>{resolve=r;});});
  vi.stubGlobal('fetch',fetchMock);
  const {root,field,click,send,done}=setup();
  field('context').value='document';send('private');
  await vi.waitFor(()=>expect(fetchMock).toHaveBeenCalledOnce());
  click('clear');expect(signal?.aborted).toBe(true);
  resolve(new Response(JSON.stringify({choices:[{message:{content:'LATE'}}]})));await done();
  expect(root.querySelector('.ai-log')?.textContent).toBe('');
  const next=vi.fn(async(_url:string,init:RequestInit)=>{expect(String(init.body)).not.toContain('LATE');expect(String(init.body)).not.toContain('PRIVATE');return new Response(JSON.stringify({choices:[{message:{content:'OK'}}]}));});
  vi.stubGlobal('fetch',next);field('history').checked=true;send('new');await done();
  expect(next).toHaveBeenCalledOnce();
});
