import { Editor } from '@tiptap/core';
import { createExtensions } from '../src/writer/extensions';
import { openWizard } from '../src/writer/wizard';
import { afterEach, expect, it, vi } from 'vitest';
import { openSlideWizard } from '../src/slides/wizard';
import { openTableWizard } from '../src/sheets/wizard';
import * as ai from '../src/ai/core';

afterEach(() => { vi.restoreAllMocks(); document.body.replaceChildren(); });

function setup(table=false) {
  vi.spyOn(ai,'loadAiSettings').mockReturnValue({consent:true,key:'test',provider:'openai'} as ai.AiSettings);
  const pending: ((text:string)=>void)[] = [];
  const ask = vi.spyOn(ai,'ask').mockImplementation(()=>new Promise<string>(resolve=>pending.push(resolve)));
  const root=document.body.appendChild(document.createElement('div'));
  const apply=vi.fn();
  if (table) openTableWizard(root,apply);
  else openSlideWizard(root,[{name:'A',id:'a'}],apply);
  const button=(name:string)=>root.querySelector<HTMLButtonElement>('[data-x='+name+']')!;
  const field=root.querySelector<HTMLInputElement>(table?'#t-pre':'#p-topic')!;
  field.value=table?'ai':'Transport';
  // Slide-generation fixtures below contain one content slide. Match the
  // selected count so the tests isolate cancellation, parsing and validation.
  if (!table) root.querySelector<HTMLInputElement>('#p-n')!.value='1';
  const go=button(table?'go':'ai');
  go.click();
  return {ask,go,button,apply,field,pending};
}
const deck=JSON.stringify({slides:[{title:'Plan',bullets:['Treść']}]});
it.each([true,false])('cancel aborts in-flight generation table=%s',async table=>{
  const {ask,button,apply,pending}=setup(table);
  button('cancel').click();
  pending[0]('not json');
  await new Promise(resolve=>setTimeout(resolve,0));
  expect(ask.mock.calls[0][3]?.aborted).toBe(true);
  expect(document.querySelector('.toast')).toBeNull();
  expect(apply).not.toHaveBeenCalled();
});
it('editing a prompt allows retry and discards a late response',async()=>{
  const {go,apply,field,pending}=setup();
  field.value='Nowy temat';
  field.dispatchEvent(new Event('input',{bubbles:true}));
  expect(go.disabled).toBe(false);
  go.click();
  pending[0](deck);
  await new Promise(resolve=>setTimeout(resolve,0));
  expect(apply).not.toHaveBeenCalled();
  expect(go.disabled).toBe(true);
  pending[1](deck);
  await vi.waitFor(()=>expect(apply).toHaveBeenCalledOnce());
  expect(apply.mock.calls[0][0].title).toBe('Nowy temat');
});

const columns=[{name:'Kwota',kind:'num'}];
it.each([
  [true,{columns:[{}]}],
  [true,{columns,rows:[[1,2]]}],
  [true,{columns,rows:[[{amount:4}]]}],
  [false,{slides:[{}]}],
  [false,{slides:[{title:'T',bullets:[{}]}]}],
  [false,{slides:[{title:'T',notes:{}}]}]
] as const)('rejects invalid generated content %j %j',async(table,data)=>{
  const {go,apply,pending}=setup(table);
  pending[0](JSON.stringify(data));
  await vi.waitFor(()=>expect(go.disabled).toBe(false));
  expect(apply).not.toHaveBeenCalled();
  expect(go.isConnected).toBe(true);
  expect(document.querySelector('.toast')).toBeTruthy();
});
it('does not interpret the string false as a request to sum',async()=>{
  const {apply,pending}=setup(true);
  pending[0](JSON.stringify({columns:[{...columns[0],sum:'false'}],rows:[[0]]}));
  await vi.waitFor(()=>expect(apply).toHaveBeenCalledOnce());
  expect(apply.mock.calls[0][0].cols[0].sum).toBe(false);
});
it('handles indented fenced JSON with trailing spaces',async()=>{
  const {apply,pending}=setup();
  pending[0]('  ```json  \n'+deck+'\n  ```  ');
  await vi.waitFor(()=>expect(apply).toHaveBeenCalledOnce());
});
it('limits oversized generated grids before filling blank cells', async()=>{
  const {pending,apply,go}=setup(true);
  pending[0](JSON.stringify({columns:Array(2000).fill(columns[0]),rows:Array(501).fill([])}));
  await vi.waitFor(()=>expect(go.disabled).toBe(false));
  expect(apply).not.toHaveBeenCalled();
});
it('keeps empty cells aligned and preserves numeric zero',async()=>{
  const {apply,pending}=setup(true);
  pending[0](JSON.stringify({columns:[...columns,{name:'Opis'}],rows:[[0,null],[12]]}));
  await vi.waitFor(()=>expect(apply).toHaveBeenCalledOnce());
  expect(apply.mock.calls[0][0].rows).toEqual([[0,''],[12,'']]);
});

it('closing the document wizard aborts its pending generation',async()=>{
  vi.spyOn(ai,'loadAiSettings').mockReturnValue({...ai.defaultSettings(),consent:true,key:'test',provider:'openai'});
  const ask=vi.spyOn(ai,'ask').mockImplementation(()=>new Promise<string>(()=>{}));
  const editor=new Editor({extensions:createExtensions(),content:'<p>Test</p>'});
  try {
    openWizard(document.body,editor);
    document.querySelector<HTMLButtonElement>('[data-x=ai]')!.click();
    document.querySelector<HTMLButtonElement>('[data-x=cancel]')!.click();
    expect(ask.mock.calls[0][3]?.aborted).toBe(true);
    expect(editor.getText()).toBe('Test');
  } finally { editor.destroy(); }
});
