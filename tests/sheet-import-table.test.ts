import {afterEach,expect,it,vi} from 'vitest';
import {newWorkbook,type Sheet} from '../src/sheets/model';
import {mountSheets} from '../src/sheets/sheetapp';
import * as panel from '../src/ai/panel';
import * as ai from '../src/ai/core';
import * as scan from '../src/ai/scan';

const draft='obp.sheets.draft.v1';
afterEach(()=>{
  window.dispatchEvent(new Event('paker:leave'));
  document.body.replaceChildren();
  localStorage.removeItem(draft);
  vi.restoreAllMocks();vi.unstubAllGlobals();
});

async function setup(initial: Partial<Sheet>={}) {
  vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
  vi.stubGlobal('confirm',vi.fn(()=>false));
  const wb=newWorkbook();
  Object.assign(wb.sheets[0],initial);
  localStorage.setItem(draft,JSON.stringify({wb}));
  const root=document.body.appendChild(document.createElement('main'));
  const mount=vi.spyOn(panel,'mountAiPanel').mockReturnValue({toggle(){}});
  await mountSheets(root,null);
  const action=mount.mock.calls[0][1].actions.find(a=>a.label.includes('Wstaw tabelę'))!;
  function cells(){
    window.dispatchEvent(new Event('pagehide'));
    return JSON.parse(localStorage.getItem(draft)!).wb.sheets[0].cells;
  }
  return {root,cells,insert:(data:string)=>action.run(data)};
}
it('preserves codes and long identifiers',async()=>{
  const {insert,cells}=await setup();
  insert('Kod;Nr\n0012;12345678901234567');
  expect(cells()['1,0'].v).toBe('0012');
  expect(cells()['1,1'].v).toBe('12345678901234567');
});
it('keeps extracted formula-like text literal',async()=>{
  const {insert,cells}=await setup();
  insert('A;B\n=1+2;2,5');
  expect(cells()['1,0'].v).toBe('=1+2');
  expect(cells()['1,1'].v).toBe(2.5);
});
it('does not silently replace existing data',async()=>{
  const {insert,cells}=await setup({cells:{'1,1':{v:42}}});
  insert('A;B\n1;2');
  expect(cells()).toEqual({'1,1':{v:42}});
});
it('rejects a table too wide for the grid',async()=>{
  const {insert,cells}=await setup();
  const row=Array(16385).fill('X').join(';');
  insert(row+'\n'+row);
  expect(Object.keys(cells()).length).toBe(0);
});
it('rejects a partial write over merged cells',async()=>{
  const {insert,cells}=await setup({merges:[{r1:1,r2:1,c1:1,c2:2}]});
  insert('A;B\n1;2');
  expect(cells()).toEqual({});
});
it('checks cell validation before inserting any rows',async()=>{
  const {insert,cells}=await setup({dv:[{r1:1,r2:1,c1:1,c2:1,kind:'whole',min:10}]});
  insert('A;B\n1;2');
  expect(cells()).toEqual({});
});

async function photo(protect=false) {
  const {root,cells}=await setup({protect,cells:{'0,0':{note:'kod',s:{b:true}}}});
  vi.spyOn(ai,'loadAiSettings').mockReturnValue({...ai.defaultSettings(),key:'test',consent:true});
  vi.spyOn(scan,'prepareScan').mockReturnValue({result:Promise.resolve({mime:'image/jpeg',b64:'AAAA'}),cancel(){}});
  let finish!:(s:string)=>void;
  const ask=vi.spyOn(ai,'askVision').mockImplementation(()=>new Promise(r=>{finish=r}));
  vi.spyOn(HTMLInputElement.prototype,'click').mockImplementation(function(this:HTMLInputElement){
    Object.defineProperty(this,'files',{value:[new File(['test'],'scan')]});
    this.dispatchEvent(new Event('change'));
  });
  const q=root.querySelector<HTMLInputElement>('.menusearch')!;
  q.value='Tabela ze zdjęcia'; q.dispatchEvent(new Event('input'));
  q.dispatchEvent(new KeyboardEvent('keydown',{key:'Enter'}));
  await new Promise(r=>setTimeout(r,5));
  return {root,cells,ask,finish};
}
it('does not request a scan on a protected sheet',async()=>{
  const {ask,root}=await photo(true);
  expect(ask).not.toHaveBeenCalled();
  expect(root.textContent).toContain('chroniony');
});
it('keeps original scan destination and formatting after cursor moves',async()=>{
  const {root,cells,finish}=await photo();
  root.querySelector('#gridwrap')!.dispatchEvent(new KeyboardEvent('keydown',{key:'ArrowRight',bubbles:true}));
  finish('A;B\n1;2');
  await new Promise(r=>setTimeout(r,5));
  expect(cells()['0,0']).toMatchObject({v:'A',note:'kod',s:{b:true}});
});
it('preserves formatting and notes for an import without cursor movement',async()=>{
  const {cells,finish}=await photo();
  finish('A;B\n1;2');
  await new Promise(r=>setTimeout(r,5));
  expect(cells()['0,0']).toMatchObject({v:'A',note:'kod',s:{b:true}});
});
it('does not insert into another sheet during recognition',async()=>{
  const {root,finish}=await photo();
  root.querySelector<HTMLButtonElement>('#addsheet')!.click();
  finish('A;B\n1;2');
  await new Promise(r=>setTimeout(r,5));
  window.dispatchEvent(new Event('pagehide'));
  const wb=JSON.parse(localStorage.getItem(draft)!).wb;
  expect(wb.sheets[1].cells).toEqual({});
});
it('aborts recognition on leaving the workbook',async()=>{
  const {ask}=await photo();
  window.dispatchEvent(new Event('paker:leave'));
  expect(ask.mock.calls[0][4]?.aborted).toBe(true);
});
it('blocks writes into the output of a spilled formula',async()=>{
  const {insert,cells}=await setup({cells:{'0,0':{f:'SEQUENCE(2,2)'}}});
  vi.mocked(confirm).mockReturnValue(true);
  insert('A;B\n1;2');
  expect(cells()['1,1']).toBeUndefined();
});
it('undo restores the complete previous range after confirmed replacement',async()=>{
  const initial={'0,0':{f:'1+1',note:'test',s:{b:true}}};
  const {insert,cells,root}=await setup({cells:initial});
  vi.mocked(confirm).mockReturnValue(true);
  insert('A;B\n1;2');
  expect(cells()['0,0']).toEqual({v:'A',note:'test',s:{b:true}});
  root.querySelector<HTMLButtonElement>('#undo')!.click();
  expect(cells()).toEqual(initial);
});
it('literal equals signs do not bypass numeric validation',async()=>{
  const {insert,cells}=await setup({dv:[{r1:1,r2:1,c1:1,c2:1,kind:'whole'}]});
  insert('A;B\n1;=abc');
  expect(cells()).toEqual({});
});
