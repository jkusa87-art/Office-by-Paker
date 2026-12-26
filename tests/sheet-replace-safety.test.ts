import {afterEach,expect,it,vi} from 'vitest';
import {newSheet,type Sheet} from '../src/sheets/model';
import {mountSheets} from '../src/sheets/sheetapp';
const draft='obp.sheets.draft.v1';
afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();localStorage.removeItem(draft);vi.unstubAllGlobals();});
async function mount(sh:Sheet){
  vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
  localStorage.setItem(draft,JSON.stringify({wb:{sheets:[sh]}}));
  const root=document.body.appendChild(document.createElement('main'));await mountSheets(root,null);
  window.dispatchEvent(new KeyboardEvent('keydown',{ctrlKey:true,key:'h'}));
  const q=root.querySelector<HTMLInputElement>('.fb-q')!,r=root.querySelector<HTMLInputElement>('.fb-r')!;
  const search=(s:string)=>{q.value=s;q.dispatchEvent(new Event('input'));};
  const replace=(s:string,all=true)=>{r.value=s;root.querySelector<HTMLButtonElement>(all?'[data-a=repall]':'[data-a=rep]')!.click();};
  const read=():Sheet=>{window.dispatchEvent(new Event('pagehide'));return JSON.parse(localStorage.getItem(draft)!).wb.sheets[0];};
  const undo=()=>root.querySelector<HTMLButtonElement>('#undo')!.click();
  return {root,search,replace,read,undo};
}
it('rejects all replacements if even one destination violates validation',async()=>{
  const sh=newSheet('Data');sh.cells={'0,0':{v:12},'1,0':{v:12}};
  sh.dv=[{r1:1,r2:1,c1:0,c2:0,kind:'whole',min:10}];
  const {search,replace,read,undo}=await mount(sh);
  search('12');replace('2');expect(read()).toEqual(sh);
  undo();expect(read()).toEqual(sh);
});
it('does not reject sparse replacements because of an untouched merge between them',async()=>{
  const sh=newSheet('Data');sh.cells={'0,0':{v:'kot',note:'opis'},'4,0':{v:'kot'}};
  sh.merges=[{r1:2,r2:2,c1:0,c2:1}];
  const {search,replace,read,undo}=await mount(sh);search('kot');replace('pies');
  expect(read().cells['0,0']).toEqual({v:'pies',note:'opis'});expect(read().cells['4,0']).toEqual({v:'pies'});
  undo();expect(read()).toEqual(sh);
});
it('rejects an individual replacement in a merged cell and reports no-op replacement as unchanged',async()=>{
  const sh=newSheet('Data');sh.cells={'0,0':{v:'kot'}};sh.merges=[{r1:0,r2:0,c1:0,c2:1}];
  const {root,search,replace,read}=await mount(sh);search('kot');replace('pies',false);expect(read()).toEqual(sh);
  replace('kot');expect(root.querySelector('.fb-count')?.textContent).not.toContain('zamieniono');expect(read()).toEqual(sh);
});
