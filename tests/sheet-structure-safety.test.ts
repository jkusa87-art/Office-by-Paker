import {afterEach,expect,it,vi} from 'vitest';
import {newSheet,MAX_ROWS,MAX_COLS,type Sheet} from '../src/sheets/model';
import {mountSheets} from '../src/sheets/sheetapp';
const draft='obp.sheets.draft.v1';
afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();localStorage.removeItem(draft);vi.unstubAllGlobals();});
async function mount(sh:Sheet){
  vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
  localStorage.setItem(draft,JSON.stringify({wb:{sheets:[sh]}}));
  const root=document.body.appendChild(document.createElement('main'));await mountSheets(root,null);
  const read=():Sheet=>{window.dispatchEvent(new Event('pagehide'));return JSON.parse(localStorage.getItem(draft)!).wb.sheets[0];};
  const click=(id:string)=>root.querySelector<HTMLButtonElement>('#'+id)!.click();
  return {read,click};
}
it('inserting rows or columns cannot push existing cells beyond editor bounds',async()=>{
  const sh=newSheet('Data');sh.cells={'0,0':{v:1},[`${MAX_ROWS-1},0`]:{v:2},[`0,${MAX_COLS-1}`]:{v:3}};
  const {read,click}=await mount(sh);
  click('addrow');click('addcol');expect(read()).toEqual(sh);
  click('undo');expect(read()).toEqual(sh);
});
it('inserting columns refuses to move validation, hidden columns or other metadata outside the grid',async()=>{
  const sh=newSheet('Data');sh.hiddenCols={[MAX_COLS-1]:true};sh.dv=[{r1:0,c1:MAX_COLS-1,r2:0,c2:MAX_COLS-1,kind:'whole'}];
  const {read,click}=await mount(sh);click('addcol');expect(read()).toEqual(sh);
});
it('sorting refuses merged ranges without changing data',async()=>{
  const sh=newSheet('Data');sh.cells={'0,0':{v:9},'1,0':{v:1}};sh.merges=[{r1:0,c1:0,r2:0,c2:1}];
  const {read,click}=await mount(sh);click('sortasc');expect(read()).toEqual(sh);
});
it('sorting validates the entire proposed change before writing and keeps history intact',async()=>{
  const sh=newSheet('Data');sh.cells={'0,0':{v:9},'1,0':{v:1}};sh.dv=[{r1:0,c1:0,r2:0,c2:0,kind:'whole',min:5}];
  const {read,click}=await mount(sh);click('sortasc');expect(read()).toEqual(sh);
  click('undo');expect(read()).toEqual(sh);
});
it('valid sorting moves entire rows and can be undone',async()=>{
  const sh=newSheet('Data');sh.cells={'0,0':{v:9},'0,1':{v:'nine'},'1,0':{v:1},'1,1':{v:'one',note:'keep'}};
  const {read,click}=await mount(sh);click('sortasc');expect(read().cells['0,1']).toEqual({v:'one',note:'keep'});
  click('undo');expect(read()).toEqual(sh);click('redo');expect(read().cells['0,0']).toEqual({v:1});
});
