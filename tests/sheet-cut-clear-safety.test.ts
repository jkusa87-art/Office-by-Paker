import {afterEach,expect,it,vi} from 'vitest';
import {newWorkbook,type Sheet} from '../src/sheets/model';
import {mountSheets} from '../src/sheets/sheetapp';
const draft='obp.sheets.draft.v1';
afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();localStorage.removeItem(draft);vi.unstubAllGlobals();});
async function mount(sh:Sheet,sel?:{ar:number;ac:number;fr:number;fc:number}){
  vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
  localStorage.setItem(draft,JSON.stringify({wb:{sheets:[sh]},sel}));
  const root=document.body.appendChild(document.createElement('main'));await mountSheets(root,null);
  const grid=root.querySelector<HTMLElement>('#gridwrap')!;
  const read=():Sheet=>{window.dispatchEvent(new Event('pagehide'));return JSON.parse(localStorage.getItem(draft)!).wb.sheets[0];};
  const key=(key:string,ctrlKey=false)=>grid.dispatchEvent(new KeyboardEvent('keydown',{key,ctrlKey,bubbles:true,cancelable:true}));
  const copy=(type:string,failType?:string)=>{
    const data=new Map<string,string>();
    grid.dispatchEvent(Object.assign(new Event(type,{cancelable:true}),{clipboardData:{setData:(k:string,v:string)=>{if(k===failType)throw Error('denied');data.set(k,v);}}}));
    return data;
  };
  return {read,key,copy};
}
it('cut refuses merged and protected sources before writing to the clipboard',async()=>{
  const sh=newWorkbook().sheets[0];sh.cells={'0,0':{v:7}};sh.merges=[{r1:0,c1:0,r2:0,c2:1}];
  const {read,copy}=await mount(sh);
  expect(copy('cut').size).toBe(0);
  expect(read().cells['0,0']).toEqual({v:7});
  expect(copy('copy').get('text/plain')).toBe('7');
});
it('cut preserves the source on clipboard failure and is undoable on success',async()=>{
  const sh=newWorkbook().sheets[0];sh.cells={'0,0':{v:7,s:{b:true},note:'N'}};
  const {read,key,copy}=await mount(sh);
  copy('cut','text/plain');expect(read().cells['0,0']?.v).toBe(7);
  copy('cut','application/x-paker-sheet-id');expect(read().cells['0,0']?.v).toBe(7);
  expect(copy('cut').get('text/plain')).toBe('7');
  expect(read().cells['0,0']).toBeUndefined();
  key('z',true);expect(read().cells['0,0']).toEqual(sh.cells['0,0']);
});
it('copy and cut reject an oversized range without truncating it or clearing source',async()=>{
  const sh=newWorkbook().sheets[0];sh.cells={'0,0':{v:7},'60000,1':{v:8}};
  const {read,copy}=await mount(sh,{ar:0,ac:0,fr:60000,fc:1});
  expect(copy('copy').size).toBe(0);expect(copy('cut').size).toBe(0);
  expect(read().cells).toEqual(sh.cells);
});
it('clear rejects merged destination and leaves all data unchanged',async()=>{
  const sh=newWorkbook().sheets[0];sh.cells={'0,0':{v:7},'0,1':{v:8}};sh.merges=[{r1:0,c1:1,r2:0,c2:2}];
  const {read,key}=await mount(sh,{ar:0,ac:0,fr:0,fc:1});
  key('Delete');expect(read().cells).toEqual(sh.cells);
});
it('clear keeps notes and formatting and undoes/redoes a whole selection',async()=>{
  const sh=newWorkbook().sheets[0];sh.cells={'0,0':{v:7,s:{b:true},note:'N'},'0,1':{f:'1+2'}};
  const {read,key}=await mount(sh,{ar:0,ac:0,fr:0,fc:1});
  key('Delete');expect(read().cells).toEqual({'0,0':{s:{b:true},note:'N'}});
  key('z',true);expect(read().cells).toEqual(sh.cells);
  key('y',true);expect(read().cells).toEqual({'0,0':{s:{b:true},note:'N'}});
});
it('cut on a protected sheet does not touch clipboard or source',async()=>{
  const sh=newWorkbook().sheets[0];sh.cells={'0,0':{v:7}};sh.protect=true;
  const {read,copy}=await mount(sh);
  expect(copy('cut').size).toBe(0);expect(read().cells).toEqual(sh.cells);
});
