import {afterEach,expect,it,vi} from 'vitest';
import {newSheet,type Sheet,type Workbook} from '../src/sheets/model';
import {mountSheets} from '../src/sheets/sheetapp';
const draft='obp.sheets.draft.v1';
afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();localStorage.removeItem(draft);vi.unstubAllGlobals();});
async function mount(sheets:Sheet[]){
 vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
 localStorage.setItem(draft,JSON.stringify({wb:{sheets}}));
 const root=document.body.appendChild(document.createElement('main'));await mountSheets(root,null);
 const read=():Workbook=>{window.dispatchEvent(new Event('pagehide'));return JSON.parse(localStorage.getItem(draft)!).wb;};
 const click=(id:string)=>root.querySelector<HTMLButtonElement>('#'+id)!.click();
 const prepare=(title='')=>{
  click('tblwiz');
  root.querySelector<HTMLInputElement>('#t-title')!.value=title;
  root.querySelector<HTMLTextAreaElement>('#t-cols')!.value='Nazwa,Kwota';
  root.querySelector<HTMLInputElement>('#t-rows')!.value='2';
 };
 const go=async()=>{root.querySelector<HTMLButtonElement>('.wiz [data-x=go]')!.click();await vi.waitFor(()=>expect(root.querySelector('.wiz')).toBeNull());};
 return {root,read,click,prepare,go};
}
it('P06-075 table wizard cannot apply to a different sheet after switching tabs',async()=>{
 const sheets=[newSheet('One'),newSheet('Two')];
 const {root,read,prepare,go,click}=await mount(sheets);prepare();
 root.querySelector<HTMLButtonElement>('.tab[data-i="1"]')!.click();
 await go();expect(read().sheets).toEqual(sheets);
 prepare();await go();expect(read().sheets[1].cells['0,0']?.v).toBe('Nazwa');
 expect(read().sheets[0]).toEqual(sheets[0]);click('undo');expect(read().sheets).toEqual(sheets);
});
it('P06-076 table wizard preserves an empty sheet with configured validation and layout',async()=>{
 const sh=newSheet('Data');sh.dv=[{r1:0,c1:0,r2:0,c2:0,kind:'whole',min:5}];sh.freeze={rows:3,cols:1};sh.colW={0:200};
 const {read,prepare,go,click}=await mount([sh]);prepare();await go();
 expect(read().sheets).toHaveLength(2);expect(read().sheets[0]).toEqual(sh);
 expect(read().sheets[1].cells['0,0']?.v).toBe('Nazwa');click('undo');expect(read().sheets).toEqual([sh]);click('redo');expect(read().sheets[0]).toEqual(sh);
});
it('P06-077 generated worksheet names never truncate half of an astral character, including duplicate suffixes',async()=>{
 const sh=newSheet('Data');sh.cells['0,0']={v:1};
 const title='A'.repeat(28)+'😀B';
 const {read,prepare,go}=await mount([sh]);
 prepare('X'.repeat(30)+'😀');await go();expect(read().sheets[1].name).toBe('X'.repeat(30));
 prepare(title);await go();expect(read().sheets[2].name).toBe(title);
 prepare(title);await go();expect(read().sheets[3].name).toBe('A'.repeat(28)+' 2');
 expect(read().sheets[3].name.length).toBeLessThanOrEqual(31);
});
