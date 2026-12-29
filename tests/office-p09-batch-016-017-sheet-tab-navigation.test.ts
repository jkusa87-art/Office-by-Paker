// @vitest-environment jsdom
import {afterEach,expect,it,vi} from 'vitest';
import {newSheet,type Workbook} from '../src/sheets/model';
import {mountSheets} from '../src/sheets/sheetapp';
import {adjacentVisibleSheetIndex,nearestVisibleSheetIndex} from '../src/sheets/sheetTabs';

const draft='obp.sheets.draft.v1';
afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();localStorage.removeItem(draft);vi.unstubAllGlobals();});
async function mount(wb:Workbook,si=0){
 vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
 vi.stubGlobal('confirm',vi.fn(()=>true));
 localStorage.setItem(draft,JSON.stringify({wb,si}));
 const root=document.body.appendChild(document.createElement('main'));await mountSheets(root,null);
 const tab=(i:number)=>root.querySelector<HTMLButtonElement>('#tabs [data-i="'+i+'"]')!;
 const read=():{wb:Workbook;si:number}=>{window.dispatchEvent(new Event('pagehide'));return JSON.parse(localStorage.getItem(draft)!);};
 const press=(key:string,ctrlKey=false)=>{const event=new KeyboardEvent('keydown',{key,ctrlKey,bubbles:true,cancelable:true});root.querySelector('#gridwrap')!.dispatchEvent(event);expect(event.defaultPrevented).toBe(true);};
 const menu=(i:number)=>tab(i).dispatchEvent(new MouseEvent('contextmenu',{bubbles:true,cancelable:true,button:2,clientX:40,clientY:50}));
 const choose=(label:string)=>{const button=Array.from(document.querySelectorAll<HTMLButtonElement>('.ctxmenu button')).find(b=>b.textContent?.trim().endsWith(label));expect(button,label).toBeTruthy();button!.click();};
 return {root,tab,read,press,menu,choose};
}
function book():Workbook{
 const sheets=['A','B','C','D','E'].map(newSheet);
 sheets[1].visibility='hidden';sheets[2].visibility='veryHidden';
 return {sheets};
}
it('Ctrl+PageUp/Down switches only between visible sheet tabs, while bare PageDown remains grid navigation',async()=>{
 const wb=book();
 expect(adjacentVisibleSheetIndex(wb.sheets,0,1)).toBe(3);
 expect(adjacentVisibleSheetIndex(wb.sheets,3,-1)).toBe(0);
 expect(adjacentVisibleSheetIndex(wb.sheets,4,1)).toBe(-1);
 const {root,press,read,tab}=await mount(wb);
 press('PageDown',true);expect(read().si).toBe(3);expect(tab(3).getAttribute('aria-current')).toBe('true');
 press('PageDown',true);expect(read().si).toBe(4);
 press('PageDown',true);expect(read().si).toBe(4);
 press('PageUp',true);expect(read().si).toBe(3);
 press('PageUp',true);expect(read().si).toBe(0);
 press('PageDown');expect(read().si).toBe(0);
 expect(root.querySelector<HTMLInputElement>('#cellname')!.value).toBe('A21');
 expect(read().wb.sheets.map(s=>s.visibility)).toEqual([undefined,'hidden','veryHidden',undefined,undefined]);
});
it('hiding the active tab chooses its nearest visible neighbor rather than the first visible sheet',async()=>{
 const wb=book();delete wb.sheets[2].visibility;
 expect(nearestVisibleSheetIndex(wb.sheets,4)).toBe(4);
 const {menu,choose,read,tab}=await mount(wb,3);
 menu(3);choose('Ukryj arkusz');
 expect(read().si).toBe(2);expect(tab(3)).toBeNull();expect(tab(2).getAttribute('aria-current')).toBe('true');
});
it('deleting an active sheet beside hidden tabs keeps the nearest visible neighbor selected',async()=>{
 const wb=book();
 const {menu,choose,read}=await mount(wb,3);
 menu(3);choose('Usuń arkusz');
 const result=read();expect(result.wb.sheets.map(s=>s.name)).toEqual(['A','B','C','E']);
 expect(result.wb.sheets[result.si].name).toBe('E');
});
