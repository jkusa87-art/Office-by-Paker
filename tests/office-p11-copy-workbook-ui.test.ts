// @vitest-environment jsdom
import {afterEach,expect,it,vi} from 'vitest';
import {newSheet,type Workbook} from '../src/sheets/model';
import {exportXlsx} from '../src/sheets/xlsx';
import {mountSheets} from '../src/sheets/sheetapp';
import {Evaluator} from '../src/sheets/formula';
const draft='obp.sheets.draft.v1';
afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();localStorage.removeItem(draft);vi.unstubAllGlobals();});
async function mount(){
 vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
 const wb:Workbook={sheets:[newSheet('Data')]};wb.sheets[0].cells['0,0']={v:90};
 localStorage.setItem(draft,JSON.stringify({wb,si:0}));
 const root=document.body.appendChild(document.createElement('main'));await mountSheets(root,null);
 const read=():{wb:Workbook;si:number}=>{window.dispatchEvent(new Event('pagehide'));return JSON.parse(localStorage.getItem(draft)!);};
 const tab=root.querySelector<HTMLButtonElement>('#tabs [data-i="0"]')!;
 tab.dispatchEvent(new MouseEvent('contextmenu',{bubbles:true,cancelable:true,button:2,clientX:40,clientY:50}));
 const button=Array.from(document.querySelectorAll<HTMLButtonElement>('.ctxmenu button')).find(b=>b.textContent?.trim().endsWith('Kopiuj arkusze z pliku…'));
 expect(button).toBeTruthy();
 const input=root.querySelector<HTMLInputElement>('#copybookinput')!;
 const pick=vi.spyOn(input,'click').mockImplementation(()=>{});
 button!.click();expect(pick).toHaveBeenCalledOnce();
 const choose=(file:File)=>{Object.defineProperty(input,'files',{configurable:true,value:[file]});input.dispatchEvent(new Event('change'));};
 const press=(id:string)=>root.querySelector<HTMLButtonElement>('#'+id)!.click();
 return {root,read,choose,press};
}
it('P11-033 UI: selecting a workbook appends copied sheets atomically and supports undo/redo',async()=>{
 const x=await mount();const source:Workbook={sheets:[newSheet('Data'),newSheet('Sum')]};
 source.sheets[0].cells['0,0']={v:7};source.sheets[1].cells['0,0']={f:'Data!A1+2'};
 const bytes=await exportXlsx(source);
 const file=new File([new Uint8Array(bytes)],'copy.xlsx');
 Object.defineProperty(file,'arrayBuffer',{value:async()=>new Uint8Array(bytes).buffer});
 x.choose(file);
 await vi.waitFor(()=>expect(x.root.querySelectorAll('#tabs [data-i]')).toHaveLength(3));
 const state=x.read();expect(state.wb.sheets.map(s=>s.name)).toEqual(['Data','Data (2)','Sum']);
 expect(state.si).toBe(1);expect(new Evaluator(state.wb).value(2,0,0)).toBe(9);
 expect(state.wb.sheets[0].cells['0,0'].v).toBe(90);
 x.press('undo');expect(x.read().wb.sheets).toHaveLength(1);
 x.press('redo');expect(new Evaluator(x.read().wb).value(2,0,0)).toBe(9);
});
