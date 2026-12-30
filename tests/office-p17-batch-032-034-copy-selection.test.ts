// @vitest-environment jsdom
import {afterEach,expect,it,vi} from 'vitest';
import {newSheet,type Workbook} from '../src/sheets/model';
import {copyWorkbookSheets} from '../src/sheets/copyWorkbook';
import {exportXlsx} from '../src/sheets/xlsx';
import {mountSheets} from '../src/sheets/sheetapp';
import {Evaluator} from '../src/sheets/formula';
const draft='obp.sheets.draft.v1';
afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();localStorage.removeItem(draft);vi.unstubAllGlobals();});
const book=(...names:string[]):Workbook=>({sheets:names.map(newSheet)});
it('P17-032 copies only selected tabs in source order and rejects missing dependencies atomically',()=>{
 const source=book('Data','Other','Sum'),target=book('Data');
 source.sheets[0].cells['0,0']={v:7};source.sheets[2].cells['0,0']={f:'Data!A1+2'};
 const initial=JSON.stringify([source,target]);
 const copies=copyWorkbookSheets(source,target,[2,0]);
 expect(copies.map(s=>s.name)).toEqual(['Data (2)','Sum']);
 expect(new Evaluator({sheets:[...target.sheets,...copies]}).value(2,0,0)).toBe(9);
 expect(()=>copyWorkbookSheets(source,target,[2])).toThrow();
 expect(()=>copyWorkbookSheets(source,target,[0,0])).toThrow();
 expect(()=>copyWorkbookSheets(source,target,[])).toThrow();
 expect(()=>copyWorkbookSheets(source,target,[3])).toThrow();
 expect(JSON.stringify([source,target])).toBe(initial);
});
it('P17-034 allows explicit hidden-only copying without exposing hidden tabs or breaking all-hidden guard',()=>{
 const source=book('Visible','Hidden','VeryHidden'),target=book('Data');
 source.sheets[1].visibility='hidden';source.sheets[2].visibility='veryHidden';
 source.sheets[1].cells['0,0']={v:8};
 const copies=copyWorkbookSheets(source,target,[1,2]);
 expect(copies.map(s=>s.visibility)).toEqual(['hidden','veryHidden']);
 expect(copies[0].cells['0,0'].v).toBe(8);
 target.sheets[0].visibility='hidden';
 expect(()=>copyWorkbookSheets(source,target,[1])).toThrow();
 expect(()=>copyWorkbookSheets({sheets:[source.sheets[1]]},book('Data'))).toThrow();
});
async function openSelection(source:Workbook){
 vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
 localStorage.setItem(draft,JSON.stringify({wb:book('Data','Last'),si:0}));
 const root=document.body.appendChild(document.createElement('main'));await mountSheets(root,null);
 const tab=root.querySelector<HTMLButtonElement>('#tabs [data-i="0"]')!;
 tab.dispatchEvent(new MouseEvent('contextmenu',{bubbles:true,cancelable:true,button:2,clientX:40,clientY:50}));
 const button=Array.from(document.querySelectorAll<HTMLButtonElement>('.ctxmenu button')).find(b=>b.textContent?.trim().endsWith('Kopiuj wybrane arkusze z pliku…'));
 expect(button).toBeTruthy();
 const input=root.querySelector<HTMLInputElement>('#copyselectedbookinput')!;
 const pick=vi.spyOn(input,'click').mockImplementation(()=>{});button!.click();expect(pick).toHaveBeenCalledOnce();
 const bytes=await exportXlsx(source);const file=new File([new Uint8Array(bytes)],'copy.xlsx');
 Object.defineProperty(file,'arrayBuffer',{value:async()=>new Uint8Array(bytes).buffer});
 Object.defineProperty(input,'files',{configurable:true,value:[file]});input.dispatchEvent(new Event('change'));
 await vi.waitFor(()=>expect(root.querySelector('.modal-bg form')).toBeTruthy());
 const form=root.querySelector<HTMLFormElement>('.modal-bg form')!;
 const select=(i:number,index:number)=>{(form.elements.namedItem('f'+i) as HTMLSelectElement).selectedIndex=index;};
 const submit=()=>form.dispatchEvent(new Event('submit',{bubbles:true,cancelable:true}));
 const read=():{wb:Workbook;si:number}=>{window.dispatchEvent(new Event('pagehide'));return JSON.parse(localStorage.getItem(draft)!);};
 return {root,select,submit,read};
}
it('P17-032/P17-033 UI selects tabs and inserts after active as a single undoable edit',async()=>{
 const x=await openSelection(book('First','Skip','Third'));
 x.select(1,1);x.select(3,1);x.submit();
 await vi.waitFor(()=>expect(x.read().wb.sheets.map(s=>s.name)).toEqual(['Data','First','Third','Last']));
 expect(x.read().si).toBe(1);
 x.root.querySelector<HTMLButtonElement>('#undo')!.click();expect(x.read().wb.sheets.map(s=>s.name)).toEqual(['Data','Last']);
 x.root.querySelector<HTMLButtonElement>('#redo')!.click();expect(x.read().wb.sheets.map(s=>s.name)).toEqual(['Data','First','Third','Last']);
});
it('P17-034 UI keeps the destination active when only hidden tabs are copied',async()=>{
 const source=book('Visible','Hidden');source.sheets[1].visibility='hidden';
 const x=await openSelection(source);x.select(0,1);x.submit();
 await vi.waitFor(()=>expect(x.read().wb.sheets.map(s=>s.name)).toEqual(['Data','Last','Hidden']));
 expect(x.read().si).toBe(0);
 expect(x.read().wb.sheets[2].visibility).toBe('hidden');
 expect(x.root.querySelectorAll('#tabs [data-i]')).toHaveLength(2);
});
