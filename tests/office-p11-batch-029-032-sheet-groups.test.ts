// @vitest-environment jsdom
import {afterEach,expect,it,vi} from 'vitest';
import {newSheet,type Workbook} from '../src/sheets/model';
import {mountSheets} from '../src/sheets/sheetapp';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';
const draft='obp.sheets.draft.v1';
afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();localStorage.removeItem(draft);vi.unstubAllGlobals();});
async function mount(protectedTab=false){
 vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
 const wb:Workbook={sheets:['A','B','C','D'].map(newSheet)};
 wb.sheets[1].visibility='hidden';
 wb.sheets[0].tabColor='#123456';wb.sheets[2].tabColor='#654321';
 if(protectedTab)wb.sheets[2].protect=true;
 localStorage.setItem(draft,JSON.stringify({wb,si:0}));
 const root=document.body.appendChild(document.createElement('main'));await mountSheets(root,null);
 const tab=(i:number)=>root.querySelector<HTMLButtonElement>('#tabs [data-i="'+i+'"]')!;
 const click=(i:number,mods:MouseEventInit={})=>tab(i).dispatchEvent(new MouseEvent('click',{bubbles:true,cancelable:true,...mods}));
 const selected=()=>Array.from(root.querySelectorAll<HTMLButtonElement>('#tabs [aria-pressed="true"]')).map(b=>Number(b.dataset.i));
 const read=():{wb:Workbook;si:number}=>{window.dispatchEvent(new Event('pagehide'));return JSON.parse(localStorage.getItem(draft)!);};
 const menu=(i:number)=>tab(i).dispatchEvent(new MouseEvent('contextmenu',{bubbles:true,cancelable:true,button:2,clientX:40,clientY:50}));
 const entries=()=>Array.from(document.querySelectorAll<HTMLButtonElement>('.ctxmenu button'));
 const choose=(label:string)=>{const b=entries().find(b=>b.textContent?.trim().endsWith(label));expect(b,label).toBeTruthy();b!.click();};
 const command=(id:string)=>root.querySelector<HTMLButtonElement>('#'+id)!.click();
 return {tab,click,selected,read,menu,entries,choose,command};
}
it('P11-029: Ctrl/Shift select visible sheets explicitly without switching the active cell editor',async()=>{
 const x=await mount();x.click(2,{ctrlKey:true});expect(x.selected()).toEqual([0,2]);expect(x.read().si).toBe(0);
 x.click(2,{ctrlKey:true});expect(x.selected()).toEqual([0]);
 x.click(3,{shiftKey:true});expect(x.selected()).toEqual([0,2,3]);expect(x.tab(1)).toBeNull();
 x.click(2);expect(x.selected()).toEqual([2]);expect(x.read().si).toBe(2);
});
it('P11-030: explicitly hide a group in one undoable operation without hiding all visible or protected tabs',async()=>{
 const x=await mount();x.click(2,{ctrlKey:true});x.menu(0);x.choose('Ukryj arkusz (2)');
 expect(x.read().wb.sheets.map(s=>s.visibility)).toEqual(['hidden','hidden','hidden',undefined]);expect(x.read().si).toBe(3);
 x.command('undo');expect(x.read().wb.sheets.map(s=>s.visibility)).toEqual([undefined,'hidden',undefined,undefined]);
 x.command('redo');expect(x.read().wb.sheets[2].visibility).toBe('hidden');
 x.command('undo');x.click(0);x.click(3,{shiftKey:true});x.menu(0);expect(x.entries().some(b=>b.textContent?.trim().endsWith('Ukryj arkusz (3)'))).toBe(false);
});
it('P11-031: group gridline visibility changes in one undoable action, leaving unselected sheets unchanged',async()=>{
 const x=await mount();x.click(2,{ctrlKey:true});x.menu(0);x.choose('Ukryj linie siatki (2)');
 expect(x.read().wb.sheets.map(s=>s.showGridLines)).toEqual([false,undefined,false,undefined]);
 x.command('undo');expect(x.read().wb.sheets.every(s=>s.showGridLines!==false)).toBe(true);
 x.command('redo');expect(x.read().wb.sheets[2].showGridLines).toBe(false);
 const wb=x.read().wb;expect((await importXlsx(await exportXlsx(wb))).sheets[2].showGridLines).toBe(false);
});
it('P11-032: remove selected tab colors together and preserve unselected values with undo and both formats',async()=>{
 const x=await mount();x.click(2,{ctrlKey:true});x.menu(0);x.choose('Usuń kolor zakładki (2)');expect(x.read().wb.sheets.map(s=>s.tabColor)).toEqual([undefined,undefined,undefined,undefined]);
 x.command('undo');const wb=x.read().wb;expect(wb.sheets[0].tabColor).toBe('#123456');expect(wb.sheets[2].tabColor).toBe('#654321');
 for(const [save,open] of [[exportXlsx,importXlsx],[exportOds,importOds]] as const)expect((await open(await save(wb))).sheets[2].tabColor).toBe('#654321');
 x.command('redo');expect(x.read().wb.sheets[2].tabColor).toBeUndefined();
});
it('protected group excludes color removal and group hide, without blocking view-only gridline changes',async()=>{
 const x=await mount(true);x.click(2,{ctrlKey:true});x.menu(0);
 expect(x.entries().some(b=>b.textContent?.trim().endsWith('Ukryj arkusz (2)'))).toBe(false);
 expect(x.entries().some(b=>b.textContent?.trim().endsWith('Usuń kolor zakładki (2)'))).toBe(false);
 x.choose('Ukryj linie siatki (2)');expect(x.read().wb.sheets[2].protect).toBe(true);
});
