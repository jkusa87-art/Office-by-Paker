// @vitest-environment jsdom
import {afterEach,expect,it,vi} from 'vitest';
import {newSheet,type Workbook} from '../src/sheets/model';
import {mountSheets} from '../src/sheets/sheetapp';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';
import {newDeck,resizeDeckCanvas} from '../src/slides/model';
const draft='obp.sheets.draft.v1';
afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();localStorage.removeItem(draft);vi.unstubAllGlobals();});
async function mount(){
 vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
 const wb:Workbook={sheets:['A','B','C'].map(newSheet)};
 wb.sheets[2].tabColor='#445566';
 localStorage.setItem(draft,JSON.stringify({wb,si:0}));
 const root=document.body.appendChild(document.createElement('main'));await mountSheets(root,null);
 const tab=(i:number)=>root.querySelector<HTMLButtonElement>('#tabs [data-i="'+i+'"]')!;
 const group=()=>tab(1).dispatchEvent(new MouseEvent('click',{bubbles:true,ctrlKey:true}));
 const menu=()=>tab(0).dispatchEvent(new MouseEvent('contextmenu',{bubbles:true,cancelable:true,button:2,clientX:40,clientY:50}));
 const choose=(label:string)=>{const b=Array.from(document.querySelectorAll<HTMLButtonElement>('.ctxmenu button')).find(b=>b.textContent?.trim().endsWith(label));expect(b,label).toBeTruthy();b!.click();};
 const read=():Workbook=>{window.dispatchEvent(new Event('pagehide'));return JSON.parse(localStorage.getItem(draft)!).wb;};
 const press=(id:string)=>root.querySelector<HTMLButtonElement>('#'+id)!.click();
 return {root,group,menu,choose,read,press};
}
it('P11-036: set a single tab color on selected sheets atomically, retaining unselected color and undo/redo',async()=>{
 const x=await mount();x.group();x.menu();x.choose('Kolor zakładki… (2)');
 const field=x.root.querySelector<HTMLInputElement>('.modal [name=f0]')!;expect(field).toBeTruthy();field.value='#123abc';
 x.root.querySelector<HTMLButtonElement>('.modal .primary')!.click();
 await vi.waitFor(()=>expect(x.read().sheets.map(s=>s.tabColor)).toEqual(['#123ABC','#123ABC','#445566']));
 x.press('undo');expect(x.read().sheets.map(s=>s.tabColor)).toEqual([undefined,undefined,'#445566']);
 x.press('redo');expect(x.read().sheets[1].tabColor).toBe('#123ABC');
});
it('P11-037: protect and unprotect selected worksheets as a group, without changing others, preserving protection in XLSX and ODS',async()=>{
 const x=await mount();x.group();x.menu();x.choose('Chroń arkusz (2)');
 const locked=x.read();expect(locked.sheets.map(s=>!!s.protect)).toEqual([true,true,false]);
 for(const [save,open] of [[exportXlsx,importXlsx],[exportOds,importOds]] as const)expect((await open(await save(locked))).sheets.map(s=>!!s.protect)).toEqual([true,true,false]);
 x.press('undo');expect(x.read().sheets.every(s=>!s.protect)).toBe(true);
 x.press('redo');x.group();x.menu();x.choose('Odblokuj arkusz (2)');expect(x.read().sheets.every(s=>!s.protect)).toBe(true);
});
it('P11-038: resize entire presentation refuses nonfinite scaled style or endpoint without mutating any slide or master',()=>{
 const d=newDeck();d.master={els:[{id:'m',type:'text',x:10,y:20,w:100,h:50,paras:[{runs:[{t:'A',size:Number.MAX_VALUE}]}]}]};
 const before=JSON.stringify(d);expect(resizeDeckCanvas(d,1920,1080)).toBe(false);expect(JSON.stringify(d)).toBe(before);
 d.master.els[0].paras![0].runs[0].size=20;d.master.els[0].lineW=2;
 expect(resizeDeckCanvas(d,1920,1080)).toBe(true);
 expect(d.master.els[0].paras![0].runs[0].size).toBe(40);expect(d.master.els[0].lineW).toBe(4);
});
