// @vitest-environment jsdom
import {afterEach,expect,it,vi} from 'vitest';
import {newSheet,type Workbook} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {mountSheets} from '../src/sheets/sheetapp';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';
import JSZip from 'jszip';

const draft='obp.sheets.draft.v1';
afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();localStorage.removeItem(draft);vi.unstubAllGlobals();});
function workbook():Workbook{
 const a=newSheet('Arkusz1'),b=newSheet('Arkusz2'),c=newSheet('Arkusz3');
 a.cells={'0,0':{v:4},'1,0':{f:'Arkusz2!A1+1'}};
 b.cells={'0,0':{v:12,s:{b:true},note:'notatka'},'1,0':{f:'A1*2'}};
 b.colW[0]=170;b.merges=[{r1:2,c1:1,r2:2,c2:2}];
 return {sheets:[a,b,c],names:[{name:'Sales',ref:'Arkusz2!A1'}]};
}
async function mount(wb=workbook(),si=0){
 vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
 vi.stubGlobal('confirm',vi.fn(()=>true));
 localStorage.setItem(draft,JSON.stringify({wb,si}));
 const root=document.body.appendChild(document.createElement('main'));await mountSheets(root,null);
 const tab=(i:number)=>root.querySelector<HTMLButtonElement>('#tabs [data-i="'+i+'"]')!;
 const read=():{wb:Workbook;si:number}=>{window.dispatchEvent(new Event('pagehide'));return JSON.parse(localStorage.getItem(draft)!);};
 const menu=(i:number)=>{const event=new MouseEvent('contextmenu',{bubbles:true,cancelable:true,button:2,clientX:40,clientY:50});tab(i).dispatchEvent(event);expect(event.defaultPrevented).toBe(true);};
 const entries=()=>Array.from(document.querySelectorAll<HTMLButtonElement>('.ctxmenu button'));
 const choose=(label:string)=>{const button=entries().find(b=>b.textContent?.trim().endsWith(label));expect(button,label).toBeTruthy();button!.click();};
 const submit=async(name:string)=>{const field=root.querySelector<HTMLInputElement|HTMLSelectElement>('.modal [name=f0]')!;expect(field).toBeTruthy();field.value=name;root.querySelector<HTMLButtonElement>('.modal .primary')!.click();await Promise.resolve();};
 const click=(id:string)=>root.querySelector<HTMLButtonElement>('#'+id)!.click();
 return {root,tab,read,menu,entries,choose,submit,click};
}
it('HOTFIX-001 right-click inactive tab renames only that sheet; formulas and defined names track the rename; undo also restores them',async()=>{
 const {menu,choose,submit,read,click}=await mount();
 menu(1);choose('Zmień nazwę');await submit("Koszty grudzień");
 const renamed=read();
 expect(renamed.si).toBe(0);
 expect(renamed.wb.sheets.map(s=>s.name)).toEqual(['Arkusz1','Koszty grudzień','Arkusz3']);
 expect(renamed.wb.sheets[0].cells['1,0'].f).toBe("'Koszty grudzień'!A1+1");
 expect(renamed.wb.names![0].ref).toBe("'Koszty grudzień'!A1");
 expect(new Evaluator(renamed.wb).value(0,1,0)).toBe(13);
 click('undo');expect(read().wb.sheets[1].name).toBe('Arkusz2');click('redo');expect(read().wb.sheets[1].name).toBe('Koszty grudzień');
});
it('HOTFIX-001 rejects duplicate and forbidden names; real first click preserves tab for double-click',async()=>{
 const {menu,choose,submit,read,tab}=await mount();
 for(const name of ['arkusz1','A/B',"'abc","History"]){
  menu(1);choose('Zmień nazwę');await submit(name);expect(read().wb.sheets[1].name).toBe('Arkusz2');
 }
 menu(1);choose('Zmień nazwę');await submit('A'.repeat(30)+'😀');expect(read().wb.sheets[1].name).toBe('A'.repeat(30));
 const b=tab(1);b.click();expect(tab(1)).toBe(b);
 b.dispatchEvent(new MouseEvent('dblclick',{bubbles:true}));await submit('Faktury');
 expect(read().wb.sheets[1].name).toBe('Faktury');
});
it('HOTFIX-001 right-click deletion affects clicked sheet, invalidates references, supports cancellation and undo; final visible sheet cannot be deleted',async()=>{
 const {menu,choose,read,click,entries}=await mount();
 vi.mocked(confirm).mockReturnValueOnce(false);menu(1);choose('Usuń arkusz');expect(read().wb.sheets).toHaveLength(3);
 menu(1);choose('Usuń arkusz');
 expect(read().wb.sheets.map(s=>s.name)).toEqual(['Arkusz1','Arkusz3']);expect(read().wb.sheets[0].cells['1,0'].f).toBe('#REF!+1');
 expect(read().wb.names![0].ref).toBe('#REF!');
 click('undo');expect(read().wb.sheets).toHaveLength(3);
 menu(2);choose('Usuń arkusz');menu(1);choose('Usuń arkusz');
 menu(0);expect(entries().some(b=>b.textContent?.trim().endsWith('Usuń arkusz'))).toBe(false);
});
it('HOTFIX-002 duplicate keeps cells, formatting, notes, merges and independent local formulas; new tab inserted after the targeted tab',async()=>{
 const {menu,choose,read,click}=await mount();menu(1);choose('Powiel arkusz');
 const result=read();expect(result.wb.sheets.map(s=>s.name)).toEqual(['Arkusz1','Arkusz2','Arkusz2 (2)','Arkusz3']);
 expect(result.wb.sheets[2].cells).toEqual(result.wb.sheets[1].cells);
 expect(result.wb.sheets[2].colW).toEqual({0:170});expect(result.wb.sheets[2].merges).toEqual(result.wb.sheets[1].merges);
 expect(new Evaluator(result.wb).value(2,1,0)).toBe(24);
 click('undo');expect(read().wb.sheets).toHaveLength(3);
 menu(0);choose('Nowy arkusz');expect(read().wb.sheets.map(s=>s.name)).toEqual(['Arkusz1','Arkusz4','Arkusz2','Arkusz3']);
});
it('HOTFIX-003 move inactive tabs within workbook keeps active sheet and named references, including after XLSX/ODS export',async()=>{
 const {menu,choose,read,click}=await mount();
 menu(2);choose('Przenieś w lewo');
 const result=read();expect(result.wb.sheets.map(s=>s.name)).toEqual(['Arkusz1','Arkusz3','Arkusz2']);
 expect(result.wb.sheets[result.si].name).toBe('Arkusz1');
 expect(new Evaluator(result.wb).value(0,1,0)).toBe(13);
 for(const copy of [await importXlsx(await exportXlsx(result.wb)),await importOds(await exportOds(result.wb))]) {
  expect(copy.sheets.map(s=>s.name)).toEqual(['Arkusz1','Arkusz3','Arkusz2']);expect(new Evaluator(copy).value(0,1,0)).toBe(13);
 }
 click('undo');expect(read().wb.sheets.map(s=>s.name)).toEqual(['Arkusz1','Arkusz2','Arkusz3']);
});
it('HOTFIX-004 hide and reveal through menus, references survive, last visible sheet protected, veryHidden not exposed by normal reveal',async()=>{
 const wb=workbook();wb.sheets[2].visibility='veryHidden';
 const {menu,choose,read,submit,tab,entries,root}=await mount(wb);
 expect(tab(2)).toBeNull();menu(0);choose('Ukryj arkusz');
 const hidden=read();expect(hidden.si).toBe(1);expect(tab(0)).toBeNull();
 expect(hidden.wb.sheets[0].visibility).toBe('hidden');
 expect(new Evaluator(hidden.wb).value(0,1,0)).toBe(13);
 menu(1);expect(entries().some(b=>b.textContent?.trim().endsWith('Ukryj arkusz'))).toBe(false);
 expect(entries().some(b=>b.textContent?.trim().endsWith('Usuń arkusz'))).toBe(false);
 const bytes=await exportXlsx(hidden.wb),xml=await (await JSZip.loadAsync(bytes)).file('xl/workbook.xml')!.async('string');
 expect(xml).toContain('activeTab="1"');
 expect((await importXlsx(bytes)).sheets[0].visibility).toBe('hidden');
 expect((await importOds(await exportOds(hidden.wb))).sheets[0].visibility).toBe('hidden');
 choose('Pokaż arkusz…');expect(Array.from(root.querySelectorAll('.modal option')).map(n=>n.textContent)).toEqual(['Arkusz1']);
 await submit('Arkusz1');expect(tab(0)).toBeTruthy();expect(read().wb.sheets[0].visibility).toBeUndefined();
});
it('HOTFIX-005 keyboard contextual menu and permanent options button expose protection of the targeted sheet',async()=>{
 const {tab,choose,read,menu,entries,click}=await mount();
 tab(1).dispatchEvent(new KeyboardEvent('keydown',{key:'F10',shiftKey:true,cancelable:true,bubbles:true}));
 choose('Chroń arkusz');expect(read().wb.sheets[1].protect).toBe(true);expect(read().wb.sheets[0].protect).toBeUndefined();
 menu(1);expect(entries().some(b=>b.textContent?.trim().endsWith('Zmień nazwę'))).toBe(false);choose('Odblokuj arkusz');expect(read().wb.sheets[1].protect).toBe(false);
 click('sheetmenu');choose('Zmień nazwę');expect(document.querySelector('.modal')).toBeTruthy();
});
