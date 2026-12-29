// @vitest-environment jsdom
import {afterEach,expect,it,vi} from 'vitest';
import {newSheet,type Workbook,MAX_COLS} from '../src/sheets/model';
import {mountSheets} from '../src/sheets/sheetapp';
import {Evaluator} from '../src/sheets/formula';
import {importXlsx,exportXlsx} from '../src/sheets/xlsx';
import {importOds,exportOds} from '../src/sheets/ods';

const draft='obp.sheets.draft.v1';
afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();localStorage.removeItem(draft);vi.restoreAllMocks();vi.unstubAllGlobals();});
function sample():Workbook{
 const sh=newSheet('Data'),other=newSheet('Other');
 sh.cells={'0,0':{v:10},'1,0':{v:20,note:'keep',s:{b:true}},'2,0':{v:30},'2,1':{f:'A3*2'},'2,3':{v:99},'3,0':{v:40},'0,3':{v:50}};
 other.cells={'0,0':{f:'Data!A3'}};
 return {sheets:[sh,other],names:[{name:'Sales',ref:'Data!A3'}]};
}
async function mount(wb=sample()){
 vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
 localStorage.setItem(draft,JSON.stringify({wb}));
 const root=document.body.appendChild(document.createElement('main'));await mountSheets(root,null);
 const head=(axis:'row'|'col',i:number)=>root.querySelector<HTMLElement>('[data-'+(axis==='row'?'rh':'ch')+'="'+i+'"]')!;
 const read=():Workbook=>{window.dispatchEvent(new Event('pagehide'));return JSON.parse(localStorage.getItem(draft)!).wb;};
 const menu=(axis:'row'|'col',i:number)=>{const event=new MouseEvent('contextmenu',{bubbles:true,cancelable:true,button:2,clientX:40,clientY:50});const h=head(axis,i);expect(h).toBeTruthy();h.dispatchEvent(event);expect(event.defaultPrevented).toBe(true);};
 const entries=()=>Array.from(document.querySelectorAll<HTMLButtonElement>('.ctxmenu button'));
 const choose=(label:string)=>{const button=entries().find(b=>b.textContent?.trim().endsWith(label));expect(button,label).toBeTruthy();button!.click();};
 const click=(id:string)=>root.querySelector<HTMLButtonElement>('#'+id)!.click();
 const size=async(v:string)=>{const input=root.querySelector<HTMLInputElement>('.modal [name=f0]')!;input.value=v;root.querySelector<HTMLButtonElement>('.modal .primary')!.click();await Promise.resolve();};
 return {root,head,menu,entries,choose,read,click,size};
}
it('HOTFIX-006 right-click row header inserts below and deletes exactly the targeted complete row; references and undo survive',async()=>{
 const {menu,choose,read,click}=await mount();
 menu('row',1);choose('Wstaw wiersz poniżej');
 let b=read();expect(b.sheets[0].cells['2,0']).toBeUndefined();expect(b.sheets[0].cells['3,0']?.v).toBe(30);
 expect(b.sheets[0].cells['3,3']?.v).toBe(99);expect(b.sheets[0].cells['3,1']?.f).toBe('A4*2');
 expect(b.sheets[1].cells['0,0']?.f).toBe('Data!A4');expect(b.names![0].ref).toBe('Data!A4');
 menu('row',3);choose('Usuń wiersz');b=read();expect(b.sheets[0].cells['3,0']?.v).toBe(40);
 expect(b.sheets[1].cells['0,0']?.f).toBe('#REF!');click('undo');
 expect(read().sheets[0].cells['3,3']?.v).toBe(99);
});
it('HOTFIX-006 right-click column header inserts right/left and deletes a whole column across all rows; preserve multi-row header selection',async()=>{
 const {head,menu,choose,read,click}=await mount();
 menu('col',0);choose('Wstaw kolumnę z prawej');
 expect(read().sheets[0].cells['2,2']?.f).toBe('A3*2');expect(read().sheets[0].cells['2,4']?.v).toBe(99);
 menu('col',4);choose('Usuń kolumnę');expect(read().sheets[0].cells['2,4']).toBeUndefined();expect(read().sheets[0].cells['0,4']).toBeUndefined();
 click('undo');click('undo');
 head('row',1).dispatchEvent(new MouseEvent('mousedown',{bubbles:true,button:0}));
 head('row',2).dispatchEvent(new MouseEvent('mousedown',{bubbles:true,button:0,shiftKey:true}));
 menu('row',2);choose('Wstaw wiersz powyżej');
 expect(read().sheets[0].cells['1,0']).toBeUndefined();expect(read().sheets[0].cells['2,0']).toBeUndefined();
 expect(read().sheets[0].cells['3,0']?.v).toBe(20);expect(read().sheets[0].cells['4,0']?.v).toBe(30);
});
it('HOTFIX-007 numeric row height and column width affect requested axes, undo, reject invalid sizes, and survive XLSX/ODS',async()=>{
 const {menu,choose,size,read,click}=await mount();
 menu('row',2);choose('Wysokość wiersza…');await size('42');expect(read().sheets[0].rowH).toEqual({2:42});
 menu('col',1);choose('Szerokość kolumny…');await size('180');expect(read().sheets[0].colW).toEqual({1:180});
 menu('col',1);choose('Szerokość kolumny…');await size('-1');expect(read().sheets[0].colW).toEqual({1:180});
 const b=read();
 for(const copy of [await importXlsx(await exportXlsx(b)),await importOds(await exportOds(b))]){
  expect(copy.sheets[0].rowH?.[2]).toBeCloseTo(42,0);expect(copy.sheets[0].colW[1]).toBeCloseTo(180,0);
 }
 click('undo');expect(read().sheets[0].colW).toEqual({});
});
it('HOTFIX-007 automatic row/column sizing uses content and is undoable rather than modifying values',async()=>{
 const book=sample();book.sheets[0].cells['1,0']={v:'first line\nsecond line\nthird line',s:{size:18}};
 vi.spyOn(HTMLCanvasElement.prototype,'getContext').mockReturnValue({font:'',measureText:(str:string)=>({width:str.length*12})} as unknown as CanvasRenderingContext2D);
 const {menu,choose,read,click}=await mount(book);
 menu('row',1);choose('Optymalna wysokość wiersza');expect(read().sheets[0].rowH![1]).toBeGreaterThan(50);
 menu('col',0);choose('Optymalna szerokość kolumny');expect(read().sheets[0].colW[0]).toBeGreaterThan(120);
 expect(read().sheets[0].cells['1,0']).toEqual(book.sheets[0].cells['1,0']);
 click('undo');expect(read().sheets[0].colW).toEqual({});
});
it('HOTFIX-008 hide/reveal adjacent rows and columns without clearing other hidden axes; clear only the clicked axis incl. distant cells, preserve notes/format',async()=>{
 const book=sample();book.sheets[0].hidden={8:true};book.sheets[0].hiddenCols={5:true};book.sheets[0].cells['1,'+(MAX_COLS-1)]={v:'far'};
 const {menu,choose,head,read,click}=await mount(book);
 menu('row',1);choose('Ukryj wiersze');expect(head('row',1)).toBeNull();
 menu('row',2);choose('Pokaż wiersze');expect(read().sheets[0].hidden).toEqual({8:true});
 menu('col',1);choose('Ukryj kolumny');expect(read().sheets[0].hiddenCols).toEqual({1:true,5:true});
 menu('col',2);choose('Pokaż kolumny');expect(read().sheets[0].hiddenCols).toEqual({5:true});
 menu('row',1);choose('Wyczyść zawartość');
 expect(read().sheets[0].cells['1,0']).toEqual({note:'keep',s:{b:true}});
 expect(read().sheets[0].cells['1,'+(MAX_COLS-1)]).toBeUndefined();
 expect(read().sheets[0].cells['2,0']?.v).toBe(30);
 click('undo');expect(read().sheets[0].cells['1,'+(MAX_COLS-1)]?.v).toBe('far');
});
it('HOTFIX-008 protected sheet does not expose destructive header commands; clicking table wizard via header opens existing safe wizard',async()=>{
 const protectedBook=sample();protectedBook.sheets[0].protect=true;
 const {menu,entries}=await mount(protectedBook);
 menu('row',1);expect(entries().map(b=>b.textContent?.trim()).some(t=>t?.endsWith('Usuń wiersz'))).toBe(false);
 expect(entries().some(b=>b.textContent?.trim().endsWith('Kopiuj'))).toBe(true);
 window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();localStorage.removeItem(draft);
 const {root,menu:open,choose,read}=await mount();
 open('row',1);choose('Kreator tabeli…');
 expect(root.querySelector('#t-pre')).toBeTruthy();expect(new Evaluator(read()).value(0,1,0)).toBe(20);
});
