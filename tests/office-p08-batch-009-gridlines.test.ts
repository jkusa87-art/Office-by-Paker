// @vitest-environment jsdom
import {afterEach,expect,it,vi} from 'vitest';
import {newSheet,type Workbook} from '../src/sheets/model';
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
it('P08-009 toggles gridlines for the clicked sheet, preserves explicit borders and undo/redo',async()=>{
 const wb=workbook();wb.sheets[1].protect=true;wb.sheets[1].cells['0,0'].s={bd:'br',bc:'#123456'};
 const {root,menu,choose,tab,read,click}=await mount(wb);
 const grid=()=>root.querySelector('#grid')!;
 menu(1);choose('Ukryj linie siatki');
 expect(read().si).toBe(0);
 expect(read().wb.sheets.map(s=>s.showGridLines)).toEqual([undefined,false,undefined]);
 expect(grid().classList.contains('no-grid-lines')).toBe(false);
 tab(1).click();expect(grid().classList.contains('no-grid-lines')).toBe(true);
 expect(root.querySelector<HTMLElement>('td[data-r="0"][data-c="0"]')!.style.borderRight).toContain('rgb(18, 52, 86)');
 expect(read().wb.sheets[1].cells['0,0'].v).toBe(12);
 click('undo');expect(grid().classList.contains('no-grid-lines')).toBe(false);
 click('redo');expect(grid().classList.contains('no-grid-lines')).toBe(true);
 menu(1);choose('Pokaż linie siatki');
 expect(read().wb.sheets[1].showGridLines).toBeUndefined();
 expect(grid().classList.contains('no-grid-lines')).toBe(false);
});
it('P08-009 preserves per-sheet hidden gridlines when reopening XLSX and ODS',async()=>{
 const wb=workbook();wb.sheets[1].showGridLines=false;wb.sheets[1].freeze={rows:2,cols:1};
 const xlsx=await exportXlsx(wb);
 const xxml=await (await JSZip.loadAsync(xlsx)).file('xl/worksheets/sheet2.xml')!.async('string');
 expect(xxml).toContain('showGridLines="0"');
 const ods=await exportOds(wb);
 const oxml=await (await JSZip.loadAsync(ods)).file('settings.xml')!.async('string');
 expect(oxml).toContain('config:name="ShowGrid" config:type="boolean">false');
 for(const back of [await importXlsx(xlsx),await importOds(ods)]){
  expect(back.sheets.map(s=>s.showGridLines??true)).toEqual([true,false,true]);
  expect(back.sheets[1].freeze).toEqual({rows:2,cols:1});
  expect(back.sheets[1].cells['0,0'].v).toBe(12);
 }
});
