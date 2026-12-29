// @vitest-environment jsdom
import {afterEach,expect,it,vi} from 'vitest';
import {newSheet,newWorkbook,validTabColor,type Workbook} from '../src/sheets/model';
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
for(const [name,save,open] of [['XLSX',exportXlsx,importXlsx],['ODS',exportOds,importOds]] as const){
  it(name+' preserves explicit tab colors, hidden state and uncolored sheets',async()=>{
    const book=newWorkbook();book.sheets[0].tabColor='#12ab34';
    book.sheets.push({...newSheet('Hidden'),visibility:'hidden',tabColor:'#F00ACC'},newSheet('Plain'));
    const bytes=await save(book);const back=await open(bytes);
    expect(back.sheets.map(s=>s.tabColor)).toEqual(['#12AB34','#F00ACC',undefined]);
    expect(back.sheets.map(s=>s.visibility)).toEqual([undefined,'hidden',undefined]);
    delete back.sheets[0].tabColor;
    expect((await open(await save(back))).sheets[0].tabColor).toBeUndefined();
  });
  it(name+' does not serialize malformed tab color metadata',async()=>{
    const book=newWorkbook();book.sheets[0].tabColor='#f00" broken="yes';
    expect((await open(await save(book))).sheets[0].tabColor).toBeUndefined();
    expect(validTabColor(book.sheets[0].tabColor)).toBe(false);
  });
}
it('ODS reads legacy LibreOffice tab colors from style inheritance',async()=>{
  const book=newWorkbook();book.sheets[0].tabColor='#123456';
  const zip=await JSZip.loadAsync(await exportOds(book));
  const xml=(await zip.file('content.xml')!.async('string')).replace('table:tab-color="#123456"','xmlns:loext="urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0" loext:tab-color="#123456"');
  zip.file('content.xml',xml);
  expect((await importOds(await zip.generateAsync({type:'uint8array'}))).sheets[0].tabColor).toBe('#123456');
});
it('PPM colors the clicked inactive tab, supports undo/redo and clear, and respects protection',async()=>{
 const {menu,choose,submit,read,click,tab,entries}=await mount();
 menu(1);choose('Kolor zakładki…');await submit('#12ab34');
 expect(read().si).toBe(0);
 expect(read().wb.sheets.map(s=>s.tabColor)).toEqual([undefined,'#12AB34',undefined]);
 expect(tab(1).style.boxShadow).not.toBe('');
 click('undo');expect(read().wb.sheets[1].tabColor).toBeUndefined();expect(tab(1).style.boxShadow).toBe('');
 click('redo');expect(read().wb.sheets[1].tabColor).toBe('#12AB34');
 menu(1);choose('Usuń kolor zakładki');expect(read().wb.sheets[1].tabColor).toBeUndefined();
 click('undo');expect(read().wb.sheets[1].tabColor).toBe('#12AB34');
 menu(1);choose('Chroń arkusz');menu(1);
 expect(entries().some(b=>b.textContent?.trim().endsWith('Kolor zakładki…'))).toBe(false);
 expect(entries().some(b=>b.textContent?.trim().endsWith('Usuń kolor zakładki'))).toBe(false);
});
