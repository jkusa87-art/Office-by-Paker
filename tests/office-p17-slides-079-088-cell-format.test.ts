import { afterEach, describe, expect, it, vi } from 'vitest';
import JSZip from 'jszip';
import { type Deck, type El, type TableCellStyle, tableCellStyle, tableEdit, tableReorder, tableTrackChange, replaceTableCellStyle, blankSlide, newDeck } from '../src/slides/model';
import { tableDom, mountSlides } from '../src/slides/slideapp';
import { exportPptx, importPptx } from '../src/slides/pptx';
import { exportOdp, importOdp } from '../src/slides/odp';
const style:TableCellStyle={fill:'#f7c064',color:'#003399',size:27.5,font:'Liberation Sans',b:true,i:true,u:true,strike:true,align:'right',anchor:'bottom'};
const makeTable=():El=>({id:'target-table',type:'table',x:10,y:15,w:240,h:120,cells:[['Head1','Head2'],['Cell A','Cell B'],['Third','Row']],hdr:true,fill:'#336699',fs:18,cellStyles:{'0:1':{b:false,fill:'transparent'},'1:0':{...style}}});
const makeDeck=(table=makeTable()):Deck=>({...newDeck(),slides:[{...blankSlide(),els:[table]}]});
async function roundtrip(table:El){const deck=makeDeck(table),ppt=await exportPptx(deck),odp=await exportOdp(deck);return [(await importPptx(ppt)).slides[0].els.find(e=>e.type==='table')!,(await importOdp(odp)).slides[0].els.find(e=>e.type==='table')!];}
const cell=(el:El,r=1,c=0)=>tableDom(el,false).querySelector<HTMLElement>(`[data-r="${r}"][data-c="${c}"]`)!;
afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();localStorage.clear();vi.unstubAllGlobals();});
const fields=[['079','fill'],['080','color'],['081','size'],['082','font'],['083','b'],['084','i'],['085','u'],['086','strike'],['087','align'],['088','anchor']] as const;
describe('P17-079–088 per-cell formatting and native table XML',()=>{
 for(const [id,key] of fields)it(`P17-${id} keeps ${key} separate per cell in the editable table and native PPTX/ODP`,async()=>{
   const t=makeTable(),expected=style[key];expect(tableCellStyle(t,1,0)[key]).toBe(expected);expect(tableCellStyle(t,1,1)[key]).not.toBe(expected);
   for(const native of await roundtrip(t)){
     expect(native.cells).toEqual(t.cells);expect(tableCellStyle(native,1,0)[key]).toBe(expected);expect(tableCellStyle(native,1,1)[key]).not.toBe(expected);
     expect(tableCellStyle(native,0,1).fill).toBe('transparent');expect(tableCellStyle(native,0,1).b).toBe(false);
   }
   const dom=cell(t).style;
   if(key==='fill')expect(dom.background).toBe('rgb(247, 192, 100)');
   if(key==='color')expect(dom.color).toBe('rgb(0, 51, 153)');
   if(key==='size')expect(dom.fontSize).toBe('27.5px');
   if(key==='font')expect(dom.fontFamily).toContain('Liberation Sans');
   if(key==='b'){expect(dom.fontWeight).toBe('bold');expect(cell(t,0,1).style.fontWeight).toBe('normal');}
   if(key==='i')expect(dom.fontStyle).toBe('italic');
   if(key==='u')expect(dom.textDecorationLine).toContain('underline');
   if(key==='strike')expect(dom.textDecorationLine).toContain('line-through');
   if(key==='align')expect(dom.textAlign).toBe('right');
   if(key==='anchor')expect(dom.verticalAlign).toBe('bottom');
 });
 it('serializes native table-cell and paragraph properties, not a Paker-only hint',async()=>{
   const t=makeTable(),deck=makeDeck(t),p=await JSZip.loadAsync(await exportPptx(deck)),o=await JSZip.loadAsync(await exportOdp(deck));
   const ppt=await p.file('ppt/slides/slide1.xml')!.async('string'),odp=await o.file('content.xml')!.async('string');
   expect(ppt).toContain('typeface="Liberation Sans"');expect(ppt).toContain('strike="sngStrike"');expect(ppt).toContain('<a:tcPr anchor="b">');expect(ppt).toContain('<a:pPr algn="r"/>');
   expect(odp).toContain('fo:font-family="Liberation Sans"');expect(odp).toContain('style:vertical-align="bottom"');expect(odp).toContain('style:text-line-through-style="solid"');expect(odp).toContain('fo:text-align="end"');
 });
 it('keeps styles attached to their own cells through insert, delete, reorder and duplicate',()=>{
   const t=makeTable();tableEdit(t,'addRow',1);expect(t.cellStyles?.['2:0']?.color).toBe(style.color);tableEdit(t,'delCol',1);expect(t.cellStyles?.['0:1']).toBeUndefined();
   const reordered=tableReorder(t,'row',2,3)!;expect(reordered.cellStyles?.['3:0']?.font).toBe(style.font);const dup=tableTrackChange(t,'row',2,{duplicate:true})!;
   expect(dup.cellStyles?.['2:0']?.fill).toBe(style.fill);expect(dup.cellStyles?.['3:0']?.fill).toBe(style.fill);expect(dup.cellStyles?.['2:0']).not.toBe(dup.cellStyles?.['3:0']);
   expect(replaceTableCellStyle(t,-1,0,style)).toBeUndefined();
 });
 it('edits the clicked cell through the context menu and undoes the entire style edit',async()=>{
   const deck=makeDeck(),root=document.body.appendChild(document.createElement('main'));localStorage.setItem('obp.slides.draft.v1',JSON.stringify({deck,cur:0}));
   vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));await mountSlides(root,null);
   root.querySelector<HTMLElement>('#stage .sel-el[data-id="target-table"] td[data-r="1"][data-c="1"]')!.dispatchEvent(new MouseEvent('contextmenu',{bubbles:true,cancelable:true,button:2,clientX:10,clientY:10}));
   const button=Array.from(document.querySelectorAll<HTMLButtonElement>('.ctxmenu button')).find(e=>e.textContent?.includes('Formatuj komórkę'));expect(button).toBeTruthy();button!.click();
   const form=root.querySelector<HTMLFormElement>('form.modal')!;expect(form).toBeTruthy();const values=['#abcdef','#123456','25','Liberation Sans','Tak','Nie','Tak','Nie','Wyśrodkuj','Do góry'];
   values.forEach((v,i)=>(form.elements.namedItem('f'+i) as HTMLInputElement|HTMLSelectElement).value=v);form.dispatchEvent(new Event('submit',{bubbles:true,cancelable:true}));await Promise.resolve();await Promise.resolve();
   const live=()=>((window as any).__slides.deck as Deck).slides[0].els[0];expect(tableCellStyle(live(),1,1)).toMatchObject({fill:'#abcdef',color:'#123456',size:25,b:true,u:true,align:'center',anchor:'top'});expect(tableCellStyle(live(),1,0).fill).toBe(style.fill);
   root.querySelector<HTMLButtonElement>('#undo')!.click();expect(tableCellStyle(live(),1,1).fill).toBe('#ffffff');
 });
});
