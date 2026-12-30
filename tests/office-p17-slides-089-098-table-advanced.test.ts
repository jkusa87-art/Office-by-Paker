import { afterEach, describe, expect, it, vi } from 'vitest';
import JSZip from 'jszip';
import { blankSlide, newDeck, tableCellEdge, tableCellStyle, formatTableRange, copyTableCellFormat, clearTableRangeFormat, fillTableRange, tableRangeTsv, transposeSlideTable, sortSlideTable, type Deck, type El, type TableRange, type TableCellStyle, TABLE_SIDES } from '../src/slides/model';
import { tableDom, mountSlides } from '../src/slides/slideapp';
import { exportPptx, importPptx } from '../src/slides/pptx';
import { exportOdp, importOdp } from '../src/slides/odp';

const style:TableCellStyle={fill:'#f7c064',color:'#003399',size:27.5,font:'Liberation Sans',b:true,i:true,u:true,strike:true,align:'right',anchor:'bottom'};
const makeTable=():El=>({id:'target-table',type:'table',x:10,y:15,w:240,h:120,cells:[['Head1','Head2'],['Cell A','Cell B'],['Third','Row']],hdr:true,fill:'#336699',fs:18,cellStyles:{'0:1':{b:false,fill:'transparent'},'1:0':{...style}}});
const makeDeck=(table=makeTable()):Deck=>({...newDeck(),slides:[{...blankSlide(),els:[table]}]});
const area:TableRange={r1:1,c1:0,r2:2,c2:1},all:TableRange={r1:0,c1:0,r2:2,c2:1};
const getCell=(t:El)=>tableDom(t,false).querySelector<HTMLElement>('[data-r="1"][data-c="0"]')!;
async function roundtrip(table:El){
  const deck=makeDeck(table),ppt=await exportPptx(deck),odp=await exportOdp(deck);
  const p=await JSZip.loadAsync(ppt),o=await JSZip.loadAsync(odp);
  return {native:[(await importPptx(ppt)).slides[0].els.find(e=>e.type==='table')!,(await importOdp(odp)).slides[0].els.find(e=>e.type==='table')!],ppt:await p.file('ppt/slides/slide1.xml')!.async('string'),odp:await o.file('content.xml')!.async('string')};
}
afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();localStorage.clear();vi.unstubAllGlobals();});
describe('P17-089–098 advanced table editing',()=>{
  it('P17-089 per-cell sides, colors, hidden edge in native PPTX and ODP',async()=>{
    const t=makeTable();t.cellStyles!['1:0'].borders={left:{width:3,color:'#ff0000'},top:{width:0},right:{width:1.5,color:'#333399'}};
    expect(getCell(t).style.borderLeftWidth).toBe('3px');expect(getCell(t).style.borderTopWidth).toBe('0px');
    const {native,ppt,odp}=await roundtrip(t);expect(ppt).toContain('<a:lnL w="38100">');expect(ppt).toContain('<a:lnT><a:noFill/></a:lnT>');expect(odp).toContain('fo:border-left=');expect(odp).toContain('fo:border-top="none"');
    for(const n of native){const st=tableCellStyle(n,1,0);expect(tableCellEdge(n,st,'left')).toEqual({width:3,color:'#ff0000'});expect(tableCellEdge(n,st,'top').width).toBe(0);expect(tableCellEdge(n,st,'right').width).toBeCloseTo(1.5,2);expect(tableCellEdge(n,tableCellStyle(n,1,1),'left').width).toBe(1);}
  });
  it('P17-090 per-cell margins including explicit zero',async()=>{
    const t=makeTable();t.cellStyles!['1:0'].padding={left:0,top:2.5,right:12,bottom:9};
    expect(getCell(t).style.paddingLeft).toBe('0px');expect(getCell(t).style.paddingRight).toBe('12px');
    const {native,ppt,odp}=await roundtrip(t);expect(ppt).toContain('marL="0"');expect(ppt).toContain('marR="152400"');expect(odp).toContain('fo:padding-left="0pt"');
    for(const n of native)for(const side of TABLE_SIDES)expect(tableCellStyle(n,1,0).padding![side]).toBeCloseTo(t.cellStyles!['1:0'].padding![side]!,2);
  });
  it('P17-091 formats only chosen rectangle and rejects invalid range',()=>{
    const t=makeTable();Object.assign(t,formatTableRange(t,area,{fill:'#040506'}));expect(tableCellStyle(t,1,0).color).toBe(style.color);
    for(let r=1;r<3;r++)for(let c=0;c<2;c++)expect(tableCellStyle(t,r,c).fill).toBe('#040506');
    expect(tableCellStyle(t,0,1).fill).toBe('transparent');expect(formatTableRange(t,{...area,r2:3},{fill:'#ffffff'})).toBeUndefined();
  });
  it('P17-092 copies source formatting throughout target rectangle including header',()=>{
    const t=makeTable();Object.assign(t,copyTableCellFormat(t,1,0,all));for(let r=0;r<3;r++)for(let c=0;c<2;c++)expect(tableCellStyle(t,r,c)).toMatchObject(style);
    expect(copyTableCellFormat(t,3,0,all)).toBeUndefined();
  });
  it('P17-093 clears format but not contents, leaving outside cells unchanged',()=>{
    const t=makeTable(),before=structuredClone(t.cells);Object.assign(t,clearTableRangeFormat(t,area));
    expect(t.cellStyles!['1:0']).toBeUndefined();expect(t.cellStyles!['0:1'].fill).toBe('transparent');expect(t.cells).toEqual(before);
  });
  it('P17-094 clears content but not style',()=>{
    const t=makeTable();Object.assign(t,fillTableRange(t,area,''));expect(t.cells).toEqual([['Head1','Head2'],['',''],['','']]);expect(t.cellStyles!['1:0'].fill).toBe(style.fill);
  });
  it('P17-095 transposes values, dimensions and style incl. old header',()=>{
    const t=makeTable();t.colW=[.3,.7];t.rowH=[.2,.3,.5];Object.assign(t,transposeSlideTable(t));expect(t.hdr).toBe(false);expect(t.cells).toEqual([['Head1','Cell A','Third'],['Head2','Cell B','Row']]);
    expect(tableCellStyle(t,0,1)).toMatchObject(style);expect(tableCellStyle(t,0,0).b).toBe(true);expect(t.rowH![0]).toBeCloseTo(.3);expect(t.colW![2]).toBeCloseTo(.5);
  });
  it('P17-096 stable ascending/descending row sorting preserving header, sizes and style',()=>{
    const t=makeTable();t.cells=[['head',''],['10','A'],['2','B'],['2','C'],['','D']];t.rowH=[.1,.2,.3,.15,.25];Object.assign(t,sortSlideTable(t,0,'asc','number'));
    expect(t.cells.map(r=>r[1])).toEqual(['','B','C','A','D']);expect(tableCellStyle(t,3,0)).toMatchObject(style);expect(t.rowH![3]).toBeCloseTo(.2);
    Object.assign(t,sortSlideTable(t,0,'desc','number'));expect(t.cells.map(r=>r[1])).toEqual(['','A','B','C','D']);
    expect(sortSlideTable(t,8,'asc','text')).toBeUndefined();
  });
  it('P17-097 exports tabs, quotes and multiline text unambiguously to TSV',()=>{
    const t=makeTable();t.cells=[['a\tb','"x"'],['line\n2','']];expect(tableRangeTsv(t,{r1:0,c1:0,r2:1,c2:1})).toBe('"a\tb"\t"""x"""\n"line\n2"\t');expect(tableRangeTsv(t,{r1:1,c1:1,r2:1,c2:1})).toBe('""');
  });
  it('P17-098 fills chosen rectangle while protecting against oversized edits',()=>{
    const t=makeTable();Object.assign(t,fillTableRange(t,area,'new'));expect(t.cells).toEqual([['Head1','Head2'],['new','new'],['new','new']]);expect(fillTableRange(t,all,'x'.repeat(500000))).toBeUndefined();
  });
  it('opens the actual table menu, fills a range and undoes the operation',async()=>{
    const deck=makeDeck(),root=document.body.appendChild(document.createElement('main'));localStorage.setItem('obp.slides.draft.v1',JSON.stringify({deck,cur:0}));
    vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));await mountSlides(root,null);
    root.querySelector<HTMLElement>('#stage .sel-el[data-id="target-table"] td[data-r="1"][data-c="0"]')!.dispatchEvent(new MouseEvent('contextmenu',{bubbles:true,cancelable:true,button:2,clientX:10,clientY:10}));
    const button=Array.from(document.querySelectorAll<HTMLButtonElement>('.ctxmenu button')).find(e=>e.textContent?.includes('Wypełnij zakres tekstem'));expect(button).toBeTruthy();button!.click();
    const form=root.querySelector<HTMLFormElement>('form.modal')!;expect(form).toBeTruthy();
    ['2','1','3','2','nowy tekst'].forEach((v,i)=>(form.elements.namedItem('f'+i) as HTMLInputElement|HTMLTextAreaElement).value=v);
    form.dispatchEvent(new Event('submit',{bubbles:true,cancelable:true}));await Promise.resolve();await Promise.resolve();
    const live=()=>((window as any).__slides.deck as Deck).slides[0].els[0];expect(live().cells).toEqual([['Head1','Head2'],['nowy tekst','nowy tekst'],['nowy tekst','nowy tekst']]);
    root.querySelector<HTMLButtonElement>('#undo')!.click();expect(live().cells).toEqual(makeTable().cells);
  });
});
