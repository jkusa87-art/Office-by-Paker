import { afterEach, describe, expect, it, vi } from 'vitest';
import { blankSlide, newDeck, tableCellStyle, pasteTableData, transferTableRange, type Deck, type El, type TableRange } from '../src/slides/model';
import { mountSlides } from '../src/slides/slideapp';
const makeTable=():El=>({id:'target-table',type:'table',x:10,y:15,w:240,h:120,cells:[['H1','H2','H3'],['A','B','C'],['D','E','F'],['G','H','I']],hdr:true,fill:'#336699',fs:18,cellStyles:{'0:1':{b:false,fill:'transparent'},'1:0':{fill:'#f7c064',color:'#003399',size:27.5,padding:{left:0},borders:{top:{width:0}}}}});
const area:TableRange={r1:0,c1:0,r2:1,c2:1};
afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();localStorage.clear();vi.unstubAllGlobals();});
describe('P18-011–014 data transfer within presentation tables',()=>{
  it('P18-011 pastes quoted CSV and single-column TSV without changing destination formatting or partially editing',()=>{
    const t=makeTable(),before=JSON.stringify(t),patch=pasteTableData(t,1,1,'sep=;\n"Kot; pies";Nowy\n"Wielowiersz\n2";"cytat ""x"""','csv');
    expect(patch).toBeTruthy();expect(JSON.stringify(t)).toBe(before);Object.assign(t,patch);
    expect(t.cells).toEqual([['H1','H2','H3'],['A','Kot; pies','Nowy'],['D','Wielowiersz\n2','cytat "x"'],['G','H','I']]);
    Object.assign(t,pasteTableData(t,1,0,'jeden\r\ndwa\r\ntrzy','tsv'));expect(t.cells![1][0]).toBe('jeden');expect(t.cells![3][0]).toBe('trzy');expect(tableCellStyle(t,1,0).color).toBe('#003399');
    expect(pasteTableData(t,3,2,'a\tb','tsv')).toBeUndefined();expect(pasteTableData(t,0,0,'"unclosed','csv')).toBeUndefined();expect(pasteTableData(t,0,0,'x'.repeat(2000001),'csv')).toBeUndefined();
  });
  it('P18-012 pastes a transposed rectangle that would not fit in the original orientation',()=>{
    const t=makeTable();expect(pasteTableData(t,1,1,'A\tB\tC\nD\tE\tF','tsv')).toBeUndefined();
    const patch=pasteTableData(t,1,1,'A\tB\tC\nD\tE\tF','tsv',true);expect(patch).toBeTruthy();Object.assign(t,patch);
    expect(t.cells).toEqual([['H1','H2','H3'],['A','A','D'],['D','B','E'],['G','C','F']]);
  });
  it('P18-013 copies all cells and independent styles including effective source-header formatting',()=>{
    const t=makeTable();Object.assign(t,transferTableRange(t,area,2,1));
    expect(t.cells).toEqual([['H1','H2','H3'],['A','B','C'],['D','H1','H2'],['G','A','B']]);expect(tableCellStyle(t,2,1)).toMatchObject({fill:'#336699',b:true});
    expect(tableCellStyle(t,3,1)).toMatchObject({color:'#003399',padding:{left:0}});t.cellStyles!['3:1'].padding!.left=9;expect(t.cellStyles!['1:0'].padding!.left).toBe(0);
  });
  it('P18-014 moves overlapping ranges without losing data and clears only source cells outside destination',()=>{
    const t=makeTable();expect(transferTableRange(t,area,3,2,true)).toBeUndefined();Object.assign(t,transferTableRange(t,area,1,1,true));
    expect(t.cells).toEqual([['','','H3'],['','H1','H2'],['D','A','B'],['G','H','I']]);expect(t.cellStyles!['1:0']).toBeUndefined();expect(t.cellStyles!['0:1']).toBeUndefined();
    expect(tableCellStyle(t,2,1).color).toBe('#003399');expect(tableCellStyle(t,1,1).b).toBe(true);
  });
  it('uses the context menu on the active scene to paste data as an undoable transaction',async()=>{
    const deck:Deck={...newDeck(),slides:[{...blankSlide(),els:[makeTable()]}]},root=document.body.appendChild(document.createElement('main'));
    localStorage.setItem('obp.slides.draft.v1',JSON.stringify({deck,cur:0}));vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));await mountSlides(root,null);
    root.querySelector<HTMLElement>('#stage .sel-el[data-id="target-table"] td[data-r="1"][data-c="1"]')!.dispatchEvent(new MouseEvent('contextmenu',{bubbles:true,cancelable:true,button:2,clientX:10,clientY:10}));
    const button=[...document.querySelectorAll<HTMLButtonElement>('.ctxmenu button')].find(e=>e.textContent?.includes('Wklej dane CSV/TSV'));expect(button).toBeTruthy();button!.click();
    const form=root.querySelector<HTMLFormElement>('form.modal')!;expect(form).toBeTruthy();
    ['2','2','CSV (przecinki lub średniki)','sep=;\na;b\nc;d'].forEach((v,i)=>(form.elements.namedItem('f'+i) as HTMLInputElement|HTMLTextAreaElement|HTMLSelectElement).value=v);
    form.dispatchEvent(new Event('submit',{bubbles:true,cancelable:true}));await Promise.resolve();await Promise.resolve();await Promise.resolve();
    const live=()=>((window as any).__slides.deck as Deck).slides[0].els[0];expect(live().cells).toEqual([['H1','H2','H3'],['A','a','b'],['D','c','d'],['G','H','I']]);
    root.querySelector<HTMLButtonElement>('#undo')!.click();expect(live().cells).toEqual(makeTable().cells);
  });
});
