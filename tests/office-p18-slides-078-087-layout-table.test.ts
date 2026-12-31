import { afterEach, describe, expect, it, vi } from 'vitest';
import { blankSlide, newDeck, slideVisualBounds, alignSlideElements, distributeSlideElements, sortSlideTable, transposeSlideTable, tableCellStyle, editTableAtCell, fillTableRange, pasteTableData, validSlideText, resizeDeckCanvas, animationElements, moveSlideLayer, groupSlideElements, type Deck, type El } from '../src/slides/model';
import { mountSlides } from '../src/slides/slideapp';
const shape=(id:string,x=0,y=0,w=20,h=20,rotation?:number):El=>({id,type:'rect',x,y,w,h,rotation});
const table=():El=>({id:'target-table',type:'table',x:10,y:15,w:240,h:120,cells:[['H1','H2','H3'],['A','B','C'],['D','E','F'],['G','H','I']],hdr:true,rowH:[.1,.2,.3,.4],fill:'#336699',fs:18,cellStyles:{'1:0':{fill:'#f7c064',padding:{left:0,top:4,right:7,bottom:10},borders:{top:{width:0},left:{width:3,color:'#ff0000'},right:{width:2,color:'#0000ff'}}}}});
afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();localStorage.clear();vi.unstubAllGlobals();});
async function mount(t:El){
  const deck:Deck={...newDeck(),slides:[{...blankSlide(),els:[t]}]},root=document.body.appendChild(document.createElement('main'));
  localStorage.setItem('obp.slides.draft.v1',JSON.stringify({deck,cur:0}));vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
  await mountSlides(root,null);return root;
}
function menu(root:HTMLElement,r:number,c:number,label:string){
  root.querySelector<HTMLElement>('#stage .sel-el[data-id="target-table"] td[data-r="'+r+'"][data-c="'+c+'"]')!.dispatchEvent(new MouseEvent('contextmenu',{bubbles:true,cancelable:true,button:2,clientX:10,clientY:10}));
  const button=[...document.querySelectorAll<HTMLButtonElement>('.ctxmenu button')].find(e=>e.textContent?.trim()===label);expect(button).toBeTruthy();button!.click();
}
const live=()=>((window as any).__slides.deck as Deck).slides[0].els[0];
describe('P18-078–087 slide layout and table interactions',()=>{
  it('P18-078 aligns rendered rotated extents instead of unrotated rectangles, preserving group offsets',()=>{
    const a=shape('a',20,10,100,20,90);expect(slideVisualBounds(a)?.x1).toBeCloseTo(60);
    alignSlideElements([a],'l',960,540);expect(slideVisualBounds(a)?.x1).toBeCloseTo(0);expect(a.x).toBeCloseTo(-40);
    const b={...shape('b',10,20,30,10,30),grp:'g'},c={...shape('c',40,70),grp:'g'},d=shape('d',-20,50);
    alignSlideElements([b,c,d],'l',960,540);expect(Math.min(slideVisualBounds(b)!.x1,slideVisualBounds(c)!.x1)).toBeCloseTo(-20);
    expect(c.x-b.x).toBeCloseTo(30);expect(c.y-b.y).toBe(50);
  });
  it('P18-079 distributes rotated visual boxes with equal gaps and original external bounds',()=>{
    const a=shape('a'),b=shape('b',90,0,100,20,90),c=shape('c',200);
    distributeSlideElements([[a],[b],[c]],'h');const bounds=[a,b,c].map(e=>slideVisualBounds(e)!);
    expect(bounds[0].x1).toBeCloseTo(0);expect(bounds[2].x2).toBeCloseTo(220);
    expect(bounds[1].x1-bounds[0].x2).toBeCloseTo(bounds[2].x1-bounds[1].x2);expect(b.x).toBeCloseTo(60);
    const originals=[a,b,c].map(e=>e.x);distributeSlideElements([[a],[b],[{...c,y:NaN}]],'h');expect([a,b,c].map(e=>e.x)).toEqual(originals);
  });
  it('P18-080 sorts exact decimals beyond double precision, without moving the header, equal keys or empty cells',()=>{
    const t={...table(),cells:['H','9007199254740993','9007199254740992','1e-400','0','-1e-400','9.1e999','9.01e999','1.00e2','100','word',''].map(x=>[x])};
    const values=(dir:'asc'|'desc')=>sortSlideTable(t,0,dir,'number')!.cells!.map(r=>r[0]);
    expect(values('asc')).toEqual(['H','-1e-400','0','1e-400','1.00e2','100','9007199254740992','9007199254740993','9.01e999','9.1e999','word','']);
    expect(values('desc')).toEqual(['H','9.1e999','9.01e999','9007199254740993','9007199254740992','1.00e2','100','1e-400','0','-1e-400','word','']);
  });
  it('P18-081 transposes cell borders and physical padding, preserving explicit zero values and independent records',()=>{
    const t=table(),original=t.cellStyles!['1:0'],next={...t,...transposeSlideTable(t)};
    expect(next.cells?.[0][1]).toBe('A');expect(next.hdr).toBe(false);expect(tableCellStyle(next,0,1).padding).toEqual({top:0,left:4,bottom:7,right:10});
    expect(tableCellStyle(next,0,1).borders).toMatchObject({left:{width:0},top:{width:3,color:'#ff0000'},bottom:{width:2,color:'#0000ff'}});
    next.cellStyles!['0:1'].padding!.top=9;expect(original.padding!.left).toBe(0);
  });
  it('P18-082 edits the clicked track, not the last track or a stale coordinate',async()=>{
    const t=table(),old=JSON.stringify(t);expect(editTableAtCell(t,20,1,'delRow')).toBe(false);expect(JSON.stringify(t)).toBe(old);
    const root=await mount(t);menu(root,1,1,'Dodaj wiersz');expect(live().cells).toEqual([['H1','H2','H3'],['A','B','C'],['','',''],['D','E','F'],['G','H','I']]);
    menu(root,3,1,'Usuń kolumnę');expect(live().cells).toEqual([['H1','H3'],['A','C'],['',''],['D','F'],['G','I']]);
    root.querySelector<HTMLButtonElement>('#undo')!.click();expect(live().cells?.[3]).toEqual(['D','E','F']);
  });
  it('P18-083 inserts tracks before the clicked cell while retaining the header and remapping styles',async()=>{
    const t=table(),before=JSON.stringify(t);expect(editTableAtCell(t,0,1,'addRow',true)).toBe(false);expect(JSON.stringify(t)).toBe(before);
    const root=await mount(t);menu(root,1,0,'Wstaw wiersz powyżej');expect(live().cells?.[1]).toEqual(['','','']);
    menu(root,2,0,'Wstaw kolumnę z lewej');expect(live().cells?.[2]).toEqual(['','A','B','C']);expect(live().cellStyles!['2:1'].fill).toBe('#f7c064');
  });
  it('P18-084 preselects the exact row/column and track dimensions in context-menu dialogs',async()=>{
    const root=await mount(table());menu(root,2,1,'Wysokość wiersza tabeli…');
    let form=root.querySelector<HTMLFormElement>('form.modal')!;expect((form.elements.namedItem('f0') as HTMLInputElement).value).toBe('3');
    expect((form.elements.namedItem('f1') as HTMLInputElement).value).toBe('36');
    form.dispatchEvent(new Event('submit',{bubbles:true,cancelable:true}));await Promise.resolve();await Promise.resolve();await Promise.resolve();
    menu(root,2,1,'Sortuj wiersze tabeli…');form=root.querySelector<HTMLFormElement>('form.modal')!;
    expect((form.elements.namedItem('f0') as HTMLInputElement).value).toBe('2');
  });
  it('P18-085 refuses invalid XML text before any bulk edit while preserving valid emoji, tabs and newlines',()=>{
    const t=table(),before=JSON.stringify(t),range={r1:1,c1:1,r2:1,c2:2};
    for(const bad of ['a\0b','a\ud800b','a\ufffeb']){expect(fillTableRange(t,range,bad)).toBeUndefined();expect(pasteTableData(t,1,1,bad,'csv')).toBeUndefined();expect(validSlideText(bad)).toBe(false);}
    expect(JSON.stringify(t)).toBe(before);expect(fillTableRange(t,range,'😀\n\t')!.cells?.[1][2]).toBe('😀\n\t');expect(validSlideText('😀')).toBe(true);
  });
  it('P18-086 resizes atomically only if all font sizes remain legal',()=>{
    const deck:Deck={...newDeck(),slides:[{els:[{...shape('a'),paras:[{runs:[{t:'x',size:1}]}]}]}]};
    const before=JSON.stringify(deck);expect(resizeDeckCanvas(deck,480,270)).toBe(false);expect(JSON.stringify(deck)).toBe(before);
    deck.slides[0].els[0].paras![0].runs[0].size=2;expect(resizeDeckCanvas(deck,480,270)).toBe(true);expect(deck.slides[0].els[0].paras![0].runs[0].size).toBe(1);
    deck.slides[0].els[0].paras![0].runs[0].size=4000;const after=JSON.stringify(deck);expect(resizeDeckCanvas(deck,960,540)).toBe(false);expect(JSON.stringify(deck)).toBe(after);
  });
  it('P18-087 retains animation order when moving layers and grouping separated animated objects',()=>{
    const a={...shape('a'),anim:'fade' as const},b={...shape('b'),anim:'appear' as const,animOrder:0},c={...shape('c'),anim:'wipe' as const}; 
    const s={els:[a,b,c]},order=()=>animationElements(s.els).map(e=>e.id);expect(order()).toEqual(['b','a','c']);
    expect(moveSlideLayer(s,['a'],1)).toBe(true);expect(moveSlideLayer(s,['a'],1)).toBe(true);expect(s.els.map(e=>e.id)).toEqual(['b','c','a']);expect(order()).toEqual(['b','a','c']);
    expect(groupSlideElements(s,[b,a])).toBeTruthy();expect(order()).toEqual(['b','a','c']);
  });
});
