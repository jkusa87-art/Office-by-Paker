import { afterEach, describe, expect, it, vi } from 'vitest';
import { blankSlide,newDeck,tableRangeCsv,pasteTableData,tableNumberSeries,tableFillFromEdge,tableSwapTracks,tableReverseTracks,tableRangeBorderPreset,tableTrimRange,tableTransposeSquare,tableTextToColumns,tableRemoveDuplicateRows,tableCellStyle,tableCellEdge,type Deck,type El } from '../src/slides/model';
import { mountSlides } from '../src/slides/slideapp';
const table=():El=>({id:'target-table',type:'table',x:10,y:15,w:240,h:120,cells:[['H1','H2','H3'],['A','B','C'],['D','E','F'],['G','H','I']],hdr:true,rowH:[.1,.2,.3,.4],colW:[.2,.3,.5],fill:'#336699',line:'#112233',lineW:2,fs:18,cellStyles:{'1:0':{fill:'#f7c064',padding:{left:0},borders:{top:{width:0}}}}});
const area={r1:1,c1:0,r2:3,c2:2};
afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();localStorage.clear();vi.unstubAllGlobals();});
describe('P19-011–020 table productivity in presentations',()=>{
  it('P19-011 copies an exact CSV selection with escaped quotes, delimiters, newlines and single-column blank rows',()=>{
    const t=table();t.cells=[['a,b','"cytat"','x'],['w\nn','a;b',''],['','' ,'']];
    const csv=tableRangeCsv(t,{r1:0,c1:0,r2:2,c2:1})!;
    expect(csv).toBe('"a,b","""cytat"""\r\n"w\nn","a;b"\r\n,');
    const target=table();Object.assign(target,pasteTableData(target,1,1,csv,'csv'));
    expect(target.cells?.slice(1).map(r=>r.slice(1))).toEqual([['a,b','"cytat"'],['w\nn','a;b'],['','']]);
    expect(tableRangeCsv(t,{r1:2,c1:0,r2:2,c2:0})).toBe('""');expect(tableRangeCsv(t,{r1:0,c1:0,r2:3,c2:0})).toBeUndefined();
  });
  it('P19-012 fills exact fixed-decimal series in either traversal direction, preserving existing style',()=>{
    const t=table(),range={r1:1,c1:0,r2:2,c2:1},before=JSON.stringify(t);
    expect(tableNumberSeries(t,range,'x','1','row')).toBeUndefined();expect(JSON.stringify(t)).toBe(before);
    Object.assign(t,tableNumberSeries(t,range,'9007199254740993.10','0.10','row'));
    expect(t.cells?.slice(1,3)).toEqual([['9007199254740993.10','9007199254740993.20','C'],['9007199254740993.30','9007199254740993.40','F']]);
    expect(t.cellStyles?.['1:0'].fill).toBe('#f7c064');
    Object.assign(t,tableNumberSeries(t,range,'0,5','-0,5','col'));
    expect(t.cells?.slice(1,3)).toEqual([['0.5','-0.5','C'],['0.0','-1.0','F']]);
  });
  it('P19-013 repeats the first row or column with effective formatting and independent nested styles',()=>{
    const t=table(),before=JSON.stringify(t),range={r1:0,c1:0,r2:2,c2:1};
    const patch=tableFillFromEdge(t,range,'col')!;expect(JSON.stringify(t)).toBe(before);Object.assign(t,patch);
    expect(t.cells?.[1]).toEqual(['A','A','C']);expect(tableCellStyle(t,1,1).fill).toBe('#f7c064');
    t.cellStyles!['1:1'].padding!.left=7;expect(t.cellStyles!['1:0'].padding!.left).toBe(0);
    Object.assign(t,tableFillFromEdge(t,range,'row'));expect(t.cells?.[2]).toEqual(['H1','H1','F']);expect(tableCellStyle(t,2,0).b).toBe(true);
  });
  it('P19-014 swaps two non-adjoining tracks while retaining middle tracks, dimensions and style',()=>{
    const t=table(),before=JSON.stringify(t);expect(tableSwapTracks(t,'row',0,2)).toBeUndefined();expect(JSON.stringify(t)).toBe(before);
    Object.assign(t,tableSwapTracks(t,'row',1,3));
    expect(t.cells?.map(r=>r[0])).toEqual(['H1','G','D','A']);expect(t.rowH![1]).toBeCloseTo(.4);expect(t.cellStyles!['3:0'].fill).toBe('#f7c064');
    Object.assign(t,tableSwapTracks(t,'col',0,2));expect(t.cells?.[3]).toEqual(['C','B','A']);expect(t.colW![0]).toBeCloseTo(.5);expect(t.cellStyles!['3:2'].fill).toBe('#f7c064');
  });
  it('P19-015 reverses only the requested track interval without moving the header or outside positions',()=>{
    const t=table(),before=JSON.stringify(t);expect(tableReverseTracks(t,'row',0,3)).toBeUndefined();expect(JSON.stringify(t)).toBe(before);
    Object.assign(t,tableReverseTracks(t,'row',1,3));expect(t.cells?.map(r=>r[0])).toEqual(['H1','G','D','A']);expect(t.cellStyles!['3:0'].fill).toBe('#f7c064');
    Object.assign(t,tableReverseTracks(t,'col',1,2));expect(t.cells?.[0]).toEqual(['H1','H3','H2']);expect(t.colW![1]).toBeCloseTo(.5);
  });
  it('P19-016 applies outer/inner border presets with consistent shared edges and unchanged unrelated cells',()=>{
    const t=table(),range={r1:1,c1:0,r2:2,c2:1};const edge=(r:number,c:number,side:'top'|'left'|'right'|'bottom')=>tableCellEdge(t,tableCellStyle(t,r,c),side);
    Object.assign(t,tableRangeBorderPreset(t,range,'outside',3,'#ff0000'));
    expect(edge(1,0,'top')).toEqual({width:3,color:'#ff0000'});expect(edge(1,0,'right').width).toBe(0);expect(edge(1,1,'left').width).toBe(0);expect(edge(0,0,'right').width).toBe(2);
    Object.assign(t,tableRangeBorderPreset(t,range,'inside',4,'#0000ff'));expect(edge(1,0,'top').width).toBe(0);expect(edge(1,0,'right')).toEqual(edge(1,1,'left'));expect(edge(1,0,'right').width).toBe(4);
    expect(tableCellStyle(t,1,0).padding?.left).toBe(0);
  });
  it('P19-017 trims only leading and trailing whitespace in selected cells, preserving internal line breaks and style',()=>{
    const t=table();t.cells![1][0]=' \nA  B\nC \t';t.cells![0][0]='  H1 ';t.cells![2][1]=' x ';
    Object.assign(t,tableTrimRange(t,area));expect(t.cells![1][0]).toBe('A  B\nC');expect(t.cells![2][1]).toBe('x');
    expect(t.cells![0][0]).toBe('  H1 ');expect(t.cellStyles?.['1:0'].fill).toBe('#f7c064');
  });
  it('P19-018 removes only repeated keys in chosen body rows, retaining first occurrences and physical heights',()=>{
    const t=table();t.cells=[['A','H','H'],['A','first','X'],['A','second','Y'],['B','keep','Z'],['A','outside','W']];t.rowH=[.1,.2,.3,.15,.25];t.cellStyles!['3:0']={fill:'#ff0000'};
    const before=JSON.stringify(t);expect(tableRemoveDuplicateRows(t,0,0,3)).toBeUndefined();expect(JSON.stringify(t)).toBe(before);
    Object.assign(t,tableRemoveDuplicateRows(t,0,1,3));expect(t.cells?.map(r=>r[1])).toEqual(['H','first','keep','outside']);
    expect(t.h).toBeCloseTo(84);expect(t.h*t.rowH![2]).toBeCloseTo(18);expect(t.cellStyles!['2:0'].fill).toBe('#ff0000');
  });
  it('P19-019 transposes only a square selection and swaps its directional border/padding properties',()=>{
    const t=table(),before=JSON.stringify(t);expect(tableTransposeSquare(t,{r1:1,c1:0,r2:3,c2:1})).toBeUndefined();expect(JSON.stringify(t)).toBe(before);
    const range={r1:1,c1:0,r2:2,c2:1};Object.assign(t,tableTransposeSquare(t,range));expect(t.cells).toEqual([['H1','H2','H3'],['A','D','C'],['B','E','F'],['G','H','I']]);
    expect(tableCellStyle(t,1,0).padding).toEqual({top:0});expect(tableCellEdge(t,tableCellStyle(t,1,0),'left').width).toBe(0);
  });
  it('P19-020 splits existing delimited cell text into columns atomically while preserving resident styling',()=>{
    const t=table(),range={r1:1,c1:0,r2:2,c2:0};t.cells![1][0]='A;"B; C";D';t.cells![2][0]='E;F;G;H';
    const before=JSON.stringify(t);expect(tableTextToColumns(t,range,';')).toBeUndefined();expect(JSON.stringify(t)).toBe(before);
    t.cells![2][0]='E;F;G';Object.assign(t,tableTextToColumns(t,range,';',true));expect(t.cells?.slice(1,3)).toEqual([['A','B; C','D'],['E','F','G']]);
    expect(t.cellStyles!['1:0'].fill).toBe('#f7c064');expect(t.cells?.[3]).toEqual(['G','H','I']);
  });
  it('fills an exact arithmetic series through the context menu and undoes it',async()=>{
    const original=table(),deck:Deck={...newDeck(),slides:[{...blankSlide(),els:[original]}]},root=document.body.appendChild(document.createElement('main'));
    localStorage.setItem('obp.slides.draft.v1',JSON.stringify({deck,cur:0}));vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));await mountSlides(root,null);
    root.querySelector<HTMLElement>('#stage .sel-el[data-id="target-table"] td[data-r="1"][data-c="0"]')!.dispatchEvent(new MouseEvent('contextmenu',{bubbles:true,cancelable:true,button:2,clientX:10,clientY:10}));
    const button=[...document.querySelectorAll<HTMLButtonElement>('.ctxmenu button')].find(e=>e.textContent?.trim()==='Wypełnij serią liczbową…');expect(button).toBeTruthy();button!.click();
    const form=root.querySelector<HTMLFormElement>('form.modal')!;['2','1','3','2','0.1','0.2','Wierszami'].forEach((v,i)=>(form.elements.namedItem('f'+i) as HTMLInputElement|HTMLSelectElement).value=v);
    form.dispatchEvent(new Event('submit',{bubbles:true,cancelable:true}));await Promise.resolve();await Promise.resolve();await Promise.resolve();
    const live=()=>((window as any).__slides.deck as Deck).slides[0].els[0];expect(live().cells?.[1]).toEqual(['0.1','0.3','C']);expect(live().cells?.[2]).toEqual(['0.5','0.7','F']);
    root.querySelector<HTMLButtonElement>('#undo')!.click();expect(live().cells).toEqual(original.cells);
  });
});
