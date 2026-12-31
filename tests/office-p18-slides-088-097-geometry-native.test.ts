import { afterEach, describe, expect, it, vi } from 'vitest';
import JSZip from 'jszip';
import { blankSlide, newDeck, slideVisualBounds, flipSlideElements, slideDuplicateOffset, tableCellStyle, tableCellEdge, transferBetweenSlideTables, tableEditTracks, sortSlideTable, safeBulletChar, safeFontFamily, type Deck, type El } from '../src/slides/model';
import { mountSlides } from '../src/slides/slideapp';
import { exportPptx, importPptx } from '../src/slides/pptx';
import { exportOdp, importOdp } from '../src/slides/odp';
const shape=(id:string,x=0,y=0,w=20,h=20,rotation?:number):El=>({id,type:'rect',x,y,w,h,rotation});
const table=(id='target-table'):El=>({id,type:'table',x:10,y:15,w:240,h:120,cells:[['H1','H2','H3'],['A','B','C'],['D','E','F'],['G','H','I']],hdr:true,rowH:[.1,.2,.3,.4],fill:'#336699',line:'#112233',lineW:2,fs:18,cellStyles:{'1:0':{fill:'#f7c064',padding:{left:0},borders:{top:{width:0}}}}});
const deckFor=(els:El[],notes?:string):Deck=>({...newDeck(),slides:[{...blankSlide(),els,notes}]});
afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();localStorage.clear();vi.unstubAllGlobals();});
async function mount(deck:Deck){
  const root=document.body.appendChild(document.createElement('main'));localStorage.setItem('obp.slides.draft.v1',JSON.stringify({deck,cur:0}));
  vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));await mountSlides(root,null);return root;
}
function menu(root:HTMLElement,label:string,r=0,c=0){
  root.querySelector<HTMLElement>('#stage .sel-el[data-id="target-table"] td[data-r="'+r+'"][data-c="'+c+'"]')!.dispatchEvent(new MouseEvent('contextmenu',{bubbles:true,cancelable:true,button:2,clientX:10,clientY:10}));
  const button=[...document.querySelectorAll<HTMLButtonElement>('.ctxmenu button')].find(e=>e.textContent?.trim()===label);expect(button).toBeTruthy();button!.click();
}
async function submit(root:HTMLElement,values:string[]){
  const form=root.querySelector<HTMLFormElement>('form.modal')!;expect(form).toBeTruthy();
  values.forEach((v,i)=>(form.elements.namedItem('f'+i) as HTMLInputElement|HTMLTextAreaElement|HTMLSelectElement).value=v);
  form.dispatchEvent(new Event('submit',{bubbles:true,cancelable:true}));await Promise.resolve();await Promise.resolve();await Promise.resolve();
}
const live=()=>((window as any).__slides.deck as Deck).slides[0].els;
const bounds=(els:El[])=>({lo:Math.min(...els.map(e=>slideVisualBounds(e)!.x1)),hi:Math.max(...els.map(e=>slideVisualBounds(e)!.x2))});
describe('P18-088–097 slide geometry, tables and native accessibility',()=>{
  it('P18-088 mirrors the entire rotated visual selection around its actual bounds',()=>{
    const a=shape('a',0,0,100,20,90),b=shape('b',200,0),els=[a,b],before=bounds(els);
    expect(flipSlideElements(els,'fh')).toBe(true);expect(bounds(els).lo).toBeCloseTo(before.lo);expect(bounds(els).hi).toBeCloseTo(before.hi);
    expect(a.rotation).toBe(270);expect(b.x).toBeCloseTo(40);
    expect(flipSlideElements(els,'fh')).toBe(true);expect(a.x).toBeCloseTo(0);expect(a.rotation).toBe(90);expect(b.x).toBeCloseTo(200);
  });
  it('P18-089 clamps a shared duplicate offset to rotated extents, rejecting invalid geometry',()=>{
    const a=shape('a',70,0,20,100,90),b=shape('b',45,30),els=[a,b],offset=slideDuplicateOffset(els,130,140)!;
    expect(offset.dx).toBeCloseTo(0);expect(offset.dy).toBe(20);
    const copies=els.map(e=>({...e,x:e.x+offset.dx,y:e.y+offset.dy}));expect(bounds(copies).hi).toBeCloseTo(130);
    expect(copies[1].x-copies[0].x).toBe(b.x-a.x);expect(slideDuplicateOffset([shape('bad',NaN)],100,100)).toBeUndefined();
  });
  it('P18-090 transfers cells between different tables with effective source formatting and atomic move',()=>{
    const source=table(),dest={...table('dest'),hdr:false,line:'#ff0000',lineW:1,fs:12};
    const range={r1:0,c1:0,r2:1,c2:0},srcBefore=JSON.stringify(source),dstBefore=JSON.stringify(dest);
    const result=transferBetweenSlideTables(source,dest,range,2,1)!;
    expect(JSON.stringify(source)).toBe(srcBefore);expect(JSON.stringify(dest)).toBe(dstBefore);Object.assign(dest,result.dest);
    expect(dest.cells?.[2][1]).toBe('H1');expect(dest.cells?.[3][1]).toBe('A');expect(tableCellStyle(dest,2,1)).toMatchObject({fill:'#336699',size:18,b:true});
    expect(tableCellEdge(dest,tableCellStyle(dest,2,1),'left')).toEqual({width:2,color:'#112233'});
    expect(tableCellStyle(dest,3,1).padding?.left).toBe(0);
    expect(transferBetweenSlideTables(source,dest,range,3,1,true)).toBeUndefined();expect(JSON.stringify(source)).toBe(srcBefore);
    const moved=transferBetweenSlideTables(source,dest,range,1,1,true)!;Object.assign(source,moved.source);Object.assign(dest,moved.dest);
    expect(source.cells?.[0][0]).toBe('');expect(source.cells?.[1][0]).toBe('');expect(source.cellStyles?.['1:0']).toBeUndefined();expect(dest.cells?.[2][1]).toBe('A');
  });
  it('P18-091 inserts multiple rows or columns, preserving original track sizes, header and style positions',()=>{
    const t=table(),before=JSON.stringify(t),rows=tableEditTracks(t,'row',1,2,true)!;expect(JSON.stringify(t)).toBe(before);
    Object.assign(t,rows);expect(t.cells?.length).toBe(6);expect(t.cells?.[1]).toEqual(['','','']);expect(t.cells?.[2]).toEqual(['','','']);
    expect(t.h).toBeCloseTo(180);expect(t.h*t.rowH![0]).toBeCloseTo(12);expect(t.h*t.rowH![3]).toBeCloseTo(24);expect(t.cellStyles?.['3:0']?.fill).toBe('#f7c064');
    Object.assign(t,tableEditTracks(t,'col',1,2,true));expect(t.cells?.[3]).toEqual(['A','','','B','C']);expect(t.w).toBe(240);
    const unchanged=JSON.stringify(t);expect(tableEditTracks(t,'row',0,1,true)).toBeUndefined();expect(tableEditTracks(t,'col',0,100000000,true)).toBeUndefined();expect(JSON.stringify(t)).toBe(unchanged);
  });
  it('P18-092 deletes ranges of adjoining tracks, protecting the header and last track',()=>{
    const t=table(),before=JSON.stringify(t);expect(tableEditTracks(t,'row',0,2,false)).toBeUndefined();expect(tableEditTracks(t,'col',0,3,false)).toBeUndefined();expect(JSON.stringify(t)).toBe(before);
    Object.assign(t,tableEditTracks(t,'row',2,2,false));expect(t.cells).toEqual([['H1','H2','H3'],['A','B','C']]);expect(t.h).toBeCloseTo(36);
    Object.assign(t,tableEditTracks(t,'col',1,2,false));expect(t.cells).toEqual([['H1'],['A']]);expect(t.cellStyles?.['1:0']?.fill).toBe('#f7c064');
  });
  it('P18-093 sorts only chosen row ranges leaving other rows and styles untouched',()=>{
    const t:El={...table(),cells:[['H'],['Keep'],['Z'],['A'],['Y'],['Tail']],rowH:[.1,.2,.1,.2,.2,.2],cellStyles:{'2:0':{fill:'#ff0000'},'1:0':{fill:'#00ff00'}}};
    const before=JSON.stringify(t);expect(sortSlideTable(t,0,'asc','text',0,2)).toBeUndefined();expect(JSON.stringify(t)).toBe(before);
    Object.assign(t,sortSlideTable(t,0,'asc','text',2,4));expect(t.cells).toEqual([['H'],['Keep'],['A'],['Y'],['Z'],['Tail']]);
    expect(t.cellStyles!['4:0'].fill).toBe('#ff0000');expect(t.cellStyles!['1:0'].fill).toBe('#00ff00');expect(t.rowH![4]).toBeCloseTo(.1);
  });
  it('P18-094 imports ODP note numbering, custom bullets and paragraph breaks',async()=>{
    const zip=await JSZip.loadAsync(await exportOdp(deckFor([shape('a')],'replace-me')));
    let xml=await zip.file('content.xml')!.async('string');
    xml=xml.replace('</office:automatic-styles>','<text:list-style style:name="NotesRoman"><text:list-level-style-number text:level="1" style:num-format="i" style:num-suffix=")" text:start-value="3"/></text:list-style><text:list-style style:name="NotesGlyph"><text:list-level-style-bullet text:level="1" text:bullet-char="◆"/></text:list-style></office:automatic-styles>');
    xml=xml.replace('<text:p>replace-me</text:p>','<text:list text:style-name="NotesRoman"><text:list-item><text:p>Trzeci</text:p></text:list-item><text:list-item><text:p>Czwarty</text:p></text:list-item></text:list><text:p/><text:list text:style-name="NotesGlyph"><text:list-item><text:p>Własny znak</text:p></text:list-item></text:list>');
    zip.file('content.xml',xml);const deck=await importOdp(await zip.generateAsync({type:'uint8array'}));expect(deck.slides[0].notes).toBe('iii) Trzeci\niv) Czwarty\n\n◆ Własny znak');
  });
  it('P18-095 round-trips whitespace-only speaker notes in PPTX and ODP',async()=>{
    const original='  \n\t\n   ',deck=deckFor([shape('a')],original);
    expect((await importPptx(await exportPptx(deck))).slides[0].notes).toBe(original);
    expect((await importOdp(await exportOdp(deck))).slides[0].notes).toBe(original);
  });
  it('P18-096 preserves multiline alternative descriptions through native PPTX and ODP',async()=>{
    const alt='Krótki opis\nSzczegóły:\t😀 & znak',deck=deckFor([{...shape('a'),alt}]);
    const pptx=await exportPptx(deck);const zip=await JSZip.loadAsync(pptx),xml=await zip.file('ppt/slides/slide1.xml')!.async('string');
    expect(xml).toContain('Krótki opis&#10;Szczegóły:&#9;');expect((await importPptx(pptx)).slides[0].els[0].alt).toBe(alt);
    expect((await importOdp(await exportOdp(deck))).slides[0].els[0].alt).toBe(alt);
  });
  it('P18-097 refuses malformed Unicode font names and bullet glyphs without excluding valid non-BMP characters',async()=>{
    expect(safeBulletChar('\ud800')).toBeUndefined();expect(safeBulletChar('\uffff')).toBeUndefined();expect(safeBulletChar('😀')).toBe('😀');
    expect(safeFontFamily('A\ud800 B')).toBeUndefined();expect(safeFontFamily('A\uffff B')).toBeUndefined();expect(safeFontFamily('Noto 𐐷')).toBe('Noto 𐐷');
    const deck=deckFor([{...shape('a'),paras:[{bullet:true,bulletChar:'\uffff',runs:[{t:'x',font:'bad\ud800font'}]}]}]);
    for(const result of [await importPptx(await exportPptx(deck)),await importOdp(await exportOdp(deck))]) {
      const p=result.slides[0].els[0].paras![0];expect(p.bulletChar).toBeUndefined();expect(p.runs[0].font??'').not.toContain('bad');
    }
  });
  it('cross-table transfer from context menu works as one undoable transaction',async()=>{
    const a=table(),b={...table('dest'),x:350},root=await mount(deckFor([a,b]));
    menu(root,'Kopiuj lub przenieś do innej tabeli…',1,0);
    await submit(root,['2','1','2','1','1. Tabela (4×3)','3','2','Przenieś z formatem']);
    expect(live()[0].cells?.[1][0]).toBe('');expect(live()[1].cells?.[2][1]).toBe('A');
    root.querySelector<HTMLButtonElement>('#undo')!.click();expect(live()[0].cells?.[1][0]).toBe('A');expect(live()[1].cells?.[2][1]).toBe('E');
  });
});
