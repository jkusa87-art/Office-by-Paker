import {afterEach,expect,it,vi} from 'vitest';
import {distributeTable,makeTable,newDeck,parseTableSize,tableEdit,tableForSlide,tableShares,type Deck} from '../src/slides/model';
import {tableDom,mountSlides} from '../src/slides/slideapp';
import {exportPptx,importPptx} from '../src/slides/pptx';
import {exportOdp,importOdp} from '../src/slides/odp';

afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();localStorage.clear();vi.unstubAllGlobals();});
it('P02-014 distribute table columns evenly without moving the table or losing content',()=>{
 const el=makeTable(2,3);el.colW=[0.6,0.3,0.1];el.cells![1][2]='Important';
 const before=JSON.stringify({...el,colW:undefined});
 distributeTable(el,'columns');
 expect(el.colW).toEqual([1/3,1/3,1/3]);
 expect(JSON.stringify({...el,colW:undefined})).toBe(before);
 // CSSOM in jsdom serializes percentages to four decimal places; the
 // exact equal shares are independently asserted above on the model.
 const widths=Array.from(tableDom(el,false).querySelectorAll('col'),c=>parseFloat(c.style.width));
 expect(widths).toHaveLength(3);
 for(const width of widths)expect(Math.abs(width-100/3)).toBeLessThanOrEqual(0.00005);
 expect(Math.abs(widths.reduce((sum,width)=>sum+width,0)-100)).toBeLessThanOrEqual(0.00015);
});
it('P02-015 distribute table rows evenly without resizing the table',()=>{
 const el=makeTable(3,2);el.rowH=[0.1,0.2,0.7];el.cells![2][0]='Keep';
 const before=JSON.stringify({...el,rowH:undefined});
 distributeTable(el,'rows');
 expect(el.rowH).toEqual([1/3,1/3,1/3]);
 expect(JSON.stringify({...el,rowH:undefined})).toBe(before);
 expect([...tableDom(el,false).querySelectorAll('tr')].map(r=>parseFloat(r.style.height))).toEqual([40,40,40]);
});
it('P02-016 header toggle in the editor is undoable and persists in PPTX and ODP',async()=>{
 vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
 const deck=newDeck(),table=makeTable(2,2);
 deck.slides[0].els=[table];
 localStorage.setItem('obp.slides.draft.v1',JSON.stringify({deck}));
 const main=document.body.appendChild(document.createElement('main'));await mountSlides(main,null);
 main.querySelector<HTMLElement>('#stage .sel-el')!.dispatchEvent(new MouseEvent('dblclick',{bubbles:true}));
 const button=main.querySelector<HTMLButtonElement>('#tb-header')!;
 const current=()=>((window as unknown as {__slides:{deck:Deck}}).__slides.deck.slides[0].els[0]);
 expect(button.getAttribute('aria-pressed')).toBe('true');
 button.click();expect(current().hdr).toBe(false);expect(button.getAttribute('aria-pressed')).toBe('false');
 const saved=(window as unknown as {__slides:{deck:Deck}}).__slides.deck;
 expect((await importPptx(await exportPptx(saved))).slides[0].els[0].hdr).toBe(false);
 expect((await importOdp(await exportOdp(saved))).slides[0].els[0].hdr).toBe(false);
 main.querySelector<HTMLButtonElement>('#undo')!.click();expect(current().hdr).toBe(true);
});
it('P02-017 malformed table proportions remain positive, normalized and editable',async()=>{
 const el=makeTable(2,2);el.colW=[Infinity,1];el.rowH=[0.1];
 expect(tableShares(el.colW,2)).toEqual([0.5,0.5]);expect(tableShares(el.rowH,2)).toEqual([0.5,0.5]);
 expect(tableShares([Number.MAX_VALUE,Number.MAX_VALUE],2)).toEqual([0.5,0.5]);
 expect([...tableDom(el,false).querySelectorAll('tr')].map(r=>parseFloat(r.style.height))).toEqual([40,40]);
 const deck=newDeck();deck.slides[0].els=[el];
 for(const copy of [await importPptx(await exportPptx(deck)),await importOdp(await exportOdp(deck))]) {
   const t=copy.slides[0].els[0];
   expect(t.colW).toEqual([0.5,0.5]);expect(t.rowH).toEqual([0.5,0.5]);expect(t.cells).toEqual(el.cells);
 }
 tableEdit(el,'addRow');expect(el.rowH).toEqual([1/3,1/3,1/3]);
 tableEdit(el,'addCol');expect(el.colW).toEqual([1/3,1/3,1/3]);
});
it('P02-018 refuses invalid table sizes instead of silently inserting different dimensions',()=>{
 expect(parseTableSize('4','3')).toEqual({rows:4,cols:3});
 for(const value of ['','0','-1','1.5','2e1','3abc','21','Infinity'])expect(parseTableSize(value,'3')).toBeNull();
 for(const value of ['0','11','2.1','2e0'])expect(parseTableSize('4',value)).toBeNull();
 expect(parseTableSize(' 20 ','10')).toEqual({rows:20,cols:10});
});
it('P02-019 centers large tables inside portrait, landscape and small custom slides',()=>{
 for(const [w,h] of [[540,960],[960,540],[120,90]]) {
   const t=tableForSlide(20,10,w,h);
   expect(t.x).toBeGreaterThanOrEqual(0);expect(t.y).toBeGreaterThanOrEqual(0);
   expect(t.x+t.w).toBeLessThanOrEqual(w);expect(t.y+t.h).toBeLessThanOrEqual(h);
   expect(t.x+t.w/2).toBeCloseTo(w/2);expect(t.y+t.h/2).toBeCloseTo(h/2);
   expect(t.cells).toHaveLength(20);expect(t.cells![0]).toHaveLength(10);
 }
});
