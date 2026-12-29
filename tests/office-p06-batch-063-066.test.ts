import { afterEach, describe, expect, it, vi } from 'vitest';
import { mountSlides, paintSlide, tableDom } from '../src/slides/slideapp';
import { exportPptx, importPptx } from '../src/slides/pptx';
import { exportOdp, importOdp } from '../src/slides/odp';
import { newDeck, type Deck, type El } from '../src/slides/model';

function table(cells:string[][], hdr=true):El {
  return {id:'t',type:'table',x:10,y:20,w:400,h:100,cells,hdr,colW:[1,3],rowH:[1,1]};
}
async function open(cells:string[][]){
  vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
  const root=document.body.appendChild(document.createElement('main'));
  const d=newDeck();d.slides[0].els=[table(cells)];
  localStorage.setItem('obp.slides.draft.v1',JSON.stringify({deck:d,cur:0}));
  await mountSlides(root,null);
  const deck=(window as any).__slides.deck as Deck;
  const enter=()=>root.querySelector<HTMLElement>('#stage .sel-el.table')!.dispatchEvent(new MouseEvent('dblclick',{bubbles:true}));
  const key=(key:string,ctrlKey=false,shiftKey=false)=>document.dispatchEvent(new KeyboardEvent('keydown',{key,ctrlKey,shiftKey,bubbles:true,cancelable:true}));
  const cellsNow=()=>deck.slides[0].els[0].cells;
  return {root,deck,enter,key,cellsNow};
}
afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.innerHTML='';localStorage.clear();vi.unstubAllGlobals();});
describe('P06-063–066 slides',()=>{
  it('063 exposes table header semantics without breaking editable cells',()=>{
    const e=table([['A','B'],['1','2']]);
    const d=tableDom(e,true);
    expect(d.querySelectorAll('[role=columnheader]')).toHaveLength(2);
    expect(d.querySelectorAll('td[contenteditable=true]')).toHaveLength(4);
    e.hdr=false;
    expect(tableDom(e,false).querySelectorAll('[role=columnheader]')).toHaveLength(0);
  });
  it('064 exposes meaningful accessible chart names',()=>{
    const d=newDeck();
    const e:El={id:'chart',type:'chart',x:0,y:0,w:320,h:180,alt:'  Revenue by year  ',ch:{type:'bar',title:'Revenue',cats:['2025'],series:[{name:'Sales',vals:[2]}]}};
    d.slides[0].els=[e];
    const root=document.createElement('div');
    paintSlide(root,d,d.slides[0]);
    expect(root.querySelector('svg')?.getAttribute('role')).toBe('img');
    expect(root.querySelector('svg')?.getAttribute('aria-label')).toBe('Revenue by year');
    e.alt=' ';paintSlide(root,d,d.slides[0]);
    expect(root.querySelector('svg')?.getAttribute('aria-label')).toBe('Revenue');
  });
  it('065 retains trailing plain-text line breaks when opening and editing a table',async()=>{
    const {root,deck,enter,key,cellsNow}=await open([['A\n\n','B']]);
    enter();key('Escape');
    expect(cellsNow()).toEqual([['A\n\n','B']]);
    enter();root.querySelector<HTMLElement>('#stage td[contenteditable]')!.textContent='Changed\n\n';
    key('Escape');expect(cellsNow()).toEqual([['Changed\n\n','B']]);
    key('z',true);expect(cellsNow()).toEqual([['A\n\n','B']]);
    key('y',true);expect(cellsNow()).toEqual([['Changed\n\n','B']]);
    for(const [exp,imp] of [[exportPptx,importPptx],[exportOdp,importOdp]] as const){
      const bytes=await exp(deck);const reopened=await imp(bytes);
      expect(reopened.slides[0].els.find(e=>e.type==='table')?.cells?.[0][0]).toBe('Changed\n\n');
    }
  });
  it('066 displays uneven table rows and permits editing missing cells without changing untouched data',async()=>{
    const {root,enter,key,cellsNow}=await open([['A'],['B','C']]);
    const cols=root.querySelectorAll<HTMLElement>('#stage col');
    expect(cols).toHaveLength(2);expect(cols[0].style.width).toBe('25%');expect(cols[1].style.width).toBe('75%');
    enter();key('Escape');expect(cellsNow()).toEqual([['A'],['B','C']]);
    enter();const target=root.querySelector<HTMLElement>('#stage td[data-r="0"][data-c="1"]')!;
    expect(target.getAttribute('contenteditable')).toBe('true');target.textContent='D';
    key('Escape');expect(cellsNow()).toEqual([['A','D'],['B','C']]);
    key('z',true);expect(cellsNow()).toEqual([['A'],['B','C']]);
    key('y',true);expect(cellsNow()).toEqual([['A','D'],['B','C']]);
  });
});
