import { afterEach,expect,it,vi } from 'vitest';
import { mountSlides } from '../src/slides/slideapp';
import { newDeck,type Deck,type El } from '../src/slides/model';

afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();localStorage.clear();vi.unstubAllGlobals();});
async function mount(els:El[]){
  vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
  const deck=newDeck();
  deck.slides[0].els=els;
  localStorage.setItem('obp.slides.draft.v1',JSON.stringify({deck,cur:0}));
  const root=document.body.appendChild(document.createElement('main')); await mountSlides(root,null);
  const current=()=>(window as unknown as {__slides:{deck:Deck}}).__slides.deck.slides[0].els;
  return {root,current};
}
function select(root:HTMLElement,id:string){
  root.querySelector('#stage [data-id="'+id+'"]')!.dispatchEvent(new MouseEvent('pointerdown',{bubbles:true,cancelable:true}));
  window.dispatchEvent(new MouseEvent('pointerup'));
}
function resize(root:HTMLElement,handle:string,dx:number,dy:number){
  root.querySelector('#handles [data-h="'+handle+'"]')!.dispatchEvent(new MouseEvent('pointerdown',{bubbles:true,cancelable:true,clientX:0,clientY:0}));
  window.dispatchEvent(new MouseEvent('pointermove',{clientX:dx,clientY:dy}));
  window.dispatchEvent(new MouseEvent('pointerup'));
}

it('repaints the actual SVG geometry on the editing stage after resizing a shape',async()=>{
  const {root,current}=await mount([{id:'tri',type:'triangle',x:10,y:15,w:100,h:50,fill:'#123456'}]);
  select(root,'tri');
  resize(root,'se',20,10);
  const el=current()[0];
  expect(el.w).toBeGreaterThan(100);expect(el.h).toBeGreaterThan(50);
  const svg=root.querySelector('#stage [data-id="tri"] svg')!;
  expect(svg.getAttribute('width')).toBe(String(el.w));
  expect(svg.getAttribute('height')).toBe(String(el.h));
  expect(svg.querySelector('polygon')?.getAttribute('points')).toBe(el.w/2+',0 '+el.w+','+el.h+' 0,'+el.h);
  root.querySelector<HTMLButtonElement>('#undo')!.click();
  expect(current()[0]).toMatchObject({w:100,h:50});
});
