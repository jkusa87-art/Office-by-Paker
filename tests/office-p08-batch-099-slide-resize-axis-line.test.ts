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

it('keeps straight horizontal and vertical connectors aligned when lengthening them',async()=>{
  const {root,current}=await mount([
    {id:'a',type:'arrow',x:10,y:15,w:100,h:0,line:'#123456',lineW:2},
    {id:'b',type:'line',x:250,y:20,w:0,h:120,line:'#abcdef',lineW:2}
  ]);
  select(root,'a');resize(root,'e',20,0);
  expect(current()[0].w).toBeGreaterThan(100);
  expect(current()[0].h).toBe(0);
  select(root,'b');resize(root,'s',0,20);
  expect(current()[1].h).toBeGreaterThan(120);
  expect(current()[1].w).toBe(0);
});
