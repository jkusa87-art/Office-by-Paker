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

it('restores a hidden outline when its color is chosen, while preserving the thickness of visible outlines',async()=>{
  const {root,current}=await mount([
    {id:'a',type:'rect',x:10,y:15,w:100,h:50,fill:'#ffffff',line:'#112233',lineW:0},
    {id:'b',type:'ellipse',x:150,y:15,w:120,h:80,fill:'#ffffff',line:'#445566',lineW:5}
  ]);
  const line=root.querySelector<HTMLInputElement>('#line')!;
  select(root,'a');
  expect(line.value).toBe('#112233');
  line.value='#123456';line.dispatchEvent(new Event('input',{bubbles:true}));
  expect(current()[0]).toMatchObject({line:'#123456',lineW:2});
  expect((root.querySelector('#stage [data-id="a"]') as HTMLElement).style.borderWidth).toBe('2px');
  select(root,'b');
  expect(line.value).toBe('#445566');
  line.value='#abcdef';line.dispatchEvent(new Event('input',{bubbles:true}));
  expect(current()[1]).toMatchObject({line:'#abcdef',lineW:5});
  root.querySelector<HTMLButtonElement>('#undo')!.click();
  expect(current()[1]).toMatchObject({line:'#445566',lineW:5});
});
