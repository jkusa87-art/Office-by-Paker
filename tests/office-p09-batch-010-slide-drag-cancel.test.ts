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

it('rolls back a cancelled pointer drag and leaves no stale move listener or undo entry',async()=>{
  const {root,current}=await mount([{id:'a',type:'rect',x:10,y:15,w:100,h:50,fill:'#112233'}]);
  const down=()=>root.querySelector('#stage [data-id="a"]')!.dispatchEvent(new MouseEvent('pointerdown',{bubbles:true,cancelable:true}));
  const move=()=>window.dispatchEvent(new MouseEvent('pointermove',{clientX:20,clientY:10}));
  down();move();
  expect(current()[0].x).toBeGreaterThan(10);
  window.dispatchEvent(new MouseEvent('pointercancel'));
  expect(current()[0]).toMatchObject({x:10,y:15});
  move(); // an unrelated later pointer event must not change the object
  expect(current()[0]).toMatchObject({x:10,y:15});
  root.querySelector<HTMLButtonElement>('#undo')!.click();
  expect(current()[0]).toMatchObject({x:10,y:15});

  down();move();window.dispatchEvent(new MouseEvent('pointerup'));
  expect(current()[0].x).toBeGreaterThan(10);
  root.querySelector<HTMLButtonElement>('#undo')!.click();
  expect(current()[0]).toMatchObject({x:10,y:15});
});
