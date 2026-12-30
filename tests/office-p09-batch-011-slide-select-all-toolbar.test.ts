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

it('refreshes editing controls and mixed formatting state when selecting all objects by keyboard',async()=>{
  const {root}=await mount([
    {id:'a',type:'text',x:10,y:15,w:100,h:50,paras:[{runs:[{t:'A',b:true}]}]},
    {id:'b',type:'text',x:150,y:15,w:100,h:50,paras:[{runs:[{t:'B'}]}]}
  ]);
  const anim=root.querySelector<HTMLSelectElement>('#anim')!;
  const bold=root.querySelector<HTMLButtonElement>('#bold')!;
  expect(anim.disabled).toBe(true);
  expect(bold.getAttribute('aria-pressed')).toBe('false');
  document.body.dispatchEvent(new KeyboardEvent('keydown',{key:'a',ctrlKey:true,bubbles:true,cancelable:true}));
  expect(root.querySelectorAll('#stage .msel')).toHaveLength(2);
  expect(anim.disabled).toBe(false);
  expect(bold.getAttribute('aria-pressed')).toBe('mixed');
});
