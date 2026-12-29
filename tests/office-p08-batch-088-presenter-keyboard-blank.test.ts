import { afterEach,expect,it,vi } from 'vitest';
import { mountSlides } from '../src/slides/slideapp';
import { newDeck,blankSlide } from '../src/slides/model';

afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();localStorage.clear();vi.unstubAllGlobals();});
async function mount(){
  vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
  const deck=newDeck();
  deck.slides.push(blankSlide());
  localStorage.setItem('obp.slides.draft.v1',JSON.stringify({deck,cur:0}));
  const root=document.body.appendChild(document.createElement('main')); await mountSlides(root,null);
  return root;
}

it('does not unblank or consume unrelated keys and browser shortcuts during a presentation',async()=>{
  const root=await mount();
  root.querySelector<HTMLButtonElement>('#play')!.click();
  const show=document.querySelector<HTMLElement>('.show')!,stage=show.querySelector<HTMLElement>('.showstage')!;
  const key=(value:string,options:KeyboardEventInit={})=>{
    const e=new KeyboardEvent('keydown',{key:value,bubbles:true,cancelable:true,...options});show.dispatchEvent(e);return e;
  };
  expect(key('b').defaultPrevented).toBe(true);
  expect(stage.style.visibility).toBe('hidden');
  expect(key('Shift',{shiftKey:true}).defaultPrevented).toBe(false);
  expect(key('p',{ctrlKey:true}).defaultPrevented).toBe(false);
  expect(key('F2').defaultPrevented).toBe(false);
  expect(stage.style.visibility).toBe('hidden');
  expect(key('ArrowRight').defaultPrevented).toBe(true);
  expect(stage.style.visibility).toBe('');
  key('ArrowRight');
  key('Escape');
  expect(root.querySelector('.thumb[data-i="1"]')?.getAttribute('aria-current')).toBe('true');
});
