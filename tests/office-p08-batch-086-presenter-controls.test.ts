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

it('provides actual presenter navigation and exit controls reachable by keyboard, mouse or touch',async()=>{
  const root=await mount(), trigger=root.querySelector<HTMLButtonElement>('#presenter')!;
  trigger.focus();
  trigger.click();
  const show=document.querySelector<HTMLElement>('.show.presenter')!;
  expect(show.getAttribute('aria-label')).toBe('Widok prowadzącego');
  expect(document.activeElement).toBe(show);
  const prev=show.querySelector<HTMLButtonElement>('[data-show=prev]')!;
  const next=show.querySelector<HTMLButtonElement>('[data-show=next]')!;
  const close=show.querySelector<HTMLButtonElement>('[data-show=close]')!;
  const pause=show.querySelector<HTMLButtonElement>('[data-show=clock-pause]')!;
  const reset=show.querySelector<HTMLButtonElement>('[data-show=clock-reset]')!;
  const tab=(el:HTMLElement,shiftKey=false)=>el.dispatchEvent(new KeyboardEvent('keydown',{key:'Tab',shiftKey,bubbles:true,cancelable:true}));
  // The new clock controls are keyboard reachable without breaking the existing navigation or focus trap.
  const order=[pause,reset,prev,next,close];
  let focused:HTMLElement=show;
  for(const control of order){tab(focused);expect(document.activeElement).toBe(control);focused=control;}
  tab(close);expect(document.activeElement).toBe(pause);
  tab(pause,true);expect(document.activeElement).toBe(close);
  for(let i=order.length-1;i>0;i--){tab(order[i],true);expect(document.activeElement).toBe(order[i-1]);}
  expect(show.querySelector('.pv-count')?.textContent).toContain('1 z 2');
  next.click();
  expect(show.querySelector('.pv-count')?.textContent).toContain('2 z 2');
  prev.click();
  expect(show.querySelector('.pv-count')?.textContent).toContain('1 z 2');
  close.click();
  expect(document.querySelector('.show')).toBeNull();
  expect(document.activeElement).toBe(trigger);
});
