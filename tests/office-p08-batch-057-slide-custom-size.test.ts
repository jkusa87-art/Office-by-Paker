import { afterEach,expect,it,vi } from 'vitest';
import { mountSlides } from '../src/slides/slideapp';
import { newDeck } from '../src/slides/model';

afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();localStorage.clear();vi.unstubAllGlobals();});
it('shows actual nonpreset text box sizes rather than an empty toolbar value',async()=>{
  vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
  const deck=newDeck();
  deck.slides[0].els[0].paras=[{runs:[{t:'Title',size:54}]}];
  localStorage.setItem('obp.slides.draft.v1',JSON.stringify({deck,cur:0}));
  const root=document.body.appendChild(document.createElement('main')); await mountSlides(root,null);
  root.querySelector('#stage .sel-el')!.dispatchEvent(new MouseEvent('contextmenu',{bubbles:true,cancelable:true}));
  const size=root.querySelector<HTMLSelectElement>('#size')!;
  expect(size.value).toBe('54');
  expect(size.selectedOptions[0].textContent).toBe('54');
});
