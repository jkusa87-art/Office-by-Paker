import { afterEach,expect,it,vi } from 'vitest';
import { mountSlides } from '../src/slides/slideapp';
import { newDeck,type Deck } from '../src/slides/model';

afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();localStorage.clear();vi.unstubAllGlobals();});
it('applies the selected font size to text entered directly in a paragraph or styled elements',async()=>{
  vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
  localStorage.setItem('obp.slides.draft.v1',JSON.stringify({deck:newDeck(),cur:0}));
  const root=document.body.appendChild(document.createElement('main'));await mountSlides(root,null);
  root.querySelector('#stage .sel-el')!.dispatchEvent(new MouseEvent('dblclick',{bubbles:true}));
  const editor=root.querySelector<HTMLElement>('#stage .txt.editing')!;
  editor.innerHTML='<p>Direct <em>Emphasis </em><span>Span</span></p>';
  const size=root.querySelector<HTMLSelectElement>('#size')!;
  size.value='32';size.dispatchEvent(new Event('change'));
  document.dispatchEvent(new KeyboardEvent('keydown',{key:'Escape',bubbles:true,cancelable:true}));
  const deck=(window as any).__slides.deck as Deck;
  const runs=deck.slides[0].els[0].paras![0].runs;
  expect(runs.map(r=>r.t).join('')).toBe('Direct Emphasis Span');
  expect(runs.every(r=>r.size===32)).toBe(true);
});
