import { afterEach,expect,it,vi } from 'vitest';
import { htmlToParas,parasToHtml,mountSlides } from '../src/slides/slideapp';
import { newDeck } from '../src/slides/model';
import { exportPptx,importPptx } from '../src/slides/pptx';
import { exportOdp,importOdp } from '../src/slides/odp';

afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();localStorage.clear();vi.unstubAllGlobals();});
it('keeps imported custom font families through editing, toolbar selection and file roundtrips',async()=>{
  const deck=newDeck();
  deck.slides[0].els[0].paras=[{runs:[{t:'Custom font',font:'Noto Sans',size:24}]}];
  const box=document.body.appendChild(document.createElement('div'));
  box.innerHTML=parasToHtml(deck.slides[0].els[0].paras!);
  expect(htmlToParas(box)[0].runs[0].font).toBe('Noto Sans');
  deck.slides[0].els[0].paras=htmlToParas(box); box.remove();
  for(const copy of [await importPptx(await exportPptx(deck)),await importOdp(await exportOdp(deck))]) {
    expect(copy.slides[0].els[0].paras?.[0].runs[0].font).toBe('Noto Sans');
  }
  vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
  localStorage.setItem('obp.slides.draft.v1',JSON.stringify({deck,cur:0}));
  const root=document.body.appendChild(document.createElement('main'));await mountSlides(root,null);
  root.querySelector('#stage .sel-el')!.dispatchEvent(new MouseEvent('contextmenu',{bubbles:true,cancelable:true}));
  expect(root.querySelector<HTMLSelectElement>('#font')!.value).toBe('Noto Sans');
});
