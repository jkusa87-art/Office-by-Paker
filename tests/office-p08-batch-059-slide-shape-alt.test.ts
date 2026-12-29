import { afterEach,expect,it,vi } from 'vitest';
import { mountSlides } from '../src/slides/slideapp';
import { newDeck,type Deck } from '../src/slides/model';
import * as ui from '../src/ui';
import { exportPptx,importPptx } from '../src/slides/pptx';
import { exportOdp,importOdp } from '../src/slides/odp';

afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();localStorage.clear();vi.restoreAllMocks();vi.unstubAllGlobals();});
it('allows editing a plain shape description and exposes the accessible name without hiding its text',async()=>{
  vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
  const deck=newDeck();
  deck.slides[0].els=[{id:'a',type:'rect',x:10,y:15,w:100,h:50,fill:'#123456',alt:'Old',paras:[{runs:[{t:'Label'}]}]}];
  localStorage.setItem('obp.slides.draft.v1',JSON.stringify({deck,cur:0}));
  const root=document.body.appendChild(document.createElement('main'));await mountSlides(root,null);
  const el=root.querySelector<HTMLElement>('#stage .sel-el')!;
  expect(el.getAttribute('role')).toBe('group');expect(el.getAttribute('aria-label')).toBe('Old');
  expect(el.textContent).toContain('Label');
  vi.spyOn(ui,'dialog').mockResolvedValue(['New description']);
  el.dispatchEvent(new MouseEvent('contextmenu',{bubbles:true,cancelable:true}));
  const item=Array.from(document.querySelectorAll<HTMLButtonElement>('.ctxmenu button')).find(b=>b.textContent?.includes('Tekst alternatywny'));
  expect(item).toBeDefined();item!.click();
  await vi.waitFor(()=>expect(root.querySelector('#stage .sel-el')?.getAttribute('aria-label')).toBe('New description'));
  const current=(window as any).__slides.deck as Deck;
  for(const back of [await importPptx(await exportPptx(current)),await importOdp(await exportOdp(current))]) {
    expect(back.slides[0].els[0].alt).toBe('New description');
  }
});
