import { afterEach, expect, it, vi } from 'vitest';
import { mountSlides } from '../src/slides/slideapp';
import { exportPptx, importPptx } from '../src/slides/pptx';
import { exportOdp, importOdp } from '../src/slides/odp';
import { type Deck, newDeck, contentSlide, fitSlideTemplate } from '../src/slides/model';

afterEach(() => {
  window.dispatchEvent(new Event('paker:leave'));
  document.body.replaceChildren(); localStorage.clear();
  vi.restoreAllMocks(); vi.unstubAllGlobals();
});
async function setup() {
  vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
  vi.stubGlobal('paker',{saveDocument:vi.fn().mockResolvedValue(true)});
  const root = document.body.appendChild(document.createElement('main'));
  await mountSlides(root,null);
  const current = () => (window as any).__slides.deck as Deck;
  return {root,current};
}
it('P03-044: new slide layouts fit portrait slides, preserving geometry in PPTX and ODP', async () => {
  const {root,current} = await setup();
  const deck=current();
  deck.w=400; deck.h=720;
  const original=JSON.stringify(deck.slides[0]);
  const layout=root.querySelector<HTMLSelectElement>('#layout')!;
  layout.value='content'; layout.dispatchEvent(new Event('change'));
  const d=current();
  expect(d.slides).toHaveLength(2);
  expect(JSON.stringify(d.slides[0])).toBe(original);
  for(const el of d.slides[1].els) {
    expect(el.x).toBeGreaterThanOrEqual(0);
    expect(el.y).toBeGreaterThanOrEqual(0);
    expect(el.x+el.w).toBeLessThanOrEqual(400);
    expect(el.y+el.h).toBeLessThanOrEqual(720);
  }
  expect(d.slides[1].els[0].paras![0].runs[0].size).toBeCloseTo(40*400/960);
  for(const [save,open] of [[exportPptx,importPptx],[exportOdp,importOdp]] as const) {
    const back=await open(await save(d));
    expect(back.slides).toHaveLength(2);
    expect(back.slides[1].els[0].w).toBeCloseTo(d.slides[1].els[0].w,0);
  }
  const ordinary=newDeck(); ordinary.slides=[contentSlide()];
  const expected=JSON.stringify(ordinary.slides[0]);
  fitSlideTemplate(ordinary.slides[0],960,540);
  expect(JSON.stringify(ordinary.slides[0])).toBe(expected);
});
it('P03-045: inserting from the slide context menu retains section and theme, with undo/redo', async () => {
  const {root,current}=await setup();
  const deck=current();
  deck.slides[0].section={id:'a',name:'Rozdział'};
  deck.slides[0].bg='#1a202c';
  root.querySelector<HTMLElement>('.thumb[data-i="0"]')!.dispatchEvent(new MouseEvent('contextmenu',{bubbles:true,cancelable:true}));
  const menu=Array.from(document.querySelectorAll<HTMLButtonElement>('.ctxmenu button'));
  const button=menu.find(b=>b.textContent?.includes('Nowy slajd: tytuł i punkty'));
  expect(button).toBeDefined(); button!.click();
  expect(current().slides).toHaveLength(2);
  expect(current().slides[1].section).toEqual({id:'a',name:'Rozdział'});
  expect(current().slides[1].bg).toBe('#1a202c');
  root.querySelector<HTMLButtonElement>('#undo')!.click();
  expect(current().slides).toHaveLength(1);
  root.querySelector<HTMLButtonElement>('#redo')!.click();
  expect(current().slides[1].section?.id).toBe('a');
});
