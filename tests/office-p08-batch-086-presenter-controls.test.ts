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
  const control=(name:string)=>show.querySelector<HTMLElement>('[data-show="'+name+'"]')!;
  const prev=control('prev'),next=control('next'),close=control('close');
  const tab=(el:HTMLElement,shiftKey=false)=>el.dispatchEvent(new KeyboardEvent('keydown',{key:'Tab',shiftKey,bubbles:true,cancelable:true}));
  // Preserve the five historical stops in exactly their old order. The
  // intentionally added P16 controls must follow them before wrapping; the
  // old five-element-only assertion would make every new control unreachable.
  const legacy=['clock-pause','clock-reset','prev','next','close'];
  const tail=['slide-prev','slide-next','slide-first','slide-last','slide-number','jump','black','white','auto-pause','notes-toggle','notes-size'];
  const all=[...legacy,...tail];
  expect([...show.querySelectorAll<HTMLElement>('button[data-show],input[data-show]')].map(e=>e.dataset.show)).toEqual(all);
  const verifyCycle=(excluded:string[])=>{
    const order=all.filter(name=>!excluded.includes(name)).map(control);
    expect(order.slice(0,5)).toEqual(legacy.map(control));
    expect(excluded.every(name=>(control(name) as HTMLButtonElement|HTMLInputElement).disabled)).toBe(true);
    expect(order.every(el=>!(el as HTMLButtonElement|HTMLInputElement).disabled)).toBe(true);
    show.focus();
    let focused:HTMLElement=show;
    for(const el of order){expect(el).toBeTruthy();tab(focused);expect(document.activeElement).toBe(el);focused=el;}
    tab(order.at(-1)!);expect(document.activeElement).toBe(order[0]);
    tab(order[0],true);expect(document.activeElement).toBe(order.at(-1));
    for(let i=order.length-1;i>0;i--){tab(order[i],true);expect(document.activeElement).toBe(order[i-1]);}
  };
  expect(show.querySelector('.pv-count')?.textContent).toContain('1 z 2');
  verifyCycle(['slide-first']);
  // Concealing notes must remove the unavailable font slider from the trap;
  // every other control remains reachable and the wrap follows the last one.
  control('notes-toggle').click();
  verifyCycle(['slide-first','notes-size']);
  control('notes-toggle').click();
  verifyCycle(['slide-first']);
  // At the last visible slide, first becomes available and last is disabled.
  next.click();
  expect(show.querySelector('.pv-count')?.textContent).toContain('2 z 2');
  verifyCycle(['slide-last']);
  prev.click();
  expect(show.querySelector('.pv-count')?.textContent).toContain('1 z 2');
  verifyCycle(['slide-first']);
  close.click();
  expect(document.querySelector('.show')).toBeNull();
  expect(document.activeElement).toBe(trigger);
});
