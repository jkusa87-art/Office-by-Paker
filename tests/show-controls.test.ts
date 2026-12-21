import { expect, it, vi } from 'vitest';
import { mountSlides } from '../src/slides/slideapp';

it('controls presentation, jumps by number and protects notes from accidental clicks', async () => {
  const root = document.body.appendChild(document.createElement('main'));
  vi.stubGlobal('matchMedia', () => ({matches:false,addEventListener(){},removeEventListener(){}}));
  const key = (key:string, options:KeyboardEventInit = {}) =>
    document.dispatchEvent(new KeyboardEvent('keydown',{key,bubbles:true,...options}));
  const query = (sel:string) => document.querySelector<HTMLElement>(sel)!;
  try {
    await mountSlides(root,null);
    const before = query('#thumbs').childElementCount;
    key('m',{ctrlKey:true});
    expect(query('#thumbs').childElementCount).toBe(before+1);
    key('F5',{shiftKey:true});
    const second = query('.showstage').textContent;
    key('Escape'); key('F5');
    const first = query('.showstage').textContent;
    expect(first).not.toBe(second);
    key('2'); key('Enter');
    expect(query('.showstage').textContent).toBe(second);
    key('b'); expect(query('.showstage').style.visibility).toBe('hidden');
    key('w'); expect(query('.show').style.backgroundColor).toBe('white');
    key('w'); expect(query('.showstage').style.visibility).toBe('');
    const touch = (type:string,x:number) => {
      const point = {clientX:x,clientY:100};
      query('.show').dispatchEvent(Object.assign(new Event(type),{touches:type==='touchstart'?[point]:[],changedTouches:[point]}));
    };
    touch('touchstart',50); touch('touchend',220);
    expect(query('.showstage').textContent).toBe(first);
    window.dispatchEvent(new Event('resize'));
    expect(query('.showstage').textContent).toBe(first);
    key('Escape'); query('#presenter').click();
    const count = query('.pv-count').textContent;
    query('.pv-notes').click();
    expect(query('.pv-count').textContent).toBe(count);
    key('Escape');
    const words = ['slajd numer 2','pokaz od bieżącego slajdu','odgłosy sali','poprzedni slajd','stop'];
    vi.stubGlobal('SpeechRecognition', class {
      onresult!: (event:unknown)=>void;
      onend!: ()=>void;
      start() { queueMicrotask(() => {
        this.onresult({results:[[{transcript:words.shift() ?? 'stop'}]]}); this.onend();
      }); }
      abort(){this.onend();}
    });
    const deck = () => JSON.stringify((window as any).__slides.deck);
    const original = deck();
    query('#voice').click();
    await vi.waitFor(() => expect(words.length).toBe(0));
    expect(query('.showstage').textContent).toBe(first);
    expect(deck()).toBe(original);
    key('Escape');
  } finally {
    window.dispatchEvent(new Event('paker:leave'));
    root.remove(); vi.unstubAllGlobals();
  }
});
