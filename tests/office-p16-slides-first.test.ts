import { afterEach, describe, expect, it, vi } from 'vitest';
import JSZip from 'jszip';
import { blankSlide, newDeck, splitClipFrames, type Deck, type El, type Slide } from '../src/slides/model';
import { mountSlides } from '../src/slides/slideapp';
import { exportOdp, importOdp } from '../src/slides/odp';
import { exportPptx, importPptx } from '../src/slides/pptx';
const shape=(id:string,props:Partial<El>={}):El=>({id,type:'text',x:10,y:15,w:100,h:50,paras:[{runs:[{t:id}]}],...props});
function deckOf(...names:string[]):Deck{return {...newDeck(),slides:names.map(name=>({...blankSlide(),els:[shape(name)]}))};}
const tick=async()=>{await Promise.resolve();await Promise.resolve();};
afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();localStorage.clear();vi.useRealTimers();vi.restoreAllMocks();vi.unstubAllGlobals();});
async function launch(deck:Deck){
  localStorage.setItem('obp.slides.draft.v1',JSON.stringify({deck,cur:0}));
  vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
  const root=document.body.appendChild(document.createElement('main'));await mountSlides(root,null);
  const live=()=>((window as any).__slides.deck as Deck);
  const selectSlide=(index:number)=>root.querySelector<HTMLElement>('.thumb[data-i="'+index+'"]')!.click();
  const slideMenu=(label:string,index=0)=>{
    root.querySelector<HTMLElement>('.thumb[data-i="'+index+'"]')!.dispatchEvent(new MouseEvent('contextmenu',{bubbles:true,cancelable:true,button:2,clientX:10,clientY:10}));
    const b=Array.from(document.querySelectorAll<HTMLButtonElement>('.ctxmenu button')).find(e=>e.textContent?.includes(label));expect(b).toBeTruthy();b!.click();
  };
  const submit=async(values:string[])=>{
    const f=root.querySelector<HTMLFormElement>('form.modal')!;expect(f).toBeTruthy();
    for(const [i,v] of values.entries())(f.elements.namedItem('f'+i) as HTMLInputElement|HTMLSelectElement).value=v;
    f.dispatchEvent(new Event('submit',{bubbles:true,cancelable:true}));await tick();
  };
  const play=(presenter=false)=>root.querySelector<HTMLButtonElement>(presenter?'#presenter':'#play')!.click();
  const go=(key:string,target:EventTarget=document)=>target.dispatchEvent(new KeyboardEvent('keydown',{key,cancelable:true,bubbles:true}));
  const show=()=>document.querySelector<HTMLElement>('.showstage')!;
  const overlay=()=>document.querySelector<HTMLElement>('.show')!;
  const control=(name:string)=>overlay().querySelector<HTMLButtonElement>('[data-show="'+name+'"]')!;
  const info=()=>overlay().querySelector<HTMLElement>('[data-role=auto-remaining]')!;
  return {root,live,selectSlide,slideMenu,submit,play,go,show,overlay,control,info};
}
const nativeBoth=async(deck:Deck)=>[await importPptx(await exportPptx(deck)),await importOdp(await exportOdp(deck))];
function secondSplit(props:Partial<Slide>={}):Deck{const deck=deckOf('Pierwszy','Drugi');Object.assign(deck.slides[1],{transition:'split',...props});return deck;}
function showSecond(app:Awaited<ReturnType<typeof launch>>){app.selectSlide(0);app.play();app.go('ArrowRight');}
describe('P16-021–030: transitions and presenter',()=>{
  it('P16-021 sets both split axes; PPTX and ODP retain the native orientation, even on apply all',async()=>{
    const app=await launch(secondSplit());
    app.slideMenu('Oś rozsunięcia',1);await app.submit(['Pozioma (góra i dół)']);
    expect(app.live().slides[1].splitOrientation).toBe('horizontal');
    for(const deck of await nativeBoth(app.live()))expect(deck.slides[1].splitOrientation).toBe('horizontal');
    showSecond(app);expect(app.show().dataset.splitOrientation).toBe('horizontal');
    expect(splitClipFrames('horizontal','out')[0]).toBe('inset(50% 0 50% 0)');
    expect(splitClipFrames('vertical','out')[0]).toBe('inset(0 50% 0 50%)');
    app.go('Escape');
    app.root.querySelector<HTMLButtonElement>('#trans-all')!.click();
    expect(app.live().slides.map(s=>s.splitOrientation)).toEqual(['horizontal','horizontal']);
    // The OOXML schema defaults omitted orientation to horizontal.
    const zip=await JSZip.loadAsync(await exportPptx(app.live()));
    const part='ppt/slides/slide2.xml',xml=(await zip.file(part)!.async('string')).replace(' orient="horz"','');
    zip.file(part,xml);
    expect((await importPptx(await zip.generateAsync({type:'arraybuffer'}))).slides[1].splitOrientation).toBe('horizontal');
  });
  it('P16-022 reverses split motion independently of its axis and preserves that direction natively',async()=>{
    const app=await launch(secondSplit({splitOrientation:'horizontal'}));
    app.slideMenu('Kierunek rozsunięcia',1);await app.submit(['Od krawędzi do środka']);
    expect(app.live().slides[1]).toMatchObject({splitOrientation:'horizontal',splitDirection:'in'});
    for(const deck of await nativeBoth(app.live()))expect(deck.slides[1]).toMatchObject({splitOrientation:'horizontal',splitDirection:'in'});
    showSecond(app);
    expect(app.show().dataset.splitDirection).toBe('in');
    expect(splitClipFrames('horizontal','in')[0]).toMatch(/^polygon/);
    expect(splitClipFrames('horizontal','in')).not.toEqual(splitClipFrames('horizontal','out'));
    app.go('Escape');
    app.root.querySelector<HTMLButtonElement>('#trans-all')!.click();
    expect(app.live().slides.map(s=>s.splitDirection)).toEqual(['in','in']);
    const select=app.root.querySelector<HTMLSelectElement>('#trans')!;select.value='fade';select.dispatchEvent(new Event('change',{bubbles:true}));
    expect(app.live().slides[1].splitDirection).toBeUndefined();
    expect(app.live().slides[1].splitOrientation).toBeUndefined();
  });
  it('P16-023 keeps the automatically timed incoming slide visible for its full dwell time after a slow transition',async()=>{
    const deck=deckOf('Pierwszy','Drugi','Trzeci');Object.assign(deck.slides[1],{transition:'fade',transitionSpeed:'slow',advanceAfter:.5});
    const app=await launch(deck);vi.useFakeTimers();showSecond(app);
    expect(app.show().textContent).toContain('Drugi');
    vi.advanceTimersByTime(1499);expect(app.show().textContent).toContain('Drugi');
    vi.advanceTimersByTime(1);expect(app.show().textContent).toContain('Trzeci');
    app.go('Escape');
  });
  it('P16-024 pauses automatic timing while the tab is hidden and resumes the remainder when visible',async()=>{
    const deck=deckOf('Pierwszy','Drugi');deck.slides[0].advanceAfter=1;
    const visibility=vi.spyOn(document,'visibilityState','get').mockReturnValue('visible');
    const app=await launch(deck);vi.useFakeTimers();app.play();
    vi.advanceTimersByTime(400);visibility.mockReturnValue('hidden');document.dispatchEvent(new Event('visibilitychange'));
    vi.advanceTimersByTime(1000);expect(app.show().textContent).toContain('Pierwszy');
    visibility.mockReturnValue('visible');document.dispatchEvent(new Event('visibilitychange'));
    vi.advanceTimersByTime(599);expect(app.show().textContent).toContain('Pierwszy');
    vi.advanceTimersByTime(1);expect(app.show().textContent).toContain('Drugi');
    app.go('Escape');
  });
  it('P16-025 pauses auto-advance without pausing the presenter clock or restarting the countdown',async()=>{
    const deck=deckOf('Pierwszy','Drugi');deck.slides[0].advanceAfter=1;
    const app=await launch(deck);vi.useFakeTimers();app.play(true);
    vi.advanceTimersByTime(400);app.control('auto-pause').click();vi.advanceTimersByTime(2000);
    expect(app.control('auto-pause').getAttribute('aria-pressed')).toBe('true');
    expect(app.overlay().querySelector('.pv-timer')?.textContent).toBe('00:02');
    expect(app.show().textContent).toContain('Pierwszy');
    app.control('auto-pause').click();vi.advanceTimersByTime(599);expect(app.show().textContent).toContain('Pierwszy');
    vi.advanceTimersByTime(1);expect(app.show().textContent).toContain('Drugi');
    app.go('Escape');
  });
  it('P16-026 reports remaining slide time, wait for animations, and manual slides to the presenter',async()=>{
    const deck=deckOf('Pierwszy','Drugi','Trzeci');deck.slides[0].advanceAfter=2;deck.slides[1].advanceAfter=1;
    deck.slides[1].els[0].anim='appear';
    const app=await launch(deck);vi.useFakeTimers();app.play(true);
    expect(app.info().textContent).toBe('Za 00:02');
    vi.advanceTimersByTime(1000);expect(app.info().textContent).toBe('Za 00:01');
    app.control('auto-pause').click();expect(app.info().textContent).toBe('Wstrzymano: 00:01');
    app.control('auto-pause').click();vi.advanceTimersByTime(1000);
    expect(app.info().textContent).toBe('Oczekuje na animacje');
    app.go('ArrowRight');expect(app.info().textContent).toBe('Za 00:01');
    vi.advanceTimersByTime(1000);expect(app.info().textContent).toBe('Ręczne przejście');app.go('Escape');
  });
  it('P16-027 provides a presenter jump form without sending digits or Enter to slide keyboard navigation',async()=>{
    const deck=deckOf('Pierwszy','Ukryty','Trzeci');deck.slides[1].hidden=true;
    const app=await launch(deck);app.play(true);
    const input=app.overlay().querySelector<HTMLInputElement>('[data-show=slide-number]')!;
    const form=input.form!;
    input.focus();input.value='2';app.go('2',input);app.go('Enter',input);
    expect(app.show().textContent).toContain('Pierwszy');
    form.dispatchEvent(new Event('submit',{bubbles:true,cancelable:true}));
    expect(app.overlay().querySelector('[data-role=show-jump-status]')?.textContent).toContain('widocznego');
    input.value='3';form.dispatchEvent(new Event('submit',{bubbles:true,cancelable:true}));
    expect(app.show().textContent).toContain('Trzeci');
    expect(document.activeElement).toBe(app.overlay());app.go('Escape');
  });
  it('P16-028 allows presenter black and white screen controls and retains auto timing while blanking',async()=>{
    const deck=deckOf('Pierwszy','Drugi');deck.slides[0].advanceAfter=1;
    const app=await launch(deck);vi.useFakeTimers();app.play(true);vi.advanceTimersByTime(400);
    app.control('black').click();expect(app.show().style.visibility).toBe('hidden');
    expect(app.overlay().querySelector<HTMLElement>('.pv-main')?.style.backgroundColor).toBe('black');
    app.control('white').click();expect(app.control('black').getAttribute('aria-pressed')).toBe('false');
    expect(app.control('white').getAttribute('aria-pressed')).toBe('true');
    vi.advanceTimersByTime(1500);expect(app.show().textContent).toContain('Pierwszy');
    app.control('white').click();expect(app.show().style.visibility).toBe('');
    vi.advanceTimersByTime(599);expect(app.show().textContent).toContain('Pierwszy');
    vi.advanceTimersByTime(1);expect(app.show().textContent).toContain('Drugi');app.go('Escape');
  });
  it('P16-029 jumps to adjacent visible slides independently of the animation sequence',async()=>{
    const deck=deckOf('Pierwszy','Ukryty','Trzeci');deck.slides[1].hidden=true;
    deck.slides[0].els[0].anim='fade';deck.slides[0].els.push(shape('Jeszcze',{anim:'appear'}));
    const app=await launch(deck);app.play(true);
    expect(app.show().querySelector<HTMLElement>('[data-id=Pierwszy]')?.style.visibility).toBe('hidden');
    app.control('slide-next').click();expect(app.show().textContent).toContain('Trzeci');
    app.control('slide-prev').click();expect(app.show().querySelector<HTMLElement>('[data-id=Pierwszy]')?.style.visibility).not.toBe('hidden');
    expect(app.show().querySelector<HTMLElement>('[data-id=Jeszcze]')?.style.visibility).not.toBe('hidden');
    app.go('Escape');
  });
  it('P16-030 starts a slideshow in the current window without requesting fullscreen',async()=>{
    const app=await launch(deckOf('Pierwszy','Drugi'));
    const descriptor=Object.getOwnPropertyDescriptor(HTMLElement.prototype,'requestFullscreen');
    const request=vi.fn(async()=>{});
    Object.defineProperty(HTMLElement.prototype,'requestFullscreen',{configurable:true,value:request});
    try{
      app.slideMenu('Pokaz w oknie od tego slajdu',1);
      expect(app.show().textContent).toContain('Drugi');expect(request).not.toHaveBeenCalled();app.go('Escape');
      app.play();expect(request).toHaveBeenCalledTimes(1);app.go('Escape');await tick();
    } finally {
      if(descriptor)Object.defineProperty(HTMLElement.prototype,'requestFullscreen',descriptor);
      else Reflect.deleteProperty(HTMLElement.prototype,'requestFullscreen');
    }
  });
});
