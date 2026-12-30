import { afterEach, describe, expect, it, vi } from 'vitest';
import { animationElements, blankSlide, newDeck, type Deck, type El } from '../src/slides/model';
import { mountSlides } from '../src/slides/slideapp';
import { exportOdp, importOdp } from '../src/slides/odp';
import { exportPptx, importPptx } from '../src/slides/pptx';
const clean=():Deck=>({...newDeck(),slides:[blankSlide()]});
const shape=(id:string,props:Partial<El>={}):El=>({id,type:'text',x:10,y:15,w:100,h:50,paras:[{runs:[{t:id}]}],...props});
const png='iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+a0uUAAAAASUVORK5CYII=';
const imageDeck=()=>{const deck=clean();deck.media.img='data:image/png;base64,'+png;deck.slides[0].els=[shape('p',{type:'image',img:'img',paras:undefined,alt:'Illustration'})];return deck;};
const tick=async()=>{await Promise.resolve();await Promise.resolve();};
afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();localStorage.clear();vi.useRealTimers();vi.unstubAllGlobals();});
async function launch(deck:Deck){
  localStorage.setItem('obp.slides.draft.v1',JSON.stringify({deck,cur:0}));
  vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
  const root=document.body.appendChild(document.createElement('main'));await mountSlides(root,null);
  const el=()=>((window as any).__slides.deck.slides[0].els[0] as El);
  const stage=()=>root.querySelector<HTMLElement>('#stage')!;
  const rendered=()=>stage().querySelector<HTMLElement>('.sel-el:not(.mst)')!;
  const menu=(label:string,index=0)=>{
    Array.from(stage().querySelectorAll<HTMLElement>('.sel-el:not(.mst)'))[index].dispatchEvent(new MouseEvent('contextmenu',{bubbles:true,cancelable:true,button:2,clientX:10,clientY:10}));
    const b=Array.from(document.querySelectorAll<HTMLButtonElement>('.ctxmenu button')).find(e=>e.textContent?.includes(label));expect(b).toBeTruthy();b!.click();
  };
  const slideMenu=(label:string,index=0)=>{
    const thumb=root.querySelector<HTMLElement>('.thumb[data-i="'+index+'"]')!;
    thumb.dispatchEvent(new MouseEvent('contextmenu',{bubbles:true,cancelable:true,button:2,clientX:10,clientY:10}));
    const b=Array.from(document.querySelectorAll<HTMLButtonElement>('.ctxmenu button')).find(e=>e.textContent?.includes(label));expect(b).toBeTruthy();b!.click();
  };
  const submit=async(values:string[])=>{
    const f=root.querySelector<HTMLFormElement>('form.modal')!;expect(f).toBeTruthy();
    for(const [i,v] of values.entries())(f.elements.namedItem('f'+i) as HTMLInputElement|HTMLSelectElement).value=v;
    f.dispatchEvent(new Event('submit',{bubbles:true,cancelable:true}));await tick();
  };
  const undo=()=>document.dispatchEvent(new KeyboardEvent('keydown',{key:'z',ctrlKey:true,cancelable:true,bubbles:true}));
  const live=()=>((window as any).__slides.deck as Deck);
  const play=(presenter=false)=>{root.querySelector<HTMLButtonElement>(presenter?'#presenter':'#play')!.click();};
  const go=(key:string)=>document.dispatchEvent(new KeyboardEvent('keydown',{key,cancelable:true,bubbles:true}));
  const show=()=>document.querySelector<HTMLElement>('.showstage')!;
  return {root,el,rendered,menu,slideMenu,submit,undo,live,play,go,show};
}
const two=(effects:Partial<Deck['slides'][number]>={}):Deck=>{
  const deck=clean();deck.slides[0].els=[shape('First')];
  deck.slides.push({...blankSlide(),els:[shape('Second')],...effects});return deck;
};
const cross=async(deck:Deck)=>importOdp(await exportOdp(await importPptx(await exportPptx(deck))));
const selectSlide=(app:Awaited<ReturnType<typeof launch>>,index:number)=>app.root.querySelector<HTMLElement>('.thumb[data-i="'+index+'"]')!.click();
const selectTransition=(app:Awaited<ReturnType<typeof launch>>,value:string)=>{
  const select=app.root.querySelector<HTMLSelectElement>('#trans')!;select.value=value;select.dispatchEvent(new Event('change',{bubbles:true}));
};
const showSecond=(app:Awaited<ReturnType<typeof launch>>)=>{selectSlide(app,0);app.play();app.go('ArrowRight');};
describe('P15 slideshow and animation improvements 011–020',()=>{
  it('P15-011 edits native transition speed and applies the duration in playback',async()=>{
    const app=await launch(two({transition:'fade'}));
    app.slideMenu('Szybkość przejścia',1);await app.submit(['Wolne']);
    expect(app.live().slides[1].transitionSpeed).toBe('slow');
    expect((await cross(app.live())).slides[1]).toMatchObject({transition:'fade',transitionSpeed:'slow'});
    showSecond(app);expect(app.show().dataset.transitionSpeed).toBe('slow');
    expect(app.show().style.animationDuration).toBe('1000ms');
    app.go('Escape');
  });
  it('P15-012 edits and preserves the native direction of a slide push rather than always pushing left',async()=>{
    const app=await launch(two({transition:'push'}));
    app.slideMenu('Kierunek przejścia',1);await app.submit(['Z góry do dołu']);
    expect(app.live().slides[1].transitionDirection).toBe('down');
    expect((await cross(app.live())).slides[1]).toMatchObject({transition:'push',transitionDirection:'down'});
    showSecond(app);expect(app.show().classList.contains('tr-push')).toBe(true);
    expect(app.show().dataset.transitionDirection).toBe('down');app.go('Escape');
  });
  it('P15-013 creates a distinct editable native wipe transition and does not flatten it to push',async()=>{
    const app=await launch(two());selectSlide(app,1);selectTransition(app,'wipe');
    expect(app.live().slides[1].transition).toBe('wipe');
    expect((await cross(app.live())).slides[1].transition).toBe('wipe');
    showSecond(app);expect(app.show().classList.contains('tr-wipe')).toBe(true);
    expect(app.show().classList.contains('tr-push')).toBe(false);app.go('Escape');
  });
  it('P15-014 creates a distinct center-opening split transition in both native formats and slideshow',async()=>{
    const app=await launch(two());selectSlide(app,1);selectTransition(app,'split');
    expect(app.live().slides[1].transition).toBe('split');
    expect((await cross(app.live())).slides[1].transition).toBe('split');
    showSecond(app);expect(app.show().classList.contains('tr-split')).toBe(true);
    expect(app.show().classList.contains('tr-push')).toBe(false);app.go('Escape');
  });
  it('P15-015 sets automatic native slide advancement even without an effect and pauses timing during blank screen',async()=>{
    const app=await launch(two());app.slideMenu('Automatyczne przejście');await app.submit(['1']);
    expect(app.live().slides[0].advanceAfter).toBe(1);
    expect((await cross(app.live())).slides[0].advanceAfter).toBe(1);
    vi.useFakeTimers();app.play();
    expect(app.show().textContent).toContain('First');
    vi.advanceTimersByTime(400);app.go('b');vi.advanceTimersByTime(500);
    expect(app.show().textContent).toContain('First');
    app.go('b');vi.advanceTimersByTime(599);expect(app.show().textContent).toContain('First');
    vi.advanceTimersByTime(1);expect(app.show().textContent).toContain('Second');
    app.go('Escape');
    // Timed advancement must not skip an entrance awaiting its click, or
    // jump away during the last entrance animation itself.
    Object.assign(app.live().slides[0].els[0],{anim:'fade',animDuration:500});
    selectSlide(app,0);app.play();
    vi.advanceTimersByTime(2000);expect(app.show().textContent).toContain('First');
    app.go('ArrowRight');vi.advanceTimersByTime(1499);expect(app.show().textContent).toContain('First');
    vi.advanceTimersByTime(1);expect(app.show().textContent).toContain('Second');app.go('Escape');
  });
  it('P15-016 edits entrance effect duration in seconds, preserving milliseconds in native PPTX/ODP and playback',async()=>{
    const deck=clean();deck.slides[0].els=[shape('Animated',{anim:'fade'})];const app=await launch(deck);
    app.menu('Czas trwania animacji');await app.submit(['1,25']);
    expect(app.el().animDuration).toBe(1250);
    expect((await cross(app.live())).slides[0].els[0].animDuration).toBe(1250);
    app.play();app.go('ArrowRight');
    expect(app.show().querySelector<HTMLElement>('.sel-el')?.style.animationDuration).toBe('1250ms');
    app.go('Escape');
  });
  it('P15-017 changes click animation order independently of z-order and preserves the sequence in native formats',async()=>{
    const deck=clean();deck.slides[0].els=[shape('A',{anim:'fade'}),shape('B',{anim:'wipe'})];const app=await launch(deck);
    app.menu('Kolejność animacji',1);await app.submit(['1']);
    const els=app.live().slides[0].els;
    expect(els.map(e=>e.id)).toEqual(['A','B']);
    expect(animationElements(els).map(e=>e.id)).toEqual(['B','A']);
    const converted=await cross(app.live());
    expect(animationElements(converted.slides[0].els).map(e=>e.paras?.[0].runs[0].t)).toEqual(['B','A']);
    app.undo();expect(animationElements(app.live().slides[0].els).map(e=>e.id)).toEqual(['A','B']);
  });
  it('P15-018 independently sets object wipe entrance direction and preserves native effect and playback metadata',async()=>{
    const deck=clean();deck.slides[0].els=[shape('Wipe',{anim:'wipe'})];const app=await launch(deck);
    app.menu('Kierunek animacji');await app.submit(['Od dołu']);
    expect(app.el().animDirection).toBe('bottom');
    expect((await cross(app.live())).slides[0].els[0]).toMatchObject({anim:'wipe',animDirection:'bottom'});
    app.play();app.go('ArrowRight');
    expect(app.show().querySelector<HTMLElement>('.sel-el')?.dataset.animDirection).toBe('bottom');
    app.go('Escape');
  });
  it('P15-019 independently edits the direction of native zoom transition and preserves reverse zoom',async()=>{
    const app=await launch(two({transition:'zoom'}));
    app.slideMenu('Kierunek powiększenia',1);await app.submit(['Pomniejszenie']);
    expect(app.live().slides[1].zoomDirection).toBe('out');
    expect((await cross(app.live())).slides[1]).toMatchObject({transition:'zoom',zoomDirection:'out'});
    showSecond(app);expect(app.show().dataset.zoomDirection).toBe('out');
    app.go('Escape');
  });
  it('P15-020 pauses, resets and resumes the presenter clock while leaving the current slide unchanged',async()=>{
    const app=await launch(two());vi.useFakeTimers();app.play(true);
    const overlay=document.querySelector<HTMLElement>('.show.presenter')!;
    const clock=overlay.querySelector<HTMLElement>('.pv-timer')!;
    const pause=overlay.querySelector<HTMLButtonElement>('[data-show=clock-pause]')!;
    const reset=overlay.querySelector<HTMLButtonElement>('[data-show=clock-reset]')!;
    vi.advanceTimersByTime(2000);expect(clock.textContent).toBe('00:02');
    pause.click();vi.advanceTimersByTime(3000);expect(clock.textContent).toBe('00:02');
    reset.click();expect(clock.textContent).toBe('00:00');
    pause.click();vi.advanceTimersByTime(1000);expect(clock.textContent).toBe('00:01');
    expect(app.show().textContent).toContain('First');app.go('Escape');
    expect(document.querySelector('.show.presenter')).toBeNull();
  });
});
