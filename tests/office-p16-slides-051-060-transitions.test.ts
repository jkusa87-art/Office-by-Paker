import { afterEach, describe, expect, it, vi } from 'vitest';
import JSZip from 'jszip';
import { blankSlide, newDeck, maskTransitionFrames, coverOffset, type Deck, type Slide, type MaskTransition, type CoverDirection } from '../src/slides/model';
import { mountSlides } from '../src/slides/slideapp';
import { exportOdp, importOdp } from '../src/slides/odp';
import { exportPptx, importPptx } from '../src/slides/pptx';
const deckOf=():Deck=>({...newDeck(),slides:['Poprzedni','Następny'].map((name):Slide=>({...blankSlide(),els:[{id:name,type:'text',x:10,y:15,w:100,h:50,paras:[{runs:[{t:name}]}]}]}))});
afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();localStorage.clear();vi.useRealTimers();vi.restoreAllMocks();vi.unstubAllGlobals();});
async function launch(deck=deckOf()){
  localStorage.setItem('obp.slides.draft.v1',JSON.stringify({deck,cur:0}));
  vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
  const root=document.body.appendChild(document.createElement('main'));await mountSlides(root,null);
  const live=()=>((window as any).__slides.deck as Deck);
  const select=(index:number)=>root.querySelector<HTMLElement>('.thumb[data-i="'+index+'"]')!.click();
  const transition=(v:Slide['transition'])=>{const el=root.querySelector<HTMLSelectElement>('#trans')!;el.value=v??'';expect(el.value).toBe(v??'');el.dispatchEvent(new Event('change',{bubbles:true}));};
  const menu=(label:string)=>{
    root.querySelector<HTMLElement>('.thumb[data-i="1"]')!.dispatchEvent(new MouseEvent('contextmenu',{bubbles:true,cancelable:true,button:2,clientX:10,clientY:10}));
    const b=Array.from(document.querySelectorAll<HTMLButtonElement>('.ctxmenu button')).find(e=>e.textContent?.includes(label));expect(b).toBeTruthy();b!.click();
  };
  const submit=async(v:string)=>{const f=root.querySelector<HTMLFormElement>('form.modal')!;expect(f).toBeTruthy();(f.elements.namedItem('f0') as HTMLInputElement|HTMLSelectElement).value=v;f.dispatchEvent(new Event('submit',{bubbles:true,cancelable:true}));await Promise.resolve();await Promise.resolve();};
  const key=(key:string)=>document.dispatchEvent(new KeyboardEvent('keydown',{key,bubbles:true,cancelable:true}));
  const showSecond=()=>{select(0);root.querySelector<HTMLButtonElement>('#play')!.click();key('ArrowRight');};
  const box=()=>document.querySelector<HTMLElement>('.showstage')!;
  return {root,live,select,transition,menu,submit,key,showSecond,box};
}
const nativeBoth=async(deck:Deck)=>[await importPptx(await exportPptx(deck)),await importOdp(await exportOdp(deck))];
const xmlOf=async(deck:Deck)=>{
  const pptx=await JSZip.loadAsync(await exportPptx(deck)),odp=await JSZip.loadAsync(await exportOdp(deck));
  return [(await pptx.file('ppt/slides/slide2.xml')!.async('string')),(await odp.file('content.xml')!.async('string'))];
};
function assertPreview(app:Awaited<ReturnType<typeof launch>>,tr:NonNullable<Slide['transition']>){
  app.showSecond();expect(app.box().classList.contains('tr-'+tr)).toBe(true);
  expect(app.box().textContent).toContain('Następny');
  const below=document.querySelector<HTMLElement>('.transition-underlay')!;
  expect(below.textContent).toContain('Poprzedni');
  expect(below.getAttribute('aria-hidden')).toBe('true');expect(below.hasAttribute('inert')).toBe(true);
  expect(app.box().style.animationName==='paker-mask-transition'||typeof app.box().animate==='function').toBe(true);
}
const masks:[string,MaskTransition,string,string][]=[
  ['P16-051','circle','ellipseWipe','circle'],
  ['P16-052','diamond','irisWipe','diamond'],
  ['P16-053','plus','fourBoxWipe','cornersOut'],
  ['P16-054','blinds','blindsWipe','vertical'],
  ['P16-055','checker','checkerBoardWipe','down'],
  ['P16-056','randomBar','randomBarWipe','vertical'],
  ['P16-057','dissolve','dissolve','default'],
  ['P16-058','wedge','fanWipe','centerTop'],
  ['P16-059','wheel','pinWheelWipe','eightBlade'],
];
describe('P16-051–060: ten editable native transition effects',()=>{
  for(const [id,tr,odfType,odfSubtype] of masks)it(id+' creates, saves, imports, and actually plays '+tr,async()=>{
    const app=await launch();app.select(1);app.transition(tr);
    const pattern=tr==='blinds'||tr==='checker'||tr==='randomBar';
    if(pattern){app.menu('Orientacja wzoru');await app.submit('Pionowa');expect(app.live().slides[1].patternOrientation).toBe('vertical');}
    if(tr==='wheel'){app.menu('Liczba sektorów');await app.submit('8');expect(app.live().slides[1].wheelSpokes).toBe(8);}
    expect(app.live().slides[1].transition).toBe(tr);
    const [pptx,odp]=await xmlOf(app.live());
    expect(pptx).toContain('<p:'+tr+(pattern?' dir="vert"':tr==='wheel'?' spokes="8"':'')+'/>');
    expect(odp).toContain('smil:type="'+odfType+'" smil:subtype="'+odfSubtype+'"');
    for(const d of await nativeBoth(app.live())){
      expect(d.slides[1].transition).toBe(tr);
      if(pattern)expect(d.slides[1].patternOrientation).toBe('vertical');
      if(tr==='wheel')expect(d.slides[1].wheelSpokes).toBe(8);
    }
    const frames=maskTransitionFrames(tr,pattern?'vertical':'horizontal',tr==='wheel'?8:4);
    expect(frames.length).toBeGreaterThan(1);expect(frames[0]).not.toBe(frames.at(-1));
    expect(new Set(frames.map(f=>f.split(',').length)).size).toBe(1);
    if(pattern)expect(maskTransitionFrames(tr,'horizontal')).not.toEqual(frames);
    if(tr==='wheel')expect(maskTransitionFrames(tr,'horizontal',1)).not.toEqual(frames);
    vi.useFakeTimers();assertPreview(app,tr);
    if(pattern)expect(app.box().dataset.patternOrientation).toBe('vertical');
    if(tr==='wheel')expect(app.box().dataset.wheelSpokes).toBe('8');
    // Underlying previous frame is removed on normal completion, not retained as an interactive duplicate.
    vi.advanceTimersByTime(700);expect(document.querySelector('.transition-underlay')).toBeNull();
    app.key('Escape');
    app.root.querySelector<HTMLButtonElement>('#trans-all')!.click();
    expect(app.live().slides.map(s=>s.transition)).toEqual([tr,tr]);
    if(pattern)expect(app.live().slides.map(s=>s.patternOrientation)).toEqual(['vertical','vertical']);
    if(tr==='wheel')expect(app.live().slides.map(s=>s.wheelSpokes)).toEqual([8,8]);
    app.transition('fade');expect(app.live().slides[1].patternOrientation).toBeUndefined();expect(app.live().slides[1].wheelSpokes).toBeUndefined();
  });
  it('P16-060 covers the previous frame with native diagonal and cardinal slide directions',async()=>{
    const app=await launch();app.select(1);app.transition('cover');app.menu('Kierunek nasuwania');await app.submit('W lewo i w górę');
    expect(app.live().slides[1].coverDirection).toBe('up-left');
    const [pptx,odp]=await xmlOf(app.live());
    expect(pptx).toContain('<p:cover dir="lu"/>');
    expect(odp).toContain('smil:type="slideWipe" smil:subtype="fromBottomRight"');
    for(const d of await nativeBoth(app.live()))expect(d.slides[1]).toMatchObject({transition:'cover',coverDirection:'up-left'});
    expect(coverOffset('up-left')).toBe('translate(100%,100%)');
    expect(coverOffset('down-right')).toBe('translate(-100%,-100%)');
    expect(coverOffset('left')).toBe('translate(100%,0%)');
    vi.useFakeTimers();assertPreview(app,'cover');expect(app.box().dataset.coverDirection).toBe('up-left');
    app.key('b');expect(document.querySelector<HTMLElement>('.transition-underlay')?.style.visibility).toBe('hidden');
    app.key('b');expect(document.querySelector<HTMLElement>('.transition-underlay')?.style.visibility).toBe('');
    app.key('Escape');expect(document.querySelector('.transition-underlay')).toBeNull();
    app.root.querySelector<HTMLButtonElement>('#trans-all')!.click();
    expect(app.live().slides.map(s=>s.coverDirection)).toEqual(['up-left','up-left']);
    app.transition('fade');expect(app.live().slides[1].coverDirection).toBeUndefined();
    vi.useRealTimers();
    // Every direction has an actual native mapping; this also checks default omitted in the model.
    for(const direction of ['left','right','up','down','up-left','up-right','down-left','down-right'] as CoverDirection[]){
      const deck=deckOf();Object.assign(deck.slides[1],{transition:'cover',coverDirection:direction});
      for(const d of await nativeBoth(deck))expect(d.slides[1].coverDirection??'left').toBe(direction);
    }
  });
});
