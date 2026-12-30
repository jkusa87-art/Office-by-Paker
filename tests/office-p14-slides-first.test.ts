import { afterEach, describe, expect, it, vi } from 'vitest';
import { blankSlide, newDeck, isPolygon, canFlip, safeObjectName, type Deck, type El } from '../src/slides/model';
import { paintSlide, mountSlides } from '../src/slides/slideapp';
import { exportOdp, importOdp } from '../src/slides/odp';
import { exportPptx, importPptx } from '../src/slides/pptx';
import JSZip from 'jszip';
const clean=():Deck=>({...newDeck(),slides:[blankSlide()]});
const shape=(id:string,props:Partial<El>={}):El=>({id,type:'text',x:10,y:15,w:100,h:50,paras:[{runs:[{t:id}]}],...props});
const png='iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+a0uUAAAAASUVORK5CYII=';
const imageDeck=()=>{const deck=clean();deck.media.img='data:image/png;base64,'+png;deck.slides[0].els=[shape('p',{type:'image',img:'img',paras:undefined,alt:'Illustration'})];return deck;};
const tick=async()=>{await Promise.resolve();await Promise.resolve();};
afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();localStorage.clear();vi.unstubAllGlobals();});
async function launch(deck:Deck){
  localStorage.setItem('obp.slides.draft.v1',JSON.stringify({deck,cur:0}));
  vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
  const root=document.body.appendChild(document.createElement('main'));await mountSlides(root,null);
  const el=()=>((window as any).__slides.deck.slides[0].els[0] as El);
  const stage=()=>root.querySelector<HTMLElement>('#stage')!;
  const rendered=()=>stage().querySelector<HTMLElement>('.sel-el:not(.mst)')!;
  const menu=(label:string)=>{
    rendered().dispatchEvent(new MouseEvent('contextmenu',{bubbles:true,cancelable:true,button:2,clientX:10,clientY:10}));
    const b=Array.from(document.querySelectorAll<HTMLButtonElement>('.ctxmenu button')).find(e=>e.textContent?.includes(label));expect(b).toBeTruthy();b!.click();
  };
  const submit=async(values:string[])=>{
    const f=root.querySelector<HTMLFormElement>('form.modal')!;expect(f).toBeTruthy();
    for(const [i,v] of values.entries())(f.elements.namedItem('f'+i) as HTMLInputElement|HTMLSelectElement).value=v;
    f.dispatchEvent(new Event('submit',{bubbles:true,cancelable:true}));await tick();
  };
  const undo=()=>document.dispatchEvent(new KeyboardEvent('keydown',{key:'z',ctrlKey:true,cancelable:true,bubbles:true}));
  return {root,el,rendered,menu,submit,undo};
}
const one=(props:Partial<El>)=>{const deck=clean();deck.slides[0].els=[shape('Editable',{fill:'#446688',line:'#112233',lineW:2,...props})];return deck;};
const cross=async(deck:Deck)=>importOdp(await exportOdp(await importPptx(await exportPptx(deck))));
const painted=(deck:Deck)=>{const container=document.createElement('div');paintSlide(container,deck,deck.slides[0]);return container;};
async function assertNativeShape(type:El['type'],vertices:number){
  const deck=one({type,fh:true,anchor:'middle'});
  const pptx=await exportPptx(deck);
  const zip=await JSZip.loadAsync(pptx);
  const xml=await zip.file('ppt/slides/slide1.xml')!.async('string');
  expect(xml).toContain('prst="'+type+'"');
  const native=await importPptx(pptx);
  const odp=await exportOdp(native);
  const ozip=await JSZip.loadAsync(odp);
  const ox=await ozip.file('content.xml')!.async('string');
  expect(ox).toContain('draw:type="'+type+'"');
  const round=await importOdp(odp),e=round.slides[0].els[0];
  expect(e).toMatchObject({type,fh:true,fill:'#446688',line:'#112233'});
  expect(e.paras?.[0].runs.map(r=>r.t).join('')).toBe('Editable');
  expect(isPolygon(type)&&canFlip(type)).toBe(true);
  expect(painted(round).querySelector('polygon')?.getAttribute('points')?.trim().split(/\s+/)).toHaveLength(vertices);
}
describe('P14 presentation improvements 021–030',()=>{
  it('P14-021 edits independent native fill opacity without fading text/outline; retains transparency in both formats',async()=>{
    const deck=one({type:'triangle'}),app=await launch(deck);
    app.menu('Krycie wypełnienia');await app.submit(['35,5']);
    expect(app.el().fillOpacity).toBe(.355);
    expect(app.rendered().querySelector('polygon')?.getAttribute('fill-opacity')).toBe('0.355');
    expect(app.rendered().querySelector('polygon')?.getAttribute('stroke-opacity')).toBeNull();
    app.menu('Krycie wypełnienia');await app.submit(['101']);expect(app.el().fillOpacity).toBe(.355);
    deck.slides[0].els[0]=app.el();
    const round=await cross(deck);expect(round.slides[0].els[0].fillOpacity).toBeCloseTo(.355,5);
    expect(round.slides[0].els[0].lineOpacity).toBeUndefined();
    app.menu('Krycie wypełnienia');await app.submit(['0']);expect(app.el().fillOpacity).toBe(0);
    app.undo();expect(app.el().fillOpacity).toBe(.355);
  });
  it('P14-022 edits stroke opacity, renders arrowhead consistently, preserves independent fill and native format conversion',async()=>{
    const deck=one({type:'arrow',paras:undefined,fill:undefined}),app=await launch(deck);
    app.menu('Krycie obrysu');await app.submit(['25']);
    expect(app.el().lineOpacity).toBe(.25);
    expect(app.rendered().querySelector('line')?.getAttribute('stroke-opacity')).toBe('0.25');
    expect(app.rendered().querySelector('marker path')?.getAttribute('fill-opacity')).toBe('0.25');
    deck.slides[0].els[0]=app.el();
    const round=await cross(deck);expect(round.slides[0].els[0].lineOpacity).toBeCloseTo(.25,5);
    expect(round.slides[0].els[0].line).toBe('#112233');
    app.undo();expect(app.el().lineOpacity).toBeUndefined();
  });
  it('P14-023 independently edits native straight-line cap and renders the round SVG cap across both formats',async()=>{
    const deck=one({type:'line',paras:undefined,dash:'dash'}),app=await launch(deck);
    app.menu('Zakończenia linii');await app.submit(['Okrągłe']);
    expect(app.el().lineCap).toBe('round');expect(app.el().dash).toBe('dash');
    expect(app.rendered().querySelector('line')?.getAttribute('stroke-linecap')).toBe('round');
    deck.slides[0].els[0]=app.el();
    const round=await cross(deck);expect(round.slides[0].els[0].lineCap).toBe('round');
    app.undo();expect(app.el().lineCap).toBeUndefined();
  });
  it('P14-024 independently edits polygon stroke corner joins; roundtrip does not alter dashed outlines',async()=>{
    const deck=one({type:'diamond',dash:'dot'}),app=await launch(deck);
    app.menu('Połączenia narożników');await app.submit(['Ścięte']);
    expect(app.el()).toMatchObject({lineJoin:'bevel',dash:'dot'});
    expect(app.rendered().querySelector('polygon')?.getAttribute('stroke-linejoin')).toBe('bevel');
    deck.slides[0].els[0]=app.el();
    const round=await cross(deck);expect(round.slides[0].els[0]).toMatchObject({lineJoin:'bevel',dash:'dot'});
    app.undo();expect(app.el().lineJoin).toBeUndefined();
  });
  it('P14-025 retains an editable native five-sided pentagon',()=>assertNativeShape('pentagon',5));
  it('P14-026 retains an editable native trapezoid',()=>assertNativeShape('trapezoid',4));
  it('P14-027 retains an editable native five-pointed star',()=>assertNativeShape('star5',10));
  it('P14-028 retains an editable native octagon',()=>assertNativeShape('octagon',8));
  it('P14-029 edits native object name independently of alternative text and safely roundtrips XML special characters',async()=>{
    const deck=one({type:'rect',alt:'Opis dla czytników'}),app=await launch(deck);
    app.menu('Nazwa obiektu');await app.submit(['Schemat <A> & B']);
    expect(app.el()).toMatchObject({name:'Schemat <A> & B',alt:'Opis dla czytników'});
    expect(app.rendered().title).toBe('Schemat <A> & B');
    expect(app.rendered().getAttribute('aria-label')).toBe('Opis dla czytników');
    deck.slides[0].els[0]=app.el();
    const round=await cross(deck);expect(round.slides[0].els[0]).toMatchObject({name:'Schemat <A> & B',alt:'Opis dla czytników'});
    expect(safeObjectName('abc\u0000def')).toBeUndefined();
    app.undo();expect(app.el().name).toBeUndefined();
  });
  it('P14-030 retains an editable native chevron with six geometric vertices rather than flattening to a rectangle',()=>assertNativeShape('chevron',6));
});
