import { afterEach, describe, expect, it, vi } from 'vitest';
import { blankSlide, newDeck, type Deck, type El } from '../src/slides/model';
import { mountSlides } from '../src/slides/slideapp';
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
describe('P13 first slide editing improvements 017–024',()=>{
  it('P13-017 edits actual image source crop as fractional percentages, validates bounds and supports undo',async()=>{
    const app=await launch(imageDeck());
    app.menu('Kadruj obraz');await app.submit(['12,5','10','20','5']);
    expect(app.el().crop).toEqual({left:.125,top:.1,right:.2,bottom:.05});
    expect(app.rendered().querySelector('.image-crop')).toBeTruthy();
    app.menu('Kadruj obraz');await app.submit(['70','0','30','0']);
    expect(app.el().crop).toEqual({left:.125,top:.1,right:.2,bottom:.05});
    app.undo();expect(app.el().crop).toBeUndefined();
  });
  it('P13-018 changes selected image opacity including zero and restores the image by undo',async()=>{
    const app=await launch(imageDeck());
    app.menu('Krycie obrazu');await app.submit(['35,5']);
    expect(app.el().opacity).toBe(.355);expect(app.rendered().querySelector('img')?.style.opacity).toBe('0.355');
    app.menu('Krycie obrazu');await app.submit(['0']);expect(app.el().opacity).toBe(0);
    app.undo();expect(app.el().opacity).toBe(.355);
  });
  it('P13-019 changes each text-box inset independently and rejects margins outside the selected box',async()=>{
    const deck=clean();deck.slides[0].els=[shape('Text')];const app=await launch(deck);
    app.menu('Marginesy pola');await app.submit(['0','2,5','10','6']);
    expect(app.el().insets).toEqual({left:0,top:2.5,right:10,bottom:6});
    const node=app.rendered().querySelector<HTMLElement>('.txt')!;expect(node.style.paddingTop).toBe('2.5px');
    app.menu('Marginesy pola');await app.submit(['60','2','50','6']);
    expect(app.el().insets?.left).toBe(0);
    app.undo();expect(app.el().insets).toBeUndefined();
  });
  it('P13-020 toggles native automatic text wrapping in the object menu and updates paint immediately',async()=>{
    const deck=clean();deck.slides[0].els=[shape('Long text with a manual\nline break')];const app=await launch(deck);
    app.menu('Wyłącz zawijanie tekstu');expect(app.el().noWrap).toBe(true);
    expect(app.rendered().querySelector<HTMLElement>('.txt p')?.style.whiteSpace).toBe('pre');
    app.menu('Włącz zawijanie tekstu');expect(app.el().noWrap).toBeUndefined();
    app.undo();expect(app.el().noWrap).toBe(true);
  });
  it('P13-021 edits selected outline pattern without changing its color or width and supports undo',async()=>{
    const deck=clean();deck.slides[0].els=[shape('Border',{type:'rect',line:'#112233',lineW:2})];const app=await launch(deck);
    app.menu('Rodzaj obrysu');await app.submit(['Kropkowany']);
    expect(app.el()).toMatchObject({dash:'dot',line:'#112233',lineW:2});
    expect(app.rendered().style.borderStyle).toBe('dotted');
    app.menu('Rodzaj obrysu');await app.submit(['Kreskowany']);
    expect(app.rendered().style.borderStyle).toBe('dashed');
    app.undo();expect(app.el().dash).toBe('dot');
  });
  it('P13-022 edits object text language, preserves mixed-run formatting and rejects malformed tags',async()=>{
    const deck=clean();deck.slides[0].els=[shape('Language',{paras:[{runs:[{t:'First',lang:'en-US',b:true},{t:'Second',lang:'fr-FR'}]}]})];
    const app=await launch(deck);app.menu('Język tekstu obiektu');await app.submit(['de-de']);
    expect(app.el().paras?.[0].runs.map(r=>r.lang)).toEqual(['de-DE','de-DE']);
    expect(app.el().paras?.[0].runs[0].b).toBe(true);
    expect(app.rendered().querySelector('.txt span')?.getAttribute('lang')).toBe('de-DE');
    app.menu('Język tekstu obiektu');await app.submit(['invalid tag']);
    expect(app.el().paras?.[0].runs[0].lang).toBe('de-DE');
    app.undo();expect(app.el().paras?.[0].runs.map(r=>r.lang)).toEqual(['en-US','fr-FR']);
  });
  it('P13-023 edits percentage/fixed spacing and independent paragraph distances while preserving other attributes',async()=>{
    const deck=clean();deck.slides[0].els=[shape('Paragraphs',{paras:[{runs:[{t:'A'}],bullet:true},{runs:[{t:'B'}],align:'center'}]})];
    const app=await launch(deck);app.menu('Odstępy akapitów');await app.submit(['Procentowa','150','2,5','6']);
    expect(app.el().paras?.map(p=>[p.lineSpacing,p.spaceBefore,p.spaceAfter])).toEqual([[1.5,2.5,6],[1.5,2.5,6]]);
    expect(app.el().paras?.[0].bullet).toBe(true);expect(app.el().paras?.[1].align).toBe('center');
    expect(app.rendered().querySelector<HTMLElement>('.txt p')?.style.lineHeight).toBe('1.5');
    app.menu('Odstępy akapitów');await app.submit(['Stała (pt)','24,5','','']);
    expect(app.el().paras?.map(p=>[p.lineSpacing,p.lineSpacingPt,p.spaceBefore])).toEqual([[undefined,24.5,2.5],[undefined,24.5,2.5]]);
    app.undo();expect(app.el().paras?.[0].lineSpacing).toBe(1.5);
  });
  it('P13-024 edits condensed and expanded character spacing, handles mixed values and supports reset',async()=>{
    const deck=clean();deck.slides[0].els=[shape('Tracking',{paras:[{runs:[{t:'A',tracking:2},{t:'B',tracking:-1}]}]})];
    const app=await launch(deck);app.menu('Odstępy między znakami');await app.submit(['-1,25']);
    expect(app.el().paras?.[0].runs.map(r=>r.tracking)).toEqual([-1.25,-1.25]);
    expect(app.rendered().querySelector<HTMLElement>('.txt span')?.style.letterSpacing).toBe('-1.25px');
    app.menu('Odstępy między znakami');await app.submit(['50']);
    expect(app.el().paras?.[0].runs[0].tracking).toBe(-1.25);
    app.menu('Odstępy między znakami');await app.submit(['domyślny']);
    expect(app.el().paras?.[0].runs.map(r=>r.tracking)).toEqual([undefined,undefined]);
    app.undo();expect(app.el().paras?.[0].runs[0].tracking).toBe(-1.25);
  });
});
