import { afterEach, describe, expect, it, vi } from 'vitest';
import { blankSlide, newDeck, numberingLabel, paragraphNumbers, type Deck, type El } from '../src/slides/model';
import { htmlToParas, parasToHtml, mountSlides } from '../src/slides/slideapp';
import { exportOdp, importOdp } from '../src/slides/odp';
import { exportPptx, importPptx } from '../src/slides/pptx';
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
const textDeck=(props:Partial<El>={})=>{const deck=clean();deck.slides[0].els=[shape('Text',props)];return deck;};
const bulletDeck=()=>textDeck({paras:[{runs:[{t:'Point'}],bullet:true},{runs:[{t:'Plain'}]}]});
describe('P13 slide editor and native numbering improvements 081–090',()=>{
  it('P13-081 edits bullet levels without indenting plain paragraphs, validates the level and supports undo',async()=>{
    const app=await launch(bulletDeck());
    app.menu('Poziom punktorów');await app.submit(['3']);
    expect(app.el().paras?.map(p=>p.bulletLevel)).toEqual([2,undefined]);
    expect(app.rendered().querySelector('[data-bullet-level="2"]')).toBeTruthy();
    app.menu('Poziom punktorów');await app.submit(['10']);expect(app.el().paras?.[0].bulletLevel).toBe(2);
    app.undo();expect(app.el().paras?.[0].bulletLevel).toBeUndefined();
  });
  it('P13-082 edits the actual custom bullet glyph, preserving unbulleted text and rejecting multiple glyphs',async()=>{
    const app=await launch(bulletDeck());app.menu('Znak punktora');await app.submit(['→']);
    expect(app.el().paras?.map(p=>p.bulletChar)).toEqual(['→',undefined]);
    expect(app.rendered().querySelector('[data-bullet-char="→"]')).toBeTruthy();
    app.menu('Znak punktora');await app.submit(['xx']);expect(app.el().paras?.[0].bulletChar).toBe('→');
    app.undo();expect(app.el().paras?.[0].bulletChar).toBeUndefined();
  });
  it('P13-083 independently sets physical paragraph margins and hanging indentation, resets and undoes',async()=>{
    const app=await launch(textDeck());app.menu('Wcięcia akapitów');await app.submit(['12,5','8','-3']);
    expect(app.el().paras?.[0]).toMatchObject({indentLeft:12.5,indentRight:8,firstLineIndent:-3});
    expect(app.rendered().querySelector<HTMLElement>('.txt p')?.style.textIndent).toBe('-3px');
    app.menu('Wcięcia akapitów');await app.submit(['domyślny','','']);
    expect(app.el().paras?.[0].indentLeft).toBeUndefined();expect(app.el().paras?.[0].indentRight).toBe(8);
    app.undo();expect(app.el().paras?.[0].indentLeft).toBe(12.5);
  });
  it('P13-084 changes native text casing without rewriting content or losing other formatting',async()=>{
    const app=await launch(textDeck({paras:[{runs:[{t:'MiXeD',b:true}]}]}));app.menu('Wielkość liter');await app.submit(['Kapitaliki']);
    expect(app.el().paras?.[0].runs[0]).toMatchObject({t:'MiXeD',b:true,caps:'small'});
    expect(app.rendered().querySelector<HTMLElement>('.txt span')?.style.fontVariant).toBe('small-caps');
    app.undo();expect(app.el().paras?.[0].runs[0].caps).toBeUndefined();
  });
  it('P13-085 applies text highlighting, rejects non-color input and restores previous formatting',async()=>{
    const app=await launch(textDeck());app.menu('Wyróżnienie tekstu');await app.submit(['#ffe000']);
    expect(app.el().paras?.[0].runs[0].highlight).toBe('#ffe000');
    expect(app.rendered().querySelector<HTMLElement>('.txt span')?.style.backgroundColor).toBeTruthy();
    app.menu('Wyróżnienie tekstu');await app.submit(['red;display:none']);
    expect(app.el().paras?.[0].runs[0].highlight).toBe('#ffe000');
    app.undo();expect(app.el().paras?.[0].runs[0].highlight).toBeUndefined();
  });
  it('P13-086 edits native underline type while preserving an independent strike decoration',async()=>{
    const app=await launch(textDeck({paras:[{runs:[{t:'Both',strike:true,strikeStyle:'double'}]}]}));
    app.menu('Rodzaj podkreślenia');await app.submit(['Faliste']);
    expect(app.el().paras?.[0].runs[0]).toMatchObject({u:true,underlineStyle:'wave',strike:true,strikeStyle:'double'});
    app.undo();expect(app.el().paras?.[0].runs[0].u).toBeUndefined();
  });
  it('P13-087 edits native strike type without replacing the existing underline style',async()=>{
    const app=await launch(textDeck({paras:[{runs:[{t:'Both',u:true,underlineStyle:'wave'}]}]}));
    app.menu('Rodzaj przekreślenia');await app.submit(['Podwójne']);
    expect(app.el().paras?.[0].runs[0]).toMatchObject({strike:true,strikeStyle:'double',u:true,underlineStyle:'wave'});
    app.undo();expect(app.el().paras?.[0].runs[0].strike).toBeUndefined();
  });
  it('P13-088 precisely positions a selected slide object, accepts off-slide negative coordinates and supports undo',async()=>{
    const app=await launch(textDeck());app.menu('Pozycja obiektu');await app.submit(['-12,5','40']);
    expect(app.el()).toMatchObject({x:-12.5,y:40,w:100,h:50});
    app.menu('Pozycja obiektu');await app.submit(['NaN','40']);expect(app.el().x).toBe(-12.5);
    app.undo();expect(app.el()).toMatchObject({x:10,y:15});
  });
  it('P13-089 precisely scales images proportionally or independently, rejects zero dimensions and undoes',async()=>{
    const app=await launch(imageDeck());app.menu('Rozmiar obiektu');await app.submit(['200','999','Zachowaj wg szerokości']);
    expect(app.el()).toMatchObject({w:200,h:100,x:10,y:15});
    app.menu('Rozmiar obiektu');await app.submit(['0','50','Niezależne wymiary']);expect(app.el().w).toBe(200);
    app.undo();expect(app.el()).toMatchObject({w:100,h:50});
  });
  it('P13-090 creates editable native numbered paragraphs with custom start and survives PPTX/ODP and inline text editing',async()=>{
    const deck=textDeck({paras:[{runs:[{t:'First'}]},{runs:[{t:'Second',b:true}]}]});
    const app=await launch(deck);
    app.menu('Numerowanie akapitów');await app.submit(['1) 2) 3)','4']);
    expect(paragraphNumbers(app.el().paras!)).toEqual([4,5]);
    expect(app.rendered().querySelector('[data-number-format="arabicParenR"][data-number-start="4"]')).toBeTruthy();
    const dom=document.createElement('div');dom.innerHTML=parasToHtml(app.el().paras!);document.body.appendChild(dom);
    const edited=htmlToParas(dom);dom.remove();
    expect(paragraphNumbers(edited)).toEqual([4,5]);
    expect(numberingLabel('alphaUcPeriod',27)).toBe('AA.');
    expect(numberingLabel('romanLcParenR',14)).toBe('xiv)');
    deck.slides[0].els[0]=app.el();
    const ppt=await importPptx(await exportPptx(deck));
    const odp=await importOdp(await exportOdp(ppt));
    const paras=odp.slides[0].els[0].paras!;
    expect(paras.map(p=>p.numberFormat)).toEqual(['arabicParenR','arabicParenR']);
    expect(paragraphNumbers(paras)).toEqual([4,5]);
    expect(paras.map(p=>p.runs.map(r=>r.t).join(''))).toEqual(['First','Second']);
    app.undo();expect(app.el().paras?.[0].numberFormat).toBeUndefined();
  });
});
