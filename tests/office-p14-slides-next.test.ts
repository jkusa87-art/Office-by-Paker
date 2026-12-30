import { afterEach, describe, expect, it, vi } from 'vitest';
import { blankSlide, newDeck, normalizeRotation, safeFontFamily, type Deck, type El } from '../src/slides/model';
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
const one=(props:Partial<El>={})=>{const deck=clean();deck.slides[0].els=[shape('Editable',{type:'rect',fill:'#446688',line:'#112233',lineW:2,...props})];return deck;};
const cross=async(deck:Deck)=>importOdp(await exportOdp(await importPptx(await exportPptx(deck))));
const roundText=async(deck:Deck,el:El)=>{deck.slides[0].els[0]=el;return (await cross(deck)).slides[0].els[0];};
const editorRound=(el:El)=>{const node=document.body.appendChild(document.createElement('div'));node.innerHTML=parasToHtml(el.paras!);try{return htmlToParas(node);}finally{node.remove();}};
describe('P14 presentation improvements 041–050',()=>{
  it('P14-041 precisely rotates editable shape/text around its center in native PPTX/ODP, preserving position and undo',async()=>{
    const deck=one({type:'diamond'}),app=await launch(deck);
    app.menu('Obrót obiektu');await app.submit(['37,5']);
    expect(app.el().rotation).toBe(37.5);expect(app.rendered().style.transform).toBe('rotate(37.5deg)');
    const e=await roundText(deck,app.el());expect(e.rotation).toBeCloseTo(37.5,4);
    expect(e.x).toBeCloseTo(10,1);expect(e.y).toBeCloseTo(15,1);expect(e.w).toBeCloseTo(100,1);expect(e.h).toBeCloseTo(50,1);
    expect(e.paras?.[0].runs.map(r=>r.t).join('')).toBe('Editable');
    const half=await roundText(deck,{...app.el(),rotation:180});expect(half.rotation).toBeCloseTo(180,4);
    expect(normalizeRotation(-45)).toBe(315);expect(normalizeRotation(360)).toBeUndefined();
    app.undo();expect(app.el().rotation).toBeUndefined();
  });
  it('P14-042 toggles native vertical text independently of paragraph direction and preserves it in both native formats',async()=>{
    const deck=one(),app=await launch(deck);app.menu('Tekst pionowy');
    expect(app.el().verticalText).toBe(true);
    expect(app.rendered().querySelector<HTMLElement>('.txt')?.style.writingMode).toBe('vertical-rl');
    const e=await roundText(deck,app.el());expect(e.verticalText).toBe(true);expect(e.paras?.[0].dir).toBeUndefined();
    app.undo();expect(app.el().verticalText).toBeUndefined();
  });
  it('P14-043 edits vertical text anchoring without changing alignment of the paragraph',async()=>{
    const deck=one({paras:[{runs:[{t:'Text'}],align:'center'}]}),app=await launch(deck);
    app.menu('Wyrównanie pionowe tekstu');await app.submit(['Dół']);
    expect(app.el().anchor).toBe('bottom');expect(app.el().paras?.[0].align).toBe('center');
    expect(app.rendered().querySelector<HTMLElement>('.txt')?.dataset.anchor).toBe('bottom');
    expect((await roundText(deck,app.el())).anchor).toBe('bottom');
    app.undo();expect(app.el().anchor).toBeUndefined();
  });
  it('P14-044 changes arbitrary fractional font size, preserves other attributes and native/inline precision',async()=>{
    const deck=one({paras:[{runs:[{t:'Fraction',b:true}]}]}),app=await launch(deck);
    app.menu('Dokładny rozmiar czcionki');await app.submit(['17,25']);
    expect(app.el().paras?.[0].runs[0]).toMatchObject({size:17.25,b:true});
    expect(editorRound(app.el())[0].runs[0].size).toBe(17.25);
    expect((await roundText(deck,app.el())).paras?.[0].runs[0].size).toBe(17.25);
    app.menu('Dokładny rozmiar czcionki');await app.submit(['4001']);expect(app.el().paras?.[0].runs[0].size).toBe(17.25);
    app.undo();expect(app.el().paras?.[0].runs[0].size).toBeUndefined();
  });
  it('P14-045 sets an arbitrary safe local font-family name rather than only fixed preset fonts, and roundtrips',async()=>{
    const deck=one(),app=await launch(deck);
    app.menu('Własna czcionka');await app.submit(['Noto Sans Display']);
    expect(app.el().paras?.[0].runs[0].font).toBe('Noto Sans Display');
    expect(app.rendered().querySelector<HTMLElement>('.txt span')?.style.fontFamily).toContain('Noto Sans Display');
    expect((await roundText(deck,app.el())).paras?.[0].runs[0].font).toBe('Noto Sans Display');
    expect(safeFontFamily('Font\u0000Name')).toBeUndefined();
    app.undo();expect(app.el().paras?.[0].runs[0].font).toBeUndefined();
  });
  it('P14-046 independently edits non-preset outline width and validates native range',async()=>{
    const deck=one(),app=await launch(deck);app.menu('Dokładna grubość obrysu');await app.submit(['2,75']);
    expect(app.el()).toMatchObject({lineW:2.75,line:'#112233'});
    expect(app.rendered().style.borderWidth).toBe('2.75px');
    expect((await roundText(deck,app.el())).lineW).toBeCloseTo(2.75,1);
    app.menu('Dokładna grubość obrysu');await app.submit(['-1']);expect(app.el().lineW).toBe(2.75);
    app.undo();expect(app.el().lineW).toBe(2);
  });
  it('P14-047 explicitly removes actual shape fill while keeping text and outline, with native no-fill and undo',async()=>{
    const deck=one({type:'diamond',fillOpacity:.4}),app=await launch(deck);
    app.menu('Usuń wypełnienie');expect(app.el().fill).toBeUndefined();expect(app.el().fillOpacity).toBeUndefined();
    expect(app.el().line).toBe('#112233');expect(app.rendered().querySelector('polygon')?.getAttribute('fill')).toBe('none');
    const e=await roundText(deck,app.el());expect(e.fill).toBeUndefined();expect(e.line).toBe('#112233');
    app.undo();expect(app.el()).toMatchObject({fill:'#446688',fillOpacity:.4});
  });
  it('P14-048 edits underline ink independently of text ink and strike style, retaining native and editable attributes',async()=>{
    const deck=one({paras:[{runs:[{t:'Ink',color:'#112233',u:true,strike:true,strikeStyle:'double',underlineStyle:'wave'}]}]}),app=await launch(deck);
    app.menu('Kolor podkreślenia');await app.submit(['#ff5500']);
    expect(app.el().paras?.[0].runs[0]).toMatchObject({underlineColor:'#ff5500',color:'#112233',strikeStyle:'double'});
    expect(editorRound(app.el())[0].runs[0]).toMatchObject({underlineColor:'#ff5500',underlineStyle:'wave',strikeStyle:'double'});
    expect((await roundText(deck,app.el())).paras?.[0].runs[0]).toMatchObject({underlineColor:'#ff5500',color:'#112233',underlineStyle:'wave',strikeStyle:'double'});
    app.undo();expect(app.el().paras?.[0].runs[0].underlineColor).toBeUndefined();
  });
  it('P14-049 edits distinct native start and end arrow styles rather than always using triangles',async()=>{
    const deck=one({type:'arrow',paras:undefined,fill:undefined}),app=await launch(deck);
    app.menu('Groty strzałki');await app.submit(['Romb','Owal']);
    expect(app.el()).toMatchObject({arrowStyle:'diamond',arrowStartStyle:'oval',doubleArrow:true});
    const markers=app.rendered().querySelectorAll('marker path');
    expect(markers).toHaveLength(2);expect(markers[0].getAttribute('d')).not.toBe(markers[1].getAttribute('d'));
    expect(await roundText(deck,app.el())).toMatchObject({arrowStyle:'diamond',arrowStartStyle:'oval',doubleArrow:true});
    app.undo();expect(app.el().doubleArrow).toBeUndefined();
  });
  it('P14-050 edits custom signed baseline movement while preserving the original text size across both formats and inline editing',async()=>{
    const deck=one({paras:[{runs:[{t:'H2O',size:20}]}]}),app=await launch(deck);
    app.menu('Przesunięcie linii bazowej');await app.submit(['-42,5']);
    expect(app.el().paras?.[0].runs[0]).toMatchObject({script:'sub',baseline:-42.5,size:20,t:'H2O'});
    expect(app.rendered().querySelector('[data-baseline="-42.5"]')).toBeTruthy();
    expect(editorRound(app.el())[0].runs[0]).toMatchObject({script:'sub',baseline:-42.5,size:20});
    expect((await roundText(deck,app.el())).paras?.[0].runs[0]).toMatchObject({script:'sub',baseline:-42.5,size:20});
    app.menu('Przesunięcie linii bazowej');await app.submit(['101']);expect(app.el().paras?.[0].runs[0].baseline).toBe(-42.5);
    app.undo();expect(app.el().paras?.[0].runs[0].baseline).toBeUndefined();
  });
});
