import { afterEach, describe, expect, it, vi } from 'vitest';
import JSZip from 'jszip';
import { blankSlide, newDeck, resizeDeckCanvas, type Deck, type El } from '../src/slides/model';
import { exportOdp, importOdp } from '../src/slides/odp';
import { exportPptx, importPptx } from '../src/slides/pptx';
import { mountSlides, paintSlide } from '../src/slides/slideapp';
const clean=():Deck=>({...newDeck(),slides:[blankSlide()]});
const shape=(id:string,props:Partial<El>={}):El=>({id,type:'text',x:10,y:15,w:100,h:50,paras:[{runs:[{t:id}]}],...props});
const png='iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+a0uUAAAAASUVORK5CYII=';
const imageDeck=()=>{const deck=clean();deck.media.img='data:image/png;base64,'+png;deck.slides[0].els=[shape('p',{type:'image',img:'img',paras:undefined,alt:'Illustration'})];return deck;};
const bytes=(zip:JSZip)=>zip.generateAsync({type:'uint8array'});
const edit=async(zip:JSZip,path:string,fn:(xml:string)=>string)=>{const prev=await zip.file(path)!.async('string'),next=fn(prev);expect(next).not.toBe(prev);zip.file(path,next);};
afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();localStorage.clear();vi.unstubAllGlobals();});
describe('P12 slides changes 049–056',()=>{
  it('P12-049 preserves distinct text insets through PPTX, ODP, painting and canvas scaling',async()=>{
    const deck=clean(),ins={left:0,top:2,right:17,bottom:9};
    deck.slides[0].els=[shape('Custom',{insets:ins})];
    const native=await importPptx(await exportPptx(deck));
    expect(native.slides[0].els[0].insets).toEqual(ins);
    const converted=await importOdp(await exportOdp(native));
    expect(converted.slides[0].els[0].insets).toEqual(ins);
    const box=document.createElement('div');paintSlide(box,converted,converted.slides[0]);
    const txt=box.querySelector<HTMLElement>('.txt')!;
    expect([txt.style.paddingLeft,txt.style.paddingTop,txt.style.paddingRight,txt.style.paddingBottom]).toEqual(['0px','2px','17px','9px']);
    expect(resizeDeckCanvas(native,480,270)).toBe(true);
    expect(native.slides[0].els[0].insets).toEqual({left:0,top:1,right:8.5,bottom:4.5});
  });
  it('P12-050 preserves fractional ODP page dimensions including native values in points',async()=>{
    const deck=clean();deck.w=960.375;deck.h=540.82;
    const zip=await JSZip.loadAsync(await exportOdp(deck));
    expect(await zip.file('styles.xml')!.async('string')).toContain('fo:page-width="960.375pt" fo:page-height="540.82pt"');
    expect(await importOdp(await bytes(zip))).toMatchObject({w:960.375,h:540.82});
    await edit(zip,'styles.xml',s=>s.replace('960.375pt','31.25cm').replace('540.82pt','18.2cm'));
    const native=await importOdp(await bytes(zip));
    expect(native.w).toBeCloseTo(31.25*72/2.54,8);expect(native.h).toBeCloseTo(18.2*72/2.54,8);
    expect(await importOdp(await exportOdp(clean()))).toMatchObject({w:960,h:540});
  });
  it('P12-051 imports an extensionless ODP image using the manifest type, checking the byte signature',async()=>{
    const deck=imageDeck(),zip=await JSZip.loadAsync(await exportOdp(deck));
    const old='Pictures/img1.png',replacement='Pictures/payload';
    zip.file(replacement,await zip.file(old)!.async('uint8array'));zip.remove(old);
    await edit(zip,'content.xml',s=>s.replace(old,replacement));
    await edit(zip,'META-INF/manifest.xml',s=>s.replace(old,replacement));
    const result=await importOdp(await bytes(zip));
    expect(result.media[result.slides[0].els[0].img!]).toBe(deck.media.img);
    zip.file(replacement,'not a raster image');
    await expect(importOdp(await bytes(zip))).rejects.toThrow(/obrazu ODP/);
  });
  it('P12-052 verifies a picture blip resolves only to an internal image-type PPTX relationship',async()=>{
    const deck=imageDeck(),zip=await JSZip.loadAsync(await exportPptx(deck));
    expect((await importPptx(await bytes(zip))).slides[0].els[0].type).toBe('image');
    await edit(zip,'ppt/slides/_rels/slide1.xml.rels',s=>s.replace('/relationships/image"', '/relationships/audio"'));
    const kept=(await importPptx(await bytes(zip))).slides[0].els;expect(kept).toHaveLength(1);expect(kept[0].raw).toBeTruthy();expect(kept[0].type).not.toBe('image');
  });
  it('P12-053 ODP use-window-font-color explicitly clears inherited text color and does not change neighbouring runs',async()=>{
    const deck=clean();
    deck.slides[0].els=[shape('Text',{paras:[{runs:[{t:'Automatic',color:'#112233',b:true},{t:'Explicit',color:'#112233'}]}]})];
    const zip=await JSZip.loadAsync(await exportOdp(deck));
    await edit(zip,'content.xml',s=>s.replace('fo:font-weight="bold" fo:color="#112233"','fo:font-weight="bold" style:use-window-font-color="true" fo:color="#112233"'));
    await edit(zip,'styles.xml',s=>s.replace('fo:font-size="18pt"','fo:font-size="18pt" fo:color="#ff0000"'));
    const runs=(await importOdp(await bytes(zip))).slides[0].els[0].paras?.[0].runs;
    expect(runs?.[0]).toMatchObject({t:'Automatic',b:true});expect(runs?.[0].color).toBeUndefined();
    expect(runs?.[1]).toMatchObject({t:'Explicit',color:'#112233'});
  });
  it('P12-054 explicit transparent ODP table-cell style clears a parent fill and does not invent a header',async()=>{
    const deck=clean();deck.slides[0].els=[shape('Table',{type:'table',cells:[['A'],['B']],hdr:true,fill:'#336699',paras:undefined})];
    const zip=await JSZip.loadAsync(await exportOdp(deck));
    await edit(zip,'content.xml',s=>s.replace(' table:use-first-row-styles="true"','').replace(/(<style:style style:name="tc\d+" style:family="table-cell")><style:table-cell-properties fo:background-color="#336699"/,(_m,style)=>'<style:style style:name="parentColor" style:family="table-cell"><style:table-cell-properties fo:background-color="#336699"/></style:style>'+style+' style:parent-style-name="parentColor"><style:table-cell-properties fo:background-color="transparent"'));
    const el=(await importOdp(await bytes(zip))).slides[0].els[0];
    expect(el.cells).toEqual([['A'],['B']]);expect(el.hdr).toBe(false);
  });
  it('P12-055 native ODP CDATA inside text spans preserves literal characters',async()=>{
    const deck=clean();deck.slides[0].els=[shape('Literal',{paras:[{runs:[{t:'TOKEN',font:'Georgia'}]}]})];
    const zip=await JSZip.loadAsync(await exportOdp(deck));
    await edit(zip,'content.xml',s=>s.replace('TOKEN','<![CDATA[<a> & plain]]>'));
    const native=await importOdp(await bytes(zip));
    expect(native.slides[0].els[0].paras?.[0].runs[0]).toMatchObject({t:'<a> & plain',font:'Georgia'});
    const round=await importOdp(await exportOdp(native));
    expect(round.slides[0].els[0].paras?.[0].runs[0].t).toBe('<a> & plain');
  });
  it('P12-056 restores an imported crop via the image context menu with undo support',async()=>{
    const deck=imageDeck();deck.slides[0].els[0].crop={left:.2,top:0,right:.2,bottom:0};
    localStorage.setItem('obp.slides.draft.v1',JSON.stringify({deck,cur:0}));
    vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
    const root=document.body.appendChild(document.createElement('main'));await mountSlides(root,null);
    const app=(window as any).__slides,el=()=>app.deck.slides[0].els[0] as El;
    const stage=root.querySelector<HTMLElement>('#stage')??root.querySelector<HTMLElement>('.stage:not(.thumbstage)')!;
    const img=stage.querySelector<HTMLElement>('.sel-el.image')!;
    img.dispatchEvent(new MouseEvent('contextmenu',{bubbles:true,cancelable:true,button:2,clientX:10,clientY:10}));
    const button=Array.from(document.querySelectorAll<HTMLButtonElement>('.ctxmenu button')).find(e=>e.textContent?.includes('Przywróć pełny obraz'));
    expect(button).toBeTruthy();button!.click();
    expect(el().crop).toBeUndefined();
    document.dispatchEvent(new KeyboardEvent('keydown',{key:'z',ctrlKey:true,cancelable:true,bubbles:true}));
    expect(el().crop).toEqual({left:.2,top:0,right:.2,bottom:0});
  });
});
