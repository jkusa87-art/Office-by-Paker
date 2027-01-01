import { afterEach, describe, expect, it, vi } from 'vitest';
import JSZip from 'jszip';
import { blankSlide, newDeck, NUM_FIELD, type Deck, type El } from '../src/slides/model';
import { exportOdp, importOdp } from '../src/slides/odp';
import { exportPptx, importPptx } from '../src/slides/pptx';
import { chartToText, parseChartData, mountSlides, paintSlide } from '../src/slides/slideapp';
const clean=():Deck=>({...newDeck(),slides:[blankSlide()]});
const shape=(id:string,props:Partial<El>={}):El=>({id,type:'text',x:10,y:15,w:100,h:50,paras:[{runs:[{t:id}]}],...props});
const png='iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+a0uUAAAAASUVORK5CYII=';
const imageDeck=()=>{const deck=clean();deck.media.img='data:image/png;base64,'+png;deck.slides[0].els=[shape('p',{type:'image',img:'img',paras:undefined,alt:'Illustration'})];return deck;};
const bytes=(zip:JSZip)=>zip.generateAsync({type:'uint8array'});
const edit=async(zip:JSZip,path:string,fn:(xml:string)=>string)=>{const prev=await zip.file(path)!.async('string'),next=fn(prev);expect(next).not.toBe(prev);zip.file(path,next);};
afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();localStorage.clear();vi.unstubAllGlobals();});

describe('P12 slides changes 021–028',()=>{
  it('P12-021 preserves separator-only chart data records and their missing-point positions',()=>{
    const chart={type:'line' as const,title:'Trend',cats:['A','','B'],series:[{name:'Series',vals:[1,0,3],missing:[false,true,false]}]};
    const csv=chartToText(chart);expect(csv).toBe('Kategoria;Series\nA;1\n;\nB;3');
    const parsed=parseChartData(csv+'\n\n');
    expect(parsed.cats).toEqual(chart.cats);expect(parsed.series).toEqual(chart.series);
    expect(parseChartData('Category;Value\n;\nB;3').series[0]).toMatchObject({missing:[true,false],vals:[0,3]});
  });
  it('P12-022 keeps same-named automatic ODP styles local to master and slide parts',async()=>{
    const deck=clean();deck.master={els:[shape('Master',{type:'rect',fill:'#AA3300',paras:[{runs:[{t:'Master',font:'Georgia',size:24}]}]})]};
    deck.slides[0].els=[shape('Slide',{type:'rect',fill:'#0033AA',paras:[{runs:[{t:'Slide',font:'Arial',size:16}]}]})];
    const zip=await JSZip.loadAsync(await exportOdp(deck));
    // Both parts are allowed to use the same local automatic style names.
    await edit(zip,'styles.xml',s=>s.replace(/Mgr1/g,'gr1').replace(/MP1(?=")/g,'P1').replace(/MT1/g,'T1'));
    // M prefix is only added to automatic style IDs; page layout PM1 stays unchanged.
    const result=await importOdp(await bytes(zip));
    expect(result.master?.els[0]).toMatchObject({fill:'#aa3300',paras:[{runs:[{t:'Master',font:'Georgia',size:24}]}]});
    expect(result.slides[0].els[0]).toMatchObject({fill:'#0033aa',paras:[{runs:[{t:'Slide',font:'Arial',size:16}]}]});
  });
  it('P12-023 inherits native PPTX placeholder vertical anchor without overriding explicit values',async()=>{
    const deck=clean();deck.slides[0].els=[shape('Inherited'),shape('Explicit',{anchor:'top',y:120})];
    const zip=await JSZip.loadAsync(await exportPptx(deck));
    await edit(zip,'ppt/slides/slide1.xml',s=>s.replace('<p:cNvSpPr txBox="1"/><p:nvPr/>','<p:cNvSpPr/><p:nvPr><p:ph type="body" idx="1"/></p:nvPr>').replace('rtlCol="0" anchor="t"','rtlCol="0"').replace('<p:cNvSpPr txBox="1"/><p:nvPr/>','<p:cNvSpPr/><p:nvPr><p:ph type="body" idx="1"/></p:nvPr>'));
    await edit(zip,'ppt/slideLayouts/slideLayout1.xml',s=>s.replace('</p:spTree>','<p:sp><p:nvSpPr><p:cNvPr id="2" name="Body"/><p:cNvSpPr/><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr anchor="b"/><a:lstStyle/><a:p/></p:txBody></p:sp></p:spTree>'));
    const result=await importPptx(await bytes(zip));
    expect(result.slides[0].els.map(e=>e.anchor)).toEqual(['bottom','top']);
    expect((await importPptx(await exportPptx(result))).slides[0].els.map(e=>e.anchor)).toEqual(['bottom','top']);
  });
  it('P12-024 honors a PPTX shape fontRef major/minor typeface with explicit run override',async()=>{
    const deck=clean();deck.slides[0].els=[shape('A',{paras:[{runs:[{t:'Themed'},{t:'Explicit',font:'Courier New'}]}]})];
    const zip=await JSZip.loadAsync(await exportPptx(deck));
    await edit(zip,'ppt/theme/theme1.xml',s=>s.replace('<a:majorFont><a:latin typeface="Calibri"/>','<a:majorFont><a:latin typeface="Georgia"/>'));
    await edit(zip,'ppt/slides/slide1.xml',s=>s.replace('</p:spPr>','</p:spPr><p:style><a:fontRef idx="major"><a:schemeClr val="tx1"/></a:fontRef></p:style>'));
    const result=await importPptx(await bytes(zip));
    expect(result.slides[0].els[0].paras?.[0].runs.map(r=>r.font)).toEqual(['Georgia','Courier New']);
  });
  it('P12-025 retains native PPTX source cropping, displays the crop and keeps it in ODP',async()=>{
    const deck=imageDeck(),zip=await JSZip.loadAsync(await exportPptx(deck));
    await edit(zip,'ppt/slides/slide1.xml',s=>s.replace('<a:stretch>','<a:srcRect l="25000" t="10%" r="25000" b="40000"/><a:stretch>'));
    const imported=await importPptx(await bytes(zip));
    const el=imported.slides[0].els[0];
    expect(el.crop).toEqual({left:.25,top:.1,right:.25,bottom:.4});
    el.fh=true;
    const box=document.createElement('div');paintSlide(box,imported,imported.slides[0]);
    const viewport=box.querySelector<HTMLElement>('.image-crop')!,img=viewport.querySelector('img')!;
    expect(viewport.style.overflow).toBe('hidden');expect(viewport.style.transform.replace(/\s/g,'')).toBe('scale(-1,1)');
    expect(img.style.width).toBe('200%');expect(img.style.left).toBe('-50%');expect(img.style.height).toBe('200%');
    const round=await importPptx(await exportPptx(imported));expect(round.slides[0].els[0].crop).toEqual(el.crop);
    expect(round.media[round.slides[0].els[0].img!]).toBe(deck.media.img);
    const odp=(await importOdp(await exportOdp(imported))).slides[0].els[0].crop!;for(const k of ['left','top','right','bottom'] as const)expect(odp[k]).toBeCloseTo(el.crop![k],4);
    el.crop={left:.6,top:0,right:.4,bottom:0};await expect(exportPptx(imported)).rejects.toThrow(/kadrowanie/);
  });
  it('P12-026 imports extensionless OPC raster parts from an exact content-type override',async()=>{
    const deck=imageDeck(),zip=await JSZip.loadAsync(await exportPptx(deck));
    const image='ppt/media/image1.png',replacement='ppt/media/imagePayload';
    zip.file(replacement,await zip.file(image)!.async('uint8array'));zip.remove(image);
    await edit(zip,'ppt/slides/_rels/slide1.xml.rels',s=>s.replace('image1.png','imagePayload'));
    await edit(zip,'[Content_Types].xml',s=>s.replace('</Types>','<Override PartName="/ppt/media/imagePayload" ContentType="image/png"/></Types>'));
    const imported=await importPptx(await bytes(zip));
    expect(imported.media[imported.slides[0].els[0].img!]).toBe(deck.media.img);
    zip.file(replacement,'not a raster image');
    const kept=(await importPptx(await bytes(zip))).slides[0].els;expect(kept).toHaveLength(1);expect(kept[0].raw).toBeTruthy();expect(kept[0].type).not.toBe('image');
  });
  it('P12-027 substitutes slide-number fields only in rendered visible text',()=>{
    const deck=clean(),href='https://example.org/'+NUM_FIELD;
    deck.slides[0].els=[shape('Field',{paras:[{runs:[{t:'Slide '+NUM_FIELD,href}]}]})];
    const box=document.createElement('div');paintSlide(box,deck,deck.slides[0],undefined,true);
    const link=box.querySelector('a')!;expect(link.textContent).toBe('Slide 1');expect(link.getAttribute('href')).toBe(href);
    paintSlide(box,deck,deck.slides[0]);expect(box.querySelector('[data-paker-link]')?.getAttribute('data-paker-link')).toBe(href);
  });
  it('P12-028 retains focus on visible presenter hyperlinks after animation/resize and returns it to show on slide navigation',async()=>{
    const deck=clean();deck.slides=[{els:[shape('Link',{paras:[{runs:[{t:'Link',href:'https://example.org/one'}]}]}),shape('Reveal',{anim:'appear'})]},{els:[shape('Next')]}];
    localStorage.setItem('obp.slides.draft.v1',JSON.stringify({deck,cur:0}));
    vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
    const root=document.body.appendChild(document.createElement('main'));await mountSlides(root,null);
    root.querySelector<HTMLButtonElement>('#play')!.click();
    const overlay=document.querySelector<HTMLElement>('.show')!,getLink=()=>overlay.querySelector<HTMLAnchorElement>('.showstage a')!;
    getLink().focus();expect(document.activeElement).toBe(getLink());
    const next=()=>document.activeElement!.dispatchEvent(new KeyboardEvent('keydown',{key:'ArrowRight',bubbles:true,cancelable:true}));
    next();expect(document.activeElement).toBe(getLink());
    window.dispatchEvent(new Event('resize'));expect(document.activeElement).toBe(getLink());
    next();expect(overlay.querySelector('.showstage')?.textContent).toContain('Next');expect(document.activeElement).toBe(overlay);
  });
});
