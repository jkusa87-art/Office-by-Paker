import { afterEach, describe, expect, it, vi } from 'vitest';
import JSZip from 'jszip';
import { animationElements, blankSlide, newDeck, type Deck, type El } from '../src/slides/model';
import { exportPptx, importPptx } from '../src/slides/pptx';
import { exportOdp, importOdp } from '../src/slides/odp';
import { mountSlides } from '../src/slides/slideapp';
const clean = ():Deck => ({...newDeck(),slides:[blankSlide()]});
const shape=(id:string, properties:Partial<El>={}):El=>({id,type:'rect',x:10,y:15,w:100,h:50,paras:[{runs:[{t:id}]}],...properties});
const encode=(zip:JSZip)=>zip.generateAsync({type:'uint8array'});
const edit=async(zip:JSZip,path:string,fn:(xml:string)=>string)=>{const prev=await zip.file(path)!.async('string'),next=fn(prev);expect(next).not.toBe(prev);zip.file(path,next);};
afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();localStorage.clear();vi.unstubAllGlobals();});

describe('P11 slide finish regressions 093–100',()=>{
  it('P11-093 uses graphic-family default font and size, keeping explicit overrides',async()=>{
    const deck=clean();deck.slides[0].els=[shape('Inherited'),shape('Explicit',{paras:[{runs:[{t:'Explicit',size:22,font:'Arial'}]}]})];
    const zip=await JSZip.loadAsync(await exportOdp(deck));
    await edit(zip,'styles.xml',s=>s.replace('style:font-name="Calibri" fo:font-family="Calibri" fo:font-size="18pt"','style:font-name="Liberation Sans" fo:font-family="Liberation Sans" fo:font-size="26pt"'));
    const [a,b]=(await importOdp(await encode(zip))).slides[0].els;
    expect(a.paras?.[0].runs[0]).toMatchObject({t:'Inherited',font:'Liberation Sans',size:26});
    expect(b.paras?.[0].runs[0]).toMatchObject({t:'Explicit',font:'Arial',size:22});
    expect((await importOdp(await exportOdp({...deck,slides:[{els:[a,b]}]}))).slides[0].els[0].paras?.[0].runs[0]).toMatchObject({font:'Liberation Sans',size:26});
  });
  it('P11-094 imports a native inline raster image and exports it as ordinary embedded media',async()=>{
    const data='iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+a0uUAAAAASUVORK5CYII=';
    const deck=clean();deck.media.m='data:image/png;base64,'+data;
    deck.slides[0].els=[shape('pic',{type:'image',img:'m',alt:'Inline image',paras:undefined})];
    const zip=await JSZip.loadAsync(await exportOdp(deck));
    await edit(zip,'content.xml',s=>s.replace(/<draw:image [^>]+\/>/,`<draw:image><office:binary-data>\n${data.slice(0,40)}\n${data.slice(40)}\n</office:binary-data></draw:image>`));
    zip.remove('Pictures/img1.png');
    const restored=await importOdp(await encode(zip)),image=restored.slides[0].els[0];
    expect(image).toMatchObject({type:'image',alt:'Inline image'});
    expect(restored.media[image.img!]).toBe(deck.media.m);
    const pp=await importPptx(await exportPptx(restored));
    expect(pp.media[pp.slides[0].els[0].img!]).toBe(deck.media.m);
    await edit(zip,'content.xml',s=>s.replace(/<office:binary-data>[\s\S]*?<\/office:binary-data>/,'<office:binary-data>PGh0bWw+PC9odG1sPg==</office:binary-data>'));
    await expect(importOdp(await encode(zip))).rejects.toThrow(/obrazu ODP/);
  });
  it('P11-095 honors explicit ODP z-index without breaking legacy group slots',async()=>{
    const deck=clean();deck.slides[0].els=[shape('A'),shape('B'),shape('C',{grp:'g'}),shape('D',{grp:'g'}),shape('E')];
    const zip=await JSZip.loadAsync(await exportOdp(deck));
    await edit(zip,'content.xml',s=>s.replace('draw:z-index="0"','draw:z-index="9"').replace('draw:z-index="1"','draw:z-index="0"').replace('draw:z-index="2"','draw:z-index="7"').replace('draw:z-index="3"','draw:z-index="2"'));
    const actual=(await importOdp(await encode(zip))).slides[0].els;
    expect(actual.map(e=>e.paras?.[0].runs[0].t)).toEqual(['B','E','D','C','A']);
    expect(actual[2].grp).toBeTruthy();expect(actual[2].grp).toBe(actual[3].grp);
  });
  it('P11-096 preserves exact fractional PPTX page dimensions in EMUs',async()=>{
    const deck=clean();deck.w=960.37;deck.h=540.82;
    const result=await importPptx(await exportPptx(deck));
    expect(result.w).toBeCloseTo(deck.w,4);expect(result.h).toBeCloseTo(deck.h,4);
    const zip=await JSZip.loadAsync(await exportPptx(result));
    expect(await zip.file('ppt/presentation.xml')!.async('string')).toContain(`cx="${Math.round(deck.w*12700)}" cy="${Math.round(deck.h*12700)}"`);
  });
  it('P11-097 resolves the actual slide-master theme colors and fonts on every slide',async()=>{
    const deck=clean();deck.slides=[{els:[shape('First',{fill:'#223344',paras:[{runs:[{t:'First',font:'ThemeAlias'}]}]})]},{els:[shape('Second',{fill:'#223344',paras:[{runs:[{t:'Second',font:'ThemeAlias'}]}]})]},{els:[shape('Third',{fill:'#223344',paras:[{runs:[{t:'Third',font:'ThemeAlias'}]}]})]}];
    const zip=await JSZip.loadAsync(await exportPptx(deck));const read=(path:string)=>zip.file(path)!.async('string');
    for (const n of [1,2,3]) await edit(zip,`ppt/slides/slide${n}.xml`,s=>s.replace('<a:srgbClr val="223344"/>','<a:schemeClr val="accent1"/>').replace('typeface="ThemeAlias"','typeface="+mj-lt"'));
    const theme1=await read('ppt/theme/theme1.xml');
    zip.file('ppt/theme/theme2.xml',theme1.replace('val="4472C4"','val="AA0033"').replace('<a:majorFont><a:latin typeface="Calibri"/>','<a:majorFont><a:latin typeface="Noto Sans"/>'));
    zip.file('ppt/slideMasters/slideMaster2.xml',await read('ppt/slideMasters/slideMaster1.xml'));
    zip.file('ppt/slideMasters/_rels/slideMaster2.xml.rels',(await read('ppt/slideMasters/_rels/slideMaster1.xml.rels')).replace('slideLayout1.xml','slideLayout2.xml').replace('theme1.xml','theme2.xml'));
    zip.file('ppt/slideLayouts/slideLayout2.xml',await read('ppt/slideLayouts/slideLayout1.xml'));
    zip.file('ppt/slideLayouts/_rels/slideLayout2.xml.rels',(await read('ppt/slideLayouts/_rels/slideLayout1.xml.rels')).replace('slideMaster1.xml','slideMaster2.xml'));
    await edit(zip,'ppt/slides/_rels/slide2.xml.rels',s=>s.replace('slideLayout1.xml','slideLayout2.xml'));
    const result=await importPptx(await encode(zip));
    expect(result.slides.map(s=>s.els.at(-1)?.fill)).toEqual(['#4472c4','#aa0033','#4472c4']);
    expect(result.slides.map(s=>s.els.at(-1)?.paras?.[0].runs[0].font)).toEqual(['Calibri','Noto Sans','Calibri']);
    const round=await importPptx(await exportPptx(result));
    expect(round.slides.map(s=>s.els.at(-1)?.fill)).toEqual(['#4472c4','#aa0033','#4472c4']);
  });
  it('P11-098 resolves an explicit idx=0 placeholder against the implicit default layout index',async()=>{
    const deck=clean();deck.slides[0].els=[shape('Slide title',{type:'text'})];
    const zip=await JSZip.loadAsync(await exportPptx(deck));
    await edit(zip,'ppt/slides/slide1.xml',s=>s.replace('<p:cNvSpPr txBox="1"/><p:nvPr/>','<p:cNvSpPr/><p:nvPr><p:ph idx="0" type="title"/></p:nvPr>').replace(/<p:spPr>[\s\S]*?<\/p:spPr>/,'<p:spPr/>').replace(/<a:pPr[^>]*>[\s\S]*?<\/a:pPr>/,'<a:pPr/>'));
    await edit(zip,'ppt/slideLayouts/slideLayout1.xml',s=>s.replace('</p:spTree>','<p:sp><p:nvSpPr><p:cNvPr id="2" name="Title"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="2540000" y="635000"/><a:ext cx="3810000" cy="1270000"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:lstStyle><a:lvl1pPr algn="ctr"/></a:lstStyle><a:p/></p:txBody></p:sp></p:spTree>'));
    const slide=(await importPptx(await encode(zip))).slides[0];
    expect(slide.els[0]).toMatchObject({x:200,y:50,w:300,h:100,paras:[{align:'center',runs:[{t:'Slide title'}]}]});
  });
  it('P11-099 duplicates animated selections in their original click order, appended to the existing timeline',async()=>{
    const deck=clean();deck.slides[0].els=[shape('A',{anim:'fade',animOrder:1}),shape('B',{anim:'wipe',animOrder:0})];
    localStorage.setItem('obp.slides.draft.v1',JSON.stringify({deck,cur:0}));
    vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
    const root=document.body.appendChild(document.createElement('main'));
    await mountSlides(root,null);
    const app=(window as any).__slides,els=()=>app.deck.slides[0].els as El[];
    const key=(key:string,ctrlKey=true)=>document.dispatchEvent(new KeyboardEvent('keydown',{key,ctrlKey,cancelable:true,bubbles:true}));
    const order=()=>animationElements(els()).map(e=>e.paras?.[0].runs[0].t);
    key('a');key('d');expect(els()).toHaveLength(4);expect(order()).toEqual(['B','A','B','A']);
    expect(els().map(e=>e.paras?.[0].runs[0].t)).toEqual(['A','B','A','B']);
    key('z');expect(order()).toEqual(['B','A']);key('y');expect(order()).toEqual(['B','A','B','A']);
  });
  it('P11-100 scales child text and outlines with a uniformly resized native PPTX group',async()=>{
    const deck=clean();deck.slides[0].els=[shape('A',{grp:'g',line:'#112233',lineW:2,paras:[{runs:[{t:'A',size:20}]}]}),shape('B',{grp:'g',x:200,line:'#112233',lineW:3,paras:[{runs:[{t:'B',size:14}]}]})];
    const zip=await JSZip.loadAsync(await exportPptx(deck));
    await edit(zip,'ppt/slides/slide1.xml',s=>s.replace(/(<p:grpSp>.*?<a:ext cx=")(\d+)(" cy=")(\d+)("\/>)/,(_m,a,w,b,h,c)=>`${a}${Number(w)*2}${b}${Number(h)*2}${c}`));
    const els=(await importPptx(await encode(zip))).slides[0].els;
    expect(els.map(e=>[e.w,e.h,e.lineW,e.paras?.[0].runs[0].size])).toEqual([[200,100,4,40],[200,100,6,28]]);
    expect(els[0].grp).toBe(els[1].grp);expect(els[0].grp).toBeTruthy();
  });
});
