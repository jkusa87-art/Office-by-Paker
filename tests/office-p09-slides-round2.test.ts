import { afterEach, describe, expect, it, vi } from 'vitest';
import JSZip from 'jszip';
import { blankSlide, makeTable, newDeck, resizeDeckCanvas, resizeImageBox, slideBg, type Deck, type El } from '../src/slides/model';
import { exportPptx, importPptx } from '../src/slides/pptx';
import { exportOdp, importOdp } from '../src/slides/odp';
import { mountSlides, paintSlide } from '../src/slides/slideapp';
const textBox=(t:string):El=>({id:t,type:'text',x:10,y:20,w:200,h:100,paras:[{runs:[{t,size:32}]}]});
const cleanDeck=():Deck=>({...newDeck(),slides:[blankSlide()]});
const start=async()=>{
  vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
  const root=document.createElement('div');document.body.appendChild(root);
  await mountSlides(root,null);
  return {root,app:(window as any).__slides};
};
afterEach(()=>{
  window.dispatchEvent(new Event('paker:leave'));
  document.body.replaceChildren();localStorage.clear();vi.unstubAllGlobals();
});

describe('slides next improvements',()=>{
  it('resizes slide canvas uniformly, including master and text, and rejects invalid sizes without mutation',async()=>{
    const deck=cleanDeck();deck.slides[0].els=[textBox('title')];
    deck.master={els:[{id:'ln',type:'line',x:0,y:0,w:960,h:0,lineW:4}]};
    expect(resizeDeckCanvas(deck,540,960)).toBe(true);
    expect(deck).toMatchObject({w:540,h:960});
    expect(deck.slides[0].els[0]).toMatchObject({x:5.625,y:339.375,w:112.5,h:56.25,paras:[{runs:[{size:18}]}]});
    expect(deck.master.els[0]).toMatchObject({x:0,y:328.125,w:540,h:0,lineW:2.25});
    const snapshot=JSON.stringify(deck);
    expect(resizeDeckCanvas(deck,Infinity,100)).toBe(false);expect(JSON.stringify(deck)).toBe(snapshot);
    const ppt=await importPptx(await exportPptx(deck));
    const odp=await importOdp(await exportOdp(deck));
    expect(ppt.w).toBeCloseTo(540,1);expect(ppt.h).toBeCloseTo(960,1);
    expect(odp.w).toBeCloseTo(540,0);expect(odp.h).toBeCloseTo(960,0);
  });
  it('skips hidden slides in presentation navigation and persists visibility in PPTX and ODP',async()=>{
    const {app}=await start();
    app.deck.slides=[{els:[textBox('first')]},{hidden:true,els:[textBox('skip')]},{els:[textBox('third')]}];
    app.play(0,true);
    const show=document.querySelector('.show')!;
    expect(show.querySelector('.showstage')!.textContent).toContain('first');
    expect(show.querySelector('.pv-nstage')!.textContent).toContain('third');
    show.querySelector<HTMLButtonElement>('[data-show=next]')!.click();
    expect(show.querySelector('.pv-count')!.textContent).toBe('Slajd 3 z 3');
    show.querySelector<HTMLButtonElement>('[data-show=prev]')!.click();
    expect(show.querySelector('.pv-count')!.textContent).toBe('Slajd 1 z 3');
    show.querySelector<HTMLButtonElement>('[data-show=close]')!.click();
    const ppt=await importPptx(await exportPptx(app.deck));
    const odp=await importOdp(await exportOdp(app.deck));
    expect(ppt.slides.map(s=>!!s.hidden)).toEqual([false,true,false]);
    expect(odp.slides.map(s=>!!s.hidden)).toEqual([false,true,false]);
  });
  it('draws and preserves both arrowheads in native PPTX and ODP lines',async()=>{
    const deck=cleanDeck();deck.slides[0].els=[{id:'arr',type:'arrow',x:10,y:20,w:100,h:50,doubleArrow:true,line:'#332211'}];
    const box=document.createElement('div');paintSlide(box,deck,deck.slides[0]);
    expect(box.querySelector('line')?.getAttribute('marker-start')).toContain('url(');
    expect(box.querySelector('line')?.getAttribute('marker-end')).toContain('url(');
    expect((await importPptx(await exportPptx(deck))).slides[0].els[0]).toMatchObject({type:'arrow',doubleArrow:true});
    expect((await importOdp(await exportOdp(deck))).slides[0].els[0]).toMatchObject({type:'arrow',doubleArrow:true});
  });
  it('preserves size, color and font of an empty formatted ODP paragraph',async()=>{
    const deck=cleanDeck();const t=textBox('empty');
    t.paras=[{runs:[{t:'',size:28,b:true,color:'#123456',font:'Noto Sans'}]}];deck.slides[0].els=[t];
    const round=await importOdp(await exportOdp(deck));
    expect(round.slides[0].els[0].paras?.[0].runs[0]).toMatchObject({t:'',size:28,b:true,color:'#123456',font:'Noto Sans'});
  });
  it('imports typed ODP table values when display paragraphs are absent, preserving display text otherwise',async()=>{
    const deck=cleanDeck(),t=makeTable(2,2);
    t.cells=[['NUM','TXT'],['DATE','DISPLAY']];deck.slides[0].els=[t];
    const zip=await JSZip.loadAsync(await exportOdp(deck));
    let xml=await zip.file('content.xml')!.async('string');
    const before=xml;
    xml=xml.replace('office:value-type="string"><text:p>NUM</text:p>','office:value-type="float" office:value="12.5">')
      .replace('office:value-type="string"><text:p>TXT</text:p>','office:value-type="string" office:string-value="typed text">')
      .replace('office:value-type="string"><text:p>DATE</text:p>','office:value-type="date" office:date-value="2026-12-29">')
      .replace('office:value-type="string"><text:p>DISPLAY</text:p>','office:value-type="float" office:value="100"><text:p>DISPLAY</text:p>');
    expect(xml).not.toBe(before);expect(xml).toContain('office:date-value="2026-12-29"');
    zip.file('content.xml',xml);
    const round=await importOdp(await zip.generateAsync({type:'uint8array'}));
    expect(round.slides[0].els[0].cells).toEqual([['12.5','typed text'],['2026-12-29','DISPLAY']]);
  });
  it('keeps explicit slide background when editing master even when both previously matched',async()=>{
    const {root,app}=await start();
    app.deck.master={bg:'#aabbcc',els:[]};
    app.deck.slides=[{bg:'#aabbcc',els:[]},{els:[]}];
    root.querySelector<HTMLButtonElement>('#master')!.click();
    const bg=root.querySelector<HTMLInputElement>('#bg')!;bg.value='#ff0000';bg.dispatchEvent(new Event('input'));
    expect(app.deck.slides[0].bg).toBe('#aabbcc');
    expect(app.deck.slides[1].bg).toBeUndefined();
    expect(slideBg(app.deck,app.deck.slides[1])).toBe('#ff0000');
  });
  it('aspect-locks vertical and corner resize handles around their opposite edge',()=>{
    const original={x:10,y:20,w:200,h:100};
    expect(resizeImageBox(original,'n',0,-50)).toEqual({x:-40,y:-30,w:300,h:150});
    expect(resizeImageBox(original,'nw',-100,-20)).toEqual({x:-90,y:-30,w:300,h:150});
    expect(resizeImageBox(original,'e',100,0)).toEqual({x:10,y:-5,w:300,h:150});
  });
  it('keeps a combined native PPTX chart instead of silently discarding chart data',async()=>{
    const deck=cleanDeck();deck.slides[0].els=[{id:'chart',type:'chart',x:20,y:20,w:250,h:200,ch:{type:'column',title:'chart',cats:['A'],series:[{name:'Series',vals:[1]}]}}];
    const bytes=await exportPptx(deck);
    expect((await importPptx(bytes)).slides[0].els[0].ch?.series).toHaveLength(1);
    const zip=await JSZip.loadAsync(bytes);
    const path='ppt/charts/chart1.xml',xml=await zip.file(path)!.async('string');
    const series=xml.match(/<c:ser>[\s\S]*?<\/c:ser>/)?.[0];expect(series).toBeTruthy();
    zip.file(path,xml.replace('</c:plotArea>','<c:lineChart><c:grouping val="standard"/>'+series+'</c:lineChart></c:plotArea>'));
    const round=await importPptx(await zip.generateAsync({type:'uint8array'}));expect(round.slides[0].els[0].raw).toBeTruthy();
    const out=await JSZip.loadAsync(await exportPptx(round)),chart=Object.keys(out.files).find(f=>/^ppt\/charts\/[^/]+\.xml$/.test(f))!;
    expect(await out.file(chart)!.async('string')).toContain('<c:lineChart>');
    expect(round.slides[0].els[0].ch).toMatchObject({type:'combo',series:[{kind:'column'},{kind:'line'}]});
  });
});
