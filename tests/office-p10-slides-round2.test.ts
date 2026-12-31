import { afterEach, describe, expect, it, vi } from 'vitest';
import JSZip from 'jszip';
import { blankSlide, newDeck, makeTable, flipSlideElements, animationElements, type Deck, type El } from '../src/slides/model';
import { exportPptx, importPptx } from '../src/slides/pptx';
import { exportOdp, importOdp } from '../src/slides/odp';
import { mountSlides, paintSlide, tableDom, parseChartData, chartToText } from '../src/slides/slideapp';
const cleanDeck=():Deck=>({...newDeck(),slides:[blankSlide()]});
const shape=(id:string,type:El['type']='rect'):El=>({id,type,x:10,y:20,w:100,h:80,fill:'#4488cc',paras:[{runs:[{t:id}]}]});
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
describe('P10 slides second batch regressions',()=>{
  it('mirrors polygon geometry without mirroring its editable text and preserves native mirror attributes',async()=>{
    const deck=cleanDeck();deck.slides[0].els=[{...shape('tri','triangle'),fv:true},{...shape('arrow','rightArrow'),fh:true}];
    const box=document.createElement('div');paintSlide(box,deck,deck.slides[0]);
    expect(box.querySelector('polygon')?.getAttribute('points')).toBe('50,80 100,0 0,0');
    expect(box.querySelectorAll('polygon')[1].getAttribute('points')?.startsWith('100,20')).toBe(true);
    expect(box.querySelector('.txt')?.textContent).toBe('tri');
    for(const result of [await importPptx(await exportPptx(deck)),await importOdp(await exportOdp(deck))]){
      expect(result.slides[0].els.map(e=>[e.type,!!e.fh,!!e.fv])).toEqual([['triangle',false,true],['rightArrow',true,false]]);
    }
  });
  it('offers justify as an editing command and keeps the paragraph alignment across both slide formats',async()=>{
    const {root,app}=await start();
    root.querySelector<HTMLButtonElement>('#add-rect')!.click();
    root.querySelector<HTMLButtonElement>('#al-justify')!.click();
    expect(app.deck.slides[0].els.at(-1).paras[0].align).toBe('justify');
    for(const result of [await importPptx(await exportPptx(app.deck)),await importOdp(await exportOdp(app.deck))]){
      expect(result.slides[0].els.at(-1)?.paras?.[0].align).toBe('justify');
    }
  });
  it('keeps native PPTX chart types that cannot be edited instead of a destructive placeholder',async()=>{
    const deck=cleanDeck();deck.slides[0].els=[{id:'ch',type:'chart',x:10,y:20,w:100,h:100,ch:{type:'column',title:'Test',cats:['a','b'],series:[{name:'a',vals:[1,2]}]}}];
    const zip=await JSZip.loadAsync(await exportPptx(deck));
    const path='ppt/charts/chart1.xml',xml=await zip.file(path)!.async('string');
    const changed=xml.replace(/c:barChart/g,'c:radarChart');expect(changed).not.toBe(xml);
    zip.file(path,changed);
    const round=await importPptx(await zip.generateAsync({type:'uint8array'}));expect(round.slides[0].els[0].raw).toBeTruthy();
    const out=await JSZip.loadAsync(await exportPptx(round)),chart=Object.keys(out.files).find(f=>/^ppt\/charts\/[^/]+\.xml$/.test(f))!;
    expect(await out.file(chart)!.async('string')).toContain('c:radarChart');
  });
  it('rejects duplicate PPTX shape identifiers rather than binding animation to the wrong shape',async()=>{
    const deck=cleanDeck();deck.slides[0].els=[shape('a'),shape('b')];
    const zip=await JSZip.loadAsync(await exportPptx(deck));
    const path='ppt/slides/slide1.xml',xml=await zip.file(path)!.async('string');
    const changed=xml.replace('<p:cNvPr id="3"','<p:cNvPr id="2"');expect(changed).not.toBe(xml);
    zip.file(path,changed);
    await expect(importPptx(await zip.generateAsync({type:'uint8array'}))).rejects.toThrow(/identyfikator kształtu/);
  });
  it('rejects duplicate ODP shape identifiers rather than binding animation to whichever object was last',async()=>{
    const deck=cleanDeck();deck.slides[0].els=[shape('a'),shape('b')];
    const zip=await JSZip.loadAsync(await exportOdp(deck));
    const path='content.xml',xml=await zip.file(path)!.async('string');
    const changed=xml.replace(/<draw:custom-shape /g,'<draw:custom-shape draw:id="same" ');
    expect(changed).not.toBe(xml);
    zip.file(path,changed);
    await expect(importOdp(await zip.generateAsync({type:'uint8array'}))).rejects.toThrow(/identyfikator obiektu/);
  });
  it('does not steal keyboard activation of a toolbar button to start editing the selected object',async()=>{
    const {root}=await start();
    root.querySelector<HTMLButtonElement>('#add-rect')!.click();
    const button=root.querySelector<HTMLButtonElement>('#play')!;button.focus();
    const ev=new KeyboardEvent('keydown',{key:'Enter',bubbles:true,cancelable:true});
    button.dispatchEvent(ev);
    expect(ev.defaultPrevented).toBe(false);expect(root.querySelector('.txt.editing')).toBeNull();
  });

  it('preserves missing chart measurements in editor text, PPTX cache, and embedded data',async()=>{
    const c={type:'line' as const,title:'Test',...parseChartData('Kategoria;Seria\nA;1\nB;\nC;3\nD;')};
    expect(c.series[0]).toMatchObject({vals:[1,0,3,0],missing:[false,true,false,true]});
    expect(chartToText(c)).toContain('B;\nC;3\nD;');
    const deck=cleanDeck();deck.slides[0].els=[{id:'ch',type:'chart',x:10,y:20,w:200,h:100,ch:c}];
    const bytes=await exportPptx(deck),zip=await JSZip.loadAsync(bytes);
    const xml=await zip.file('ppt/charts/chart1.xml')!.async('string');
    const cache=xml.match(/<c:val>[\s\S]*?<\/c:val>/)?.[0]??'';
    expect(cache).toContain('<c:ptCount val="4"/>');expect(cache).not.toContain('idx="1"');expect(cache).not.toContain('idx="3"');
    const workbook=await JSZip.loadAsync(await zip.file('ppt/embeddings/Microsoft_Excel_Sheet1.xlsx')!.async('uint8array'));
    const sheet=await workbook.file('xl/worksheets/sheet1.xml')!.async('string');
    expect(sheet).not.toMatch(/<c\b[^>]*\br="B3"/);expect(sheet).not.toMatch(/<c\b[^>]*\br="B5"/);
    expect((await importPptx(bytes)).slides[0].els[0].ch?.series[0]).toMatchObject({vals:[1,0,3,0],missing:[false,true,false,true]});
  });
  it('pastes a spreadsheet block into an existing slide table safely from the active cell',()=>{
    const el=makeTable(3,3);el.cells=[['old','keep','stay'],['x','y','z'],['u','v','w']];
    const t=tableDom(el,true) as HTMLTableElement;document.body.appendChild(t);
    const td=t.rows[1].cells[1];td.focus();
    const paste=new Event('paste',{bubbles:true,cancelable:true});
    Object.defineProperty(paste,'clipboardData',{value:{getData:(type:string)=>type==='text/plain'?'A\tB\n"<img src=x>"\tD':''}});
    td.dispatchEvent(paste);
    expect(Array.from(t.rows,r=>Array.from(r.cells,c=>c.textContent))).toEqual([['old','keep','stay'],['x','A','B'],['u','<img src=x>','D']]);
    expect(t.querySelector('img')).toBeNull();expect(paste.defaultPrevented).toBe(true);
  });
  it('mirrors a group around its own bounds, leaving text readable and the action reversible',()=>{
    const a=shape('tri','triangle'),b={...shape('label','text'),x:200,w:60};
    const original=[a.x,b.x];
    expect(flipSlideElements([a,b],'fh')).toBe(true);
    expect([a.x,b.x]).toEqual([160,10]);expect(a.fh).toBe(true);expect(b.fh).toBeUndefined();
    expect(b.paras?.[0].runs[0].t).toBe('label');
    expect(flipSlideElements([a,b],'fh')).toBe(true);expect([a.x,b.x]).toEqual(original);expect(a.fh).toBeUndefined();
  });
  it('keeps entrance animation order independent of stacking order in native formats and the slideshow',async()=>{
    const deck=cleanDeck();
    deck.slides[0].els=[{...shape('A'),anim:'appear',animOrder:1},{...shape('B'),anim:'fade',animOrder:0}];
    for(const result of [await importPptx(await exportPptx(deck)),await importOdp(await exportOdp(deck))]){
      expect(result.slides[0].els.map(e=>e.paras?.[0].runs[0].t)).toEqual(['A','B']);
      expect(animationElements(result.slides[0].els).map(e=>e.paras?.[0].runs[0].t)).toEqual(['B','A']);
    }
    const {app}=await start();app.deck.slides=deck.slides;
    app.play(0,true);
    const show=document.querySelector('.show')!;
    const shapes=show.querySelectorAll<HTMLElement>('.showstage .sel-el');
    expect(shapes[0].style.visibility).toBe('hidden');expect(shapes[1].style.visibility).toBe('hidden');
    show.querySelector<HTMLButtonElement>('[data-show=next]')!.click();
    const after=show.querySelectorAll<HTMLElement>('.showstage .sel-el');
    expect(after[0].style.visibility).toBe('hidden');expect(after[1].style.visibility).not.toBe('hidden');
    show.querySelector<HTMLButtonElement>('[data-show=close]')!.click();
  });
});
