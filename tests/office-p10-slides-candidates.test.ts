import { afterEach, describe, expect, it, vi } from 'vitest';
import JSZip from 'jszip';
import { blankSlide, newDeck, type Deck, type El } from '../src/slides/model';
import { exportPptx, importPptx } from '../src/slides/pptx';
import { exportOdp, importOdp } from '../src/slides/odp';
import { mountSlides, paintSlide, parasToHtml, htmlToParas } from '../src/slides/slideapp';
const cleanDeck=():Deck=>({...newDeck(),slides:[blankSlide()]});
const nativeChart=(type:'scatter'|'column'):El=>({id:'c',type:'chart',x:10,y:20,w:200,h:100,ch:{type,title:'Test',cats:['1','2'],series:[{name:'a',vals:[10,20]},{name:'b',vals:[30,40]}]}});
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

describe('slides P10 regressions',()=>{
  it('rejects duplicate native PPTX chart-cache point indices rather than overwriting data',async()=>{
    const deck=cleanDeck();deck.slides[0].els=[nativeChart('column')];
    const zip=await JSZip.loadAsync(await exportPptx(deck));
    const path='ppt/charts/chart1.xml',xml=await zip.file(path)!.async('string');
    const changed=xml.replace(/<c:pt idx="1">/,'<c:pt idx="0">');
    expect(changed).not.toBe(xml);
    zip.file(path,changed);
    const kept=(await importPptx(await zip.generateAsync({type:'uint8array'}))).slides[0].els;expect(kept).toHaveLength(1);expect(kept[0].raw).toBeTruthy();expect(kept[0].type).not.toBe('chart');
  });
  it('does not silently align independent PPTX scatter-series X coordinates',async()=>{
    const deck=cleanDeck();deck.slides[0].els=[nativeChart('scatter')];
    const bytes=await exportPptx(deck);
    expect((await importPptx(bytes)).slides[0].els[0].ch?.series).toHaveLength(2);
    const zip=await JSZip.loadAsync(bytes);
    const path='ppt/charts/chart1.xml',xml=await zip.file(path)!.async('string');
    let index=0;
    const changed=xml.replace(/<c:xVal>[\s\S]*?<\/c:xVal>/g,block=>++index===2?block.replace(/<c:v>1<\/c:v>/,'<c:v>99</c:v>'):block);
    expect(index).toBe(2);expect(changed).not.toBe(xml);
    zip.file(path,changed);
    const round=await importPptx(await zip.generateAsync({type:'uint8array'}));expect(round.slides[0].els[0].raw).toBeTruthy();
    const out=await JSZip.loadAsync(await exportPptx(round)),chart=Object.keys(out.files).find(f=>/^ppt\/charts\/[^/]+\.xml$/.test(f))!;
    expect(await out.file(chart)!.async('string')).toContain('<c:v>99</c:v>');
    expect(round.slides[0].els[0].type).toBe('rect');
  });
  it('preserves explicit zero-width ODP strokes, including a zero overriding the default visible stroke',async()=>{
    const deck=cleanDeck();deck.slides[0].els=[{id:'a',type:'rect',x:10,y:20,w:200,h:100,fill:'#fff000',line:'#112233',lineW:2}];
    const zip=await JSZip.loadAsync(await exportOdp(deck));
    const path='content.xml',xml=await zip.file(path)!.async('string');
    const changed=xml.replace(/svg:stroke-width="[^"]+"/,'svg:stroke-width="0pt"');
    expect(changed).not.toBe(xml);
    zip.file(path,changed);
    const round=await importOdp(await zip.generateAsync({type:'uint8array'}));
    expect(round.slides[0].els[0].lineW).toBe(0);
    const box=document.createElement('div');paintSlide(box,round,round.slides[0]);
    expect(box.querySelector<HTMLElement>('.sel-el')?.style.borderWidth).toBe('0px');
  });
  it('retains user-defined slide names including escaped XML characters in both formats',async()=>{
    const deck=cleanDeck();
    deck.slides=[{...blankSlide(),name:'Plan <A> & "B"'},blankSlide(),{...blankSlide(),name:'Slajd3'}];
    expect((await importPptx(await exportPptx(deck))).slides.map(s=>s.name)).toEqual(['Plan <A> & "B"',undefined,'Slajd3']);
    expect((await importOdp(await exportOdp(deck))).slides.map(s=>s.name)).toEqual(['Plan <A> & "B"',undefined,'Slajd3']);
  });
  it('renames a slide with F2 and exposes the name in the thumbnail and status',async()=>{
    const {root,app}=await start();
    const thumb=root.querySelector<HTMLElement>('.thumb[data-i="0"]')!;
    thumb.focus();thumb.dispatchEvent(new KeyboardEvent('keydown',{key:'F2',bubbles:true,cancelable:true}));
    const form=root.querySelector<HTMLFormElement>('.modal-bg form')!;
    expect(form).toBeTruthy();form.querySelector<HTMLInputElement>('input')!.value='Project Alpha';
    form.dispatchEvent(new Event('submit',{bubbles:true,cancelable:true}));
    await vi.waitFor(()=>expect(app.deck.slides[0].name).toBe('Project Alpha'));
    expect(root.querySelector('.thumb[data-i="0"]')?.getAttribute('aria-label')).toContain('Project Alpha');
    expect(root.querySelector('#stats')?.textContent).toContain('Project Alpha');
  });
  it('navigates thumbnails by keyboard through visible slides and holds focus after render',async()=>{
    const {root,app}=await start();
    app.deck.slides.push({...blankSlide(),section:{id:'s',name:'Group'}},blankSlide());
    root.querySelector<HTMLElement>('.thumb[data-i="0"]')!.click();
    root.querySelector<HTMLButtonElement>('.sec-head [data-a="fold"]')!.click();
    const first=root.querySelector<HTMLElement>('.thumb[data-i="0"]')!;
    first.focus();
    first.dispatchEvent(new KeyboardEvent('keydown',{key:'ArrowDown',bubbles:true,cancelable:true}));
    expect(app.cur).toBe(2);expect(document.activeElement).toBe(root.querySelector('.thumb[data-i="2"]'));
    document.activeElement!.dispatchEvent(new KeyboardEvent('keydown',{key:'Home',bubbles:true,cancelable:true}));
    expect(app.cur).toBe(0);expect(document.activeElement).toBe(root.querySelector('.thumb[data-i="0"]'));
  });

  it('keeps strike-through together with underline in PPTX, ODP and editor HTML',async()=>{
    const deck=cleanDeck();deck.slides[0].els=[{id:'txt',type:'text',x:10,y:20,w:200,h:100,paras:[{runs:[{t:'crossed',strike:true,u:true,size:24}]}]}];
    for(const result of [await importPptx(await exportPptx(deck)),await importOdp(await exportOdp(deck))]){
      expect(result.slides[0].els[0].paras?.[0].runs[0]).toMatchObject({t:'crossed',strike:true,u:true});
    }
    const box=document.createElement('div');document.body.appendChild(box);
    box.innerHTML=parasToHtml(deck.slides[0].els[0].paras!);
    expect(box.querySelector('span')?.style.textDecoration).toContain('line-through');
    expect(htmlToParas(box)[0].runs[0]).toMatchObject({strike:true,u:true});
    box.innerHTML='<p><s><span>Nested</span></s></p>';
    expect(htmlToParas(box)[0].runs[0]).toMatchObject({t:'Nested',strike:true});
  });
  it('preserves superscript and subscript runs in PPTX, ODP and editor HTML',async()=>{
    const deck=cleanDeck();deck.slides[0].els=[{id:'txt',type:'text',x:10,y:20,w:200,h:100,paras:[{runs:[{t:'x',size:24},{t:'2',script:'super',size:18},{t:'n',script:'sub',size:18}]},{runs:[{t:'',script:'sub',size:18}]}]}];
    for(const result of [await importPptx(await exportPptx(deck)),await importOdp(await exportOdp(deck))]){
      const paras=result.slides[0].els[0].paras!;
      expect(paras[0].runs.map(r=>r.script)).toEqual([undefined,'super','sub']);
      expect(paras[1].runs[0]).toMatchObject({t:'',script:'sub'});
    }
    const box=document.createElement('div');document.body.appendChild(box);
    box.innerHTML=parasToHtml(deck.slides[0].els[0].paras!);
    const runs=htmlToParas(box)[0].runs;expect(runs.map(r=>r.script)).toEqual([undefined,'super','sub']);
    box.innerHTML='<p><sup><span>2</span></sup><sub><span>n</span></sub></p>';
    expect(htmlToParas(box)[0].runs.map(r=>r.script)).toEqual(['super','sub']);
  });
  it('renders and preserves independently mirrored images in native PPTX and ODP',async()=>{
    const deck=cleanDeck();
    deck.media.png='data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jR1sAAAAASUVORK5CYII=';
    deck.slides[0].els=[
      {id:'a',type:'image',img:'png',x:10,y:20,w:100,h:50,fh:true},
      {id:'b',type:'image',img:'png',x:150,y:20,w:100,h:50,fv:true},
      {id:'c',type:'image',img:'png',x:300,y:20,w:100,h:50,fh:true,fv:true},
    ];
    const box=document.createElement('div');paintSlide(box,deck,deck.slides[0]);
    expect(Array.from(box.querySelectorAll('img')).map(img=>img.style.transform.replace(/\s+/g,'').replace(/^scale\(-1\)$/,'scale(-1,-1)'))).toEqual(['scale(-1,1)','scale(1,-1)','scale(-1,-1)']);
    for(const result of [await importPptx(await exportPptx(deck)),await importOdp(await exportOdp(deck))]){
      expect(result.slides[0].els.map(e=>[!!e.fh,!!e.fv])).toEqual([[true,false],[false,true],[true,true]]);
    }
  });

  it('inserts multiple selected images into the same slide in one undoable operation',async()=>{
    const {root,app}=await start();
    vi.stubGlobal('Image',class{
      naturalWidth=100;naturalHeight=50;onload?:()=>void;
      set src(_uri:string){this.onload?.();}
    });
    const input=root.querySelector<HTMLInputElement>('#imginput')!;
    expect(input.multiple).toBe(true);
    Object.defineProperty(input,'files',{configurable:true,value:[new File(['a'],'one.png',{type:'image/png'}),new File(['b'],'two.png',{type:'image/png'})]});
    input.dispatchEvent(new Event('change'));
    await vi.waitFor(()=>expect(app.deck.slides[0].els.filter((e:El)=>e.type==='image')).toHaveLength(2));
    const images=app.deck.slides[0].els.filter((e:El)=>e.type==='image');
    expect(images[0].img).not.toBe(images[1].img);expect(images[0].x).not.toBe(images[1].x);
    root.querySelector<HTMLButtonElement>('#undo')!.click();
    expect(app.deck.slides[0].els.filter((e:El)=>e.type==='image')).toHaveLength(0);
  });
});
