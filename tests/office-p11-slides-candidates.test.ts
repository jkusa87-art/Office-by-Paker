import { afterEach, describe, expect, it, vi } from 'vitest';
import JSZip from 'jszip';
import { blankSlide, newDeck, type Deck } from '../src/slides/model';
import { exportPptx, importPptx } from '../src/slides/pptx';
import { exportOdp, importOdp } from '../src/slides/odp';
import { mountSlides, paintSlide, parasToHtml, htmlToParas } from '../src/slides/slideapp';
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
describe('P11 slide regression candidates',()=>{
  it('imports ODP half-turned connectors with transformed endpoints and correct arrow direction',async()=>{
    const deck=cleanDeck();deck.slides[0].els=[{id:'a',type:'arrow',x:10,y:20,w:100,h:50,line:'#123456'}];
    const zip=await JSZip.loadAsync(await exportOdp(deck));
    const path='content.xml',xml=await zip.file(path)!.async('string');
    zip.file(path,xml.replace('<draw:line ','<draw:line draw:transform="rotate(3.141592653589793) translate(200pt 150pt)" '));
    const actual=(await importOdp(await zip.generateAsync({type:'uint8array'}))).slides[0].els[0];
    expect(actual).toMatchObject({type:'arrow',fh:true,fv:true});
    expect(actual.x).toBeCloseTo(90,1);expect(actual.y).toBeCloseTo(80,1);
    expect(actual.w).toBeCloseTo(100,1);expect(actual.h).toBeCloseTo(50,1);
    const round=(await importOdp(await exportOdp({...deck,slides:[{els:[actual]}]}))).slides[0].els[0];
    expect(round).toMatchObject({type:'arrow',fh:true,fv:true});
  });
  it('uses duplicate and delete shortcuts on the focused slide thumbnail, not its selected drawing objects',async()=>{
    const {root,app}=await start();
    app.deck.slides[0].name='original';
    const layout=root.querySelector<HTMLSelectElement>('#layout')!;layout.value='blank';layout.dispatchEvent(new Event('change'));
    app.deck.slides[1].name='second';
    root.querySelector<HTMLElement>('.thumb[data-i="0"]')!.click();
    const second=root.querySelector<HTMLElement>('.thumb[data-i="1"]')!;
    second.focus();second.dispatchEvent(new KeyboardEvent('keydown',{key:'d',ctrlKey:true,bubbles:true,cancelable:true}));
    expect(app.deck.slides.map((s:any)=>s.name)).toEqual(['original','second','second']);
    expect(app.cur).toBe(2);expect(document.activeElement).toBe(root.querySelector('.thumb[data-i="2"]'));
    document.activeElement!.dispatchEvent(new KeyboardEvent('keydown',{key:'Delete',bubbles:true,cancelable:true}));
    expect(app.deck.slides.map((s:any)=>s.name)).toEqual(['original','second']);
    expect(app.cur).toBe(1);expect(document.activeElement).toBe(root.querySelector('.thumb[data-i="1"]'));
    root.querySelector<HTMLButtonElement>('#undo')!.click();expect(app.deck.slides).toHaveLength(3);
  });
  it('reports a missing explicitly related PPTX notes part instead of losing speaker notes silently',async()=>{
    const deck=cleanDeck();deck.slides[0].notes='Important speaker notes';
    const bytes=await exportPptx(deck);
    expect((await importPptx(bytes)).slides[0].notes).toBe(deck.slides[0].notes);
    const zip=await JSZip.loadAsync(bytes);
    expect(zip.file('ppt/notesSlides/notesSlide1.xml')).not.toBeNull();
    zip.remove('ppt/notesSlides/notesSlide1.xml');
    await expect(importPptx(await zip.generateAsync({type:'uint8array'}))).rejects.toThrow(/brak pliku notatek slajdu/);
  });
  it('edits and preserves paragraph writing direction and physical alignment in HTML, PPTX and ODP',async()=>{
    const {root,app}=await start();
    root.querySelector<HTMLButtonElement>('#add-rect')!.click();
    root.querySelector<HTMLButtonElement>('#dir-rtl')!.click();
    expect(app.deck.slides[0].els.at(-1).paras[0].dir).toBe('rtl');
    const deck=cleanDeck();
    deck.slides[0].els=[{id:'txt',type:'text',x:10,y:20,w:200,h:100,paras:[
      {dir:'rtl',align:'right',runs:[{t:'مرحبا 123',size:24}]},
      {dir:'ltr',runs:[{t:'ABC 123',size:24}]},
      {dir:'rtl',runs:[{t:'שלום',size:24}]},
    ]}];
    const box=document.createElement('div');document.body.appendChild(box);box.innerHTML=parasToHtml(deck.slides[0].els[0].paras!);
    expect(Array.from(box.querySelectorAll('p'),p=>p.dir)).toEqual(['rtl','ltr','rtl']);
    expect(htmlToParas(box).map(p=>p.dir)).toEqual(['rtl','ltr','rtl']);
    for(const result of [await importPptx(await exportPptx(deck)),await importOdp(await exportOdp(deck))]){
      const paras=result.slides[0].els[0].paras!;
      expect(paras.map(p=>[p.dir,p.align??'left'])).toEqual([['rtl','right'],['ltr','left'],['rtl','left']]);
    }
  });

  it('creates safe text hyperlinks and retains them through native formats while blocking executable targets',async()=>{
    const {root,app}=await start();
    root.querySelector<HTMLButtonElement>('#add-rect')!.click();
    const href='https://example.org/details?a=1&b=2';
    root.querySelector<HTMLButtonElement>('#link')!.click();
    const form=root.querySelector<HTMLFormElement>('.modal-bg form')!;form.querySelector<HTMLInputElement>('input')!.value=href;
    form.dispatchEvent(new Event('submit',{bubbles:true,cancelable:true}));
    await vi.waitFor(()=>expect(app.deck.slides[0].els.at(-1).paras[0].runs[0].href).toBe(href));
    const deck=cleanDeck();deck.slides[0].els=[{id:'txt',type:'text',x:10,y:20,w:200,h:100,paras:[{runs:[
      {t:'safe link',href,size:24},{t:'unsafe plain text',href:'javascript:alert(1)',size:24}
    ]}]}];
    for(const result of [await importPptx(await exportPptx(deck)),await importOdp(await exportOdp(deck))]){
      const runs=result.slides[0].els[0].paras?.[0].runs!;
      expect(runs.map(r=>[r.t,r.href])).toEqual([['safe link',href],['unsafe plain text',undefined]]);
    }
    const box=document.createElement('div');document.body.appendChild(box);
    box.innerHTML=parasToHtml(deck.slides[0].els[0].paras!);
    expect(box.querySelector('a')).toBeNull();expect(htmlToParas(box)[0].runs[0].href).toBe(href);
    paintSlide(box,deck,deck.slides[0],undefined,true);
    const links=box.querySelectorAll<HTMLAnchorElement>('a');
    expect(links).toHaveLength(1);expect(links[0].getAttribute('href')).toBe(href);
    expect(links[0].rel).toContain('noopener');expect(box.textContent).toContain('unsafe plain text');
  });
  it('changes and removes outline width through the editor, retaining visible widths in both native formats',async()=>{
    const {root,app}=await start();root.querySelector<HTMLButtonElement>('#add-rect')!.click();
    const width=root.querySelector<HTMLSelectElement>('#line-width')!;
    width.value='6';width.dispatchEvent(new Event('change'));
    const rect=app.deck.slides[0].els.at(-1);
    expect(rect.lineW).toBe(6);expect(rect.line).toBeTruthy();
    for(const result of [await importPptx(await exportPptx(app.deck)),await importOdp(await exportOdp(app.deck))]){
      expect(result.slides[0].els.at(-1)?.lineW).toBeCloseTo(6,1);
    }
    width.value='0';width.dispatchEvent(new Event('change'));
    expect(app.deck.slides[0].els.at(-1).lineW).toBe(0);
    const shape=Array.from(root.querySelectorAll<HTMLElement>('.sel-el')).find(e=>e.dataset.id===rect.id);
    expect(shape?.style.borderWidth).toBe('0px');
  });
});
