import { afterEach, describe, expect, it, vi } from 'vitest';
import JSZip from 'jszip';
import { blankSlide, newDeck, type Deck, type El } from '../src/slides/model';
import { exportPptx, importPptx } from '../src/slides/pptx';
import { exportOdp, importOdp } from '../src/slides/odp';
import { mountSlides, paintSlide } from '../src/slides/slideapp';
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
describe('P10 slides final fixes',()=>{
  it('inserts vertical block arrows with native PPTX and ODP roundtrip and imports native up-arrow shapes',async()=>{
    const {root,app}=await start();
    root.querySelector<HTMLButtonElement>('#add-darr')!.click();
    root.querySelector<HTMLButtonElement>('#add-uarr')!.click();
    const arrows=app.deck.slides[0].els.filter((e:El)=>e.type==='downArrow');
    expect(arrows).toHaveLength(2);expect(arrows.map((e:El)=>!!e.fv)).toEqual([false,true]);
    const deck:Deck={...newDeck(),slides:[{...blankSlide(),els:arrows}]};
    const box=document.createElement('div');paintSlide(box,deck,deck.slides[0]);
    const points=Array.from(box.querySelectorAll('polygon'),p=>p.getAttribute('points'));
    expect(points[0]).toContain('75,220');expect(points[1]).toContain('75,0');
    for(const result of [await importPptx(await exportPptx(deck)),await importOdp(await exportOdp(deck))]){
      expect(result.slides[0].els.map(e=>[e.type,!!e.fv])).toEqual([['downArrow',false],['downArrow',true]]);
    }
    const pzip=await JSZip.loadAsync(await exportPptx(deck));
    const ppath='ppt/slides/slide1.xml',pxml=await pzip.file(ppath)!.async('string');
    pzip.file(ppath,pxml.replace('prst="downArrow"','prst="upArrow"'));
    expect((await importPptx(await pzip.generateAsync({type:'uint8array'}))).slides[0].els[0]).toMatchObject({type:'downArrow',fv:true});
    const ozip=await JSZip.loadAsync(await exportOdp(deck));
    const opath='content.xml',oxml=await ozip.file(opath)!.async('string');
    ozip.file(opath,oxml.replace('draw:type="down-arrow"','draw:type="up-arrow"'));
    expect((await importOdp(await ozip.generateAsync({type:'uint8array'}))).slides[0].els[0]).toMatchObject({type:'downArrow',fv:true});
  });
  it('opens the slide thumbnail context menu using the keyboard and restores focus after Escape',async()=>{
    const {root,app}=await start();
    app.deck.slides[0].name='first';
    app.deck.slides.push({...blankSlide(),name:'second'});
    root.querySelector<HTMLElement>('.thumb[data-i="0"]')!.click();
    const second=root.querySelector<HTMLElement>('.thumb[data-i="1"]')!;
    second.focus();
    const event=new KeyboardEvent('keydown',{key:'F10',shiftKey:true,bubbles:true,cancelable:true});
    second.dispatchEvent(event);
    expect(event.defaultPrevented).toBe(true);expect(app.cur).toBe(1);
    expect(document.activeElement).toBe(document.querySelector('.ctxmenu [role="menuitem"]'));
    expect(document.querySelector('.ctxmenu')?.textContent).toContain('Zmień nazwę slajdu');
    document.activeElement!.dispatchEvent(new KeyboardEvent('keydown',{key:'Escape',bubbles:true,cancelable:true}));
    expect(document.querySelector('.ctxmenu')).toBeNull();
    expect(document.activeElement).toBe(root.querySelector('.thumb[data-i="1"]'));
  });
});
