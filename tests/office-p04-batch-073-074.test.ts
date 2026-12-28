import {afterEach,expect,it,vi} from 'vitest';
import {mountSlides} from '../src/slides/slideapp';
import {newDeck,type Deck} from '../src/slides/model';
import {exportPptx,importPptx} from '../src/slides/pptx';
import {exportOdp,importOdp} from '../src/slides/odp';
import * as ui from '../src/ui';

afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();localStorage.clear();vi.restoreAllMocks();vi.unstubAllGlobals();});
async function setup(w=960,h=540){
 vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
 const deck=newDeck();deck.w=w;deck.h=h;
 localStorage.setItem('obp.slides.draft.v1',JSON.stringify({deck}));
 const root=document.body.appendChild(document.createElement('main'));await mountSlides(root,null);
 const current=()=>((window as unknown as {__slides:{deck:Deck}}).__slides.deck);
 const click=(q:string)=>root.querySelector<HTMLButtonElement>(q)!.click();
 return {root,current,click};
}
it('P04-073 new shapes and charts fit custom slide dimensions, PPTX stays editable and ODP preserves raster geometry',async()=>{
 const {current,click}=await setup(240,320);
 click('#add-rect');click('#add-arrow');
 const shapes=current().slides[0].els;
 expect(shapes.map(x=>x.type)).toContain('rect');
 expect(shapes.map(x=>x.type)).toContain('arrow');
 // Chart rasterization is not available in jsdom: simulate a decode failure
 // and verify the actual editable chart, not a synthetic screenshot.
 class FailedImage {onerror:()=>void=()=>{};set src(_s:string){queueMicrotask(()=>this.onerror());}}
 vi.stubGlobal('Image',FailedImage);
 vi.spyOn(ui,'dialog').mockResolvedValue(['Kolumnowy','Test','Kategoria;Seria\nA;2']);
 click('#add-chart');
 await vi.waitFor(()=>expect(current().slides[0].els.some(e=>e.type==='chart')).toBe(true));
 const fit=(d:Deck)=>{
  for(const e of d.slides[0].els.filter(e=>['rect','arrow','chart'].includes(e.type))){
   expect(e.x).toBeGreaterThanOrEqual(-0.02);expect(e.y).toBeGreaterThanOrEqual(-0.02);
   expect(e.x+e.w).toBeLessThanOrEqual(d.w+0.02);
   expect(e.y+e.h).toBeLessThanOrEqual(d.h+0.02);
  }
 };
 fit(current());
 expect(current().slides[0].els.find(e=>e.type==='chart')?.ch?.series[0].vals).toEqual([2]);
 click('#undo');expect(current().slides[0].els.some(e=>e.type==='chart')).toBe(false);
 click('#redo');fit(current());
 const pptx=await importPptx(await exportPptx(current()));
 fit(pptx);expect(pptx.slides[0].els.find(e=>e.type==='chart')?.ch?.series[0].vals).toEqual([2]);
 // ODP currently exports charts as images, not native chart objects.
 // Use a tiny synthetic raster fixture to test the real geometry round-trip,
 // independently of the mocked decoding error in this jsdom test.
 const copy:Deck=JSON.parse(JSON.stringify(current()));
 const chart=copy.slides[0].els.find(e=>e.type==='chart')!;
 chart.img='fixture';copy.media.fixture='data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+a+ZkAAAAASUVORK5CYII=';
 const odp=await importOdp(await exportOdp(copy));
 fit(odp);expect(odp.slides[0].els.some(e=>e.type==='rect')).toBe(true);
 const raster=odp.slides[0].els.find(e=>e.type==='image')!;
 expect(raster).toBeTruthy();
 for(const k of ['x','y','w','h'] as const)expect(raster[k]).toBeCloseTo(chart[k],1);
});
it('P04-074 keys focused on modal buttons do not delete or duplicate the selected slide object',async()=>{
 const {root,current,click}=await setup();
 click('#add-rect');const count=current().slides[0].els.length;
 click('#add-table');
 const button=root.querySelector<HTMLButtonElement>('.modal-bg button')!;
 expect(button).toBeTruthy();button.focus();
 for(const [key,ctrlKey] of [['Delete',false],['d',true]] as const)
   button.dispatchEvent(new KeyboardEvent('keydown',{key,ctrlKey,bubbles:true,cancelable:true}));
 expect(current().slides[0].els.length).toBe(count);
});
