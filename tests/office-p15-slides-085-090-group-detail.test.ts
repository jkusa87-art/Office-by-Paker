import {afterEach,it,expect,vi} from 'vitest';
import {blankSlide,newDeck,type Deck,type El} from '../src/slides/model';
import {mountSlides} from '../src/slides/slideapp';
import {exportPptx,importPptx} from '../src/slides/pptx';
import {exportOdp,importOdp} from '../src/slides/odp';
const png='iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+a0uUAAAAASUVORK5CYII=';
const shape=(id:string,props:Partial<El>={}):El=>({id,type:'rect',x:id==='a'?10:200,y:15,w:100,h:50,paras:[{runs:[{t:id}]}],fill:'#446688',line:'#112233',lineW:2,...props});
const deckOf=(els:El[]):Deck=>({...newDeck(),media:{img:'data:image/png;base64,'+png},slides:[{...blankSlide(),els}]});
afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();localStorage.clear();vi.unstubAllGlobals();});
async function launch(deck:Deck){
 localStorage.setItem('obp.slides.draft.v1',JSON.stringify({deck,cur:0}));
 vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
 const root=document.body.appendChild(document.createElement('main'));await mountSlides(root,null);
 const elements=()=>((window as any).__slides.deck.slides[0].els as El[]);
 const key=(key:string)=>document.dispatchEvent(new KeyboardEvent('keydown',{key,ctrlKey:true,cancelable:true,bubbles:true}));
 const selectAll=()=>key('a');
 const menu=(label:string)=>{
  root.querySelector<HTMLElement>('#stage .sel-el:not(.mst)')!.dispatchEvent(new MouseEvent('contextmenu',{bubbles:true,cancelable:true,button:2,clientX:10,clientY:10}));
  const b=Array.from(document.querySelectorAll<HTMLButtonElement>('.ctxmenu button')).find(e=>e.textContent?.includes(label));expect(b).toBeTruthy();b!.click();
 };
 const submit=async(v:string|string[])=>{
  const f=root.querySelector<HTMLFormElement>('form.modal')!;expect(f).toBeTruthy();
  (Array.isArray(v)?v:[v]).forEach((value,i)=>(f.elements.namedItem('f'+i) as HTMLInputElement).value=value);
  f.dispatchEvent(new Event('submit',{bubbles:true,cancelable:true}));await Promise.resolve();await Promise.resolve();
 };
 return {root,elements,selectAll,menu,submit,undo:()=>key('z'),redo:()=>key('y')};
}
async function reopens(deck:Deck,els:El[],key:keyof El,value:unknown){
 deck.slides[0].els=els;
 for(const d of [await importPptx(await exportPptx(deck)),await importOdp(await exportOdp(deck))])expect(d.slides[0].els.map(e=>e[key])).toEqual([value,value]);
}


it('P15-085 crops multiple images independently, preserves mixed unspecified sides and rejects invalid combined crops atomically',async()=>{
 const deck=deckOf([shape('a',{type:'image',img:'img',paras:undefined,crop:{left:.1,top:0,right:.2,bottom:0}}),shape('b',{type:'image',img:'img',paras:undefined,crop:{left:.2,top:0,right:.4,bottom:0}})]);
 const app=await launch(deck);app.selectAll();app.menu('Kadruj obraz');await app.submit(['70','','','']);
 expect(app.elements().map(e=>e.crop?.left)).toEqual([.1,.2]);
 app.menu('Kadruj obraz');await app.submit(['30','','','']);expect(app.elements().map(e=>e.crop?.left)).toEqual([.3,.3]);expect(app.elements().map(e=>e.crop?.right)).toEqual([.2,.4]);
 deck.slides[0].els=app.elements();
 const d=await importPptx(await exportPptx(deck));
 expect(d.slides[0].els.map(e=>e.crop)).toEqual([{left:.3,top:0,right:.2,bottom:0},{left:.3,top:0,right:.4,bottom:0}]);
 // Existing ODP exporter deliberately rejects unsupported source-rectangle cropping instead of losing it.
 await expect(exportOdp(deck)).rejects.toThrow(/kadrowania obrazu w ODP/);
 expect(app.elements().map(e=>e.crop?.right)).toEqual([.2,.4]);
 app.undo();expect(app.elements().map(e=>e.crop?.left)).toEqual([.1,.2]);
});
it('P15-086 edits common text margins without changing unspecified sides or exceeding any selected field',async()=>{
 const deck=deckOf([shape('a',{insets:{left:2,top:3,right:4,bottom:5}}),shape('b',{w:30,insets:{left:6,top:7,right:8,bottom:9}})]);
 const app=await launch(deck);app.selectAll();app.menu('Marginesy pola');await app.submit(['25','','','']);
 expect(app.elements().map(e=>e.insets?.left)).toEqual([2,6]);
 app.menu('Marginesy pola');await app.submit(['10','','','']);expect(app.elements().map(e=>e.insets?.left)).toEqual([10,10]);expect(app.elements().map(e=>e.insets?.right)).toEqual([4,8]);
 deck.slides[0].els=app.elements();for(const d of [await importPptx(await exportPptx(deck)),await importOdp(await exportOdp(deck))]){expect(d.slides[0].els[0].insets?.left).toBeCloseTo(10,1);expect(d.slides[0].els[1].insets?.right).toBeCloseTo(8,1);}
 app.undo();expect(app.elements().map(e=>e.insets?.left)).toEqual([2,6]);
});
function runDeck(key: keyof NonNullable<El['paras']>[number]['runs'][number],a:any,b:any){
 return deckOf([shape('a',{paras:[{runs:[{t:'A',b:true,[key]:a}]}]}),shape('b',{paras:[{runs:[{t:'B',i:true,[key]:b}]}]})]);
}
async function runReopen(deck:Deck,els:El[],key:string,value:unknown){
 deck.slides[0].els=els;
 for(const d of [await importPptx(await exportPptx(deck)),await importOdp(await exportOdp(deck))]){
  const vals=d.slides[0].els.map(e=>(e.paras?.[0].runs[0] as unknown as Record<string,unknown>)?.[key]);
  if(typeof value==='number')for(const v of vals)expect(v).toBeCloseTo(value,1);
  else expect(vals).toEqual([value,value]);
 }
}
it('P15-087 sets language for multiple text objects preserving the text and run formatting',async()=>{
 const deck=runDeck('lang','en-US','de-DE');const app=await launch(deck);app.selectAll();app.menu('Język tekstu obiektu');await app.submit('fr-FR');
 const runs=()=>app.elements().map(e=>e.paras?.[0].runs[0]);expect(runs().map(r=>r?.lang)).toEqual(['fr-FR','fr-FR']);expect(runs()[0]?.b).toBe(true);expect(runs()[1]?.i).toBe(true);
 await runReopen(deck,app.elements(),'lang','fr-FR');app.undo();expect(runs().map(r=>r?.lang)).toEqual(['en-US','de-DE']);
 // Undo restores document content but intentionally clears selection; select both objects again.
 app.selectAll();app.menu('Język tekstu obiektu');await app.submit('pl-PL');expect(runs().map(r=>r?.lang)).toEqual(['pl-PL','pl-PL']);
 deck.slides[0].els=app.elements();
 // PPTX normalizes the default pl-PL to an omitted model property; native ODP retains explicit tags.
 const ppt=await importPptx(await exportPptx(deck)),odp=await importOdp(await exportOdp(deck));
 expect(ppt.slides[0].els.map(e=>e.paras?.[0].runs[0].lang??'pl-PL')).toEqual(['pl-PL','pl-PL']);
 expect(odp.slides[0].els.map(e=>e.paras?.[0].runs[0].lang)).toEqual(['pl-PL','pl-PL']);
 app.undo();expect(runs().map(r=>r?.lang)).toEqual(['en-US','de-DE']);
 app.redo();expect(runs().map(r=>r?.lang)).toEqual(['pl-PL','pl-PL']);
});
it('P15-088 sets common character tracking on multiple text objects with mixed no-change',async()=>{
 const deck=runDeck('tracking',1,2);const app=await launch(deck);app.selectAll();app.menu('Odstępy między znakami');await app.submit('');
 const runs=()=>app.elements().map(e=>e.paras?.[0].runs[0]);expect(runs().map(r=>r?.tracking)).toEqual([1,2]);app.menu('Odstępy między znakami');await app.submit('3');
 expect(runs().map(r=>r?.tracking)).toEqual([3,3]);await runReopen(deck,app.elements(),'tracking',3);app.undo();expect(runs().map(r=>r?.tracking)).toEqual([1,2]);
});
it('P15-089 sets underline color across objects without changing the text colors',async()=>{
 const deck=runDeck('underlineColor','#111111','#222222');const app=await launch(deck);app.selectAll();app.menu('Kolor podkreślenia');await app.submit('#123456');
 const runs=()=>app.elements().map(e=>e.paras?.[0].runs[0]);expect(runs().map(r=>r?.underlineColor)).toEqual(['#123456','#123456']);expect(runs().map(r=>r?.u)).toEqual([true,true]);
 await runReopen(deck,app.elements(),'underlineColor','#123456');app.undo();expect(runs().map(r=>r?.underlineColor)).toEqual(['#111111','#222222']);
});
it('P15-090 sets baseline shift across objects independently of size and retains one undo',async()=>{
 const deck=runDeck('baseline',10,20);const app=await launch(deck);app.selectAll();app.menu('Przesunięcie linii bazowej');await app.submit('25');
 const runs=()=>app.elements().map(e=>e.paras?.[0].runs[0]);expect(runs().map(r=>r?.baseline)).toEqual([25,25]);expect(runs().map(r=>r?.script)).toEqual(['super','super']);
 await runReopen(deck,app.elements(),'baseline',25);app.undo();expect(runs().map(r=>r?.baseline)).toEqual([10,20]);
});
