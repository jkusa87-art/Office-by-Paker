import {afterEach,expect,it,vi} from 'vitest';
import JSZip from 'jszip';
import {newDeck,blankSlide,makeTable,type Deck} from '../src/slides/model';
import {exportPptx,importPptx} from '../src/slides/pptx';
import {mountSlides,paintSlide} from '../src/slides/slideapp';
import * as ui from '../src/ui';

afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();localStorage.clear();vi.restoreAllMocks();vi.unstubAllGlobals();});
async function chartZip(){
 const deck=newDeck();deck.slides=[blankSlide()];
 deck.slides[0].els=[{id:'chart',type:'chart',x:10,y:10,w:400,h:300,ch:{type:'column',title:'Test',cats:['A','B'],series:[{name:'Series',vals:[1,2]}]}}];
 return JSZip.loadAsync(await exportPptx(deck));
}
it('P02-020 reads charts independently of the XML namespace prefix',async()=>{
 const z=await chartZip(),path='ppt/slides/slide1.xml';
 const xml=await z.file(path)!.async('string');
 z.file(path,xml.replace(/<c:chart\b/g,'<alt:chart').replace(/xmlns:c=/g,'xmlns:alt='));
 const deck=await importPptx(await z.generateAsync({type:'uint8array'}));
 expect(deck.slides[0].els[0].ch?.series).toEqual([{name:'Series',vals:[1,2]}]);
});
it('P02-021 rejects excessive and malformed chart cache indices before expanding arrays',async()=>{
 const path='ppt/charts/chart1.xml';
 for(const index of ['100000','4294967294','1abc','-1']){
   const z=await chartZip(),xml=await z.file(path)!.async('string');
   expect(xml).toContain('idx="0"');
   z.file(path,xml.replace(/idx="0"/g,'idx="'+index+'"'));
   await expect(importPptx(await z.generateAsync({type:'uint8array'}))).rejects.toThrow(/indeks/);
 }
 const z=await chartZip(),xml=await z.file(path)!.async('string');
 z.file(path,xml.replace(/<c:v>2<\/c:v>/g,'<c:v>Infinity</c:v>'));
 await expect(importPptx(await z.generateAsync({type:'uint8array'}))).rejects.toThrow(/liczbowa/);
});
async function setup(deck=newDeck()){
 vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
 localStorage.setItem('obp.slides.draft.v1',JSON.stringify({deck}));
 const root=document.body.appendChild(document.createElement('main'));await mountSlides(root,null);
 const current=()=>((window as unknown as {__slides:{deck:Deck}}).__slides.deck);
 return {root,current};
}
it('P02-022 reports malformed chart data without inserting an object',async()=>{
 const {root,current}=await setup(),before=JSON.stringify(current());
 vi.spyOn(ui,'dialog').mockResolvedValue(['Kolumnowy','Bad','Kategoria;Seria\n"unfinished;2']);
 const toast=vi.spyOn(ui,'toast');
 root.querySelector<HTMLButtonElement>('#add-chart')!.click();
 await vi.waitFor(()=>expect(toast).toHaveBeenCalledWith(root,expect.stringContaining('Niepoprawne dane wykresu')));
 expect(JSON.stringify(current())).toBe(before);
});
it('P02-023 preserves malformed tab-separated clipboard content as plain text',async()=>{
 const {current}=await setup(),raw='"unfinished\t2';
 const event=Object.assign(new Event('paste',{cancelable:true,bubbles:true}),{
  clipboardData:{files:[],getData:(type:string)=>type==='text/plain'?raw:''}
 });
 document.dispatchEvent(event);
 expect(event.defaultPrevented).toBe(true);
 const last=current().slides[0].els.at(-1)!;
 expect(last.type).toBe('text');expect(last.paras?.[0].runs[0].t).toBe(raw);
});
it('P02-024 same-ID master object is neither edited nor mistaken for the current table',async()=>{
 const deck=newDeck(),master=makeTable(2,2),table=makeTable(2,2);
 master.id=table.id='same';master.cells![0][0]='Master';table.cells![0][0]='Slide';
 deck.master={els:[master]};deck.slides[0].els=[table];
 const box=document.createElement('div');paintSlide(box,deck,deck.slides[0],'same');
 expect(box.querySelector('.mst td[contenteditable]')).toBeNull();
 expect(box.querySelector('.sel-el:not(.mst) td[contenteditable]')).not.toBeNull();
 const {root,current}=await setup(deck);
 root.querySelector('#stage .mst')!.dispatchEvent(new MouseEvent('dblclick',{bubbles:true}));
 expect(root.querySelector('#stage .editing')).toBeNull();
 root.querySelector('#stage .sel-el:not(.mst)')!.dispatchEvent(new MouseEvent('dblclick',{bubbles:true}));
 const td=root.querySelector('#stage .sel-el:not(.mst) td')!;
 td.textContent='Changed';
 root.querySelector<HTMLButtonElement>('#tb-header')!.click();
 expect(current().slides[0].els[0].cells?.[0][0]).toBe('Changed');
 expect(current().master?.els[0].cells?.[0][0]).toBe('Master');
});
