import {it,expect,vi,afterEach} from 'vitest';
import {Editor} from '@tiptap/core';
import {createExtensions} from '../src/writer/extensions';
import {writerFindAdapter} from '../src/writer/find';
import {setPara,changeIndent} from '../src/writer/paragraph';
import {mountSlides} from '../src/slides/slideapp';
import {newDeck,THEMES,type Deck} from '../src/slides/model';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';
afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();localStorage.clear();vi.restoreAllMocks();vi.unstubAllGlobals();});
it('P06-049 search remains available but replace cannot edit read-only Writer documents',()=>{
 const ed=new Editor({extensions:createExtensions(),content:'<p>kot i kot</p>'});
 try{
  const a=writerFindAdapter(ed);
  ed.setEditable(false);
  expect(a.search('kot',{matchCase:false,whole:false})).toBe(2);
  a.replaceCurrent('pies');expect(a.replaceAll('pies')).toBe(0);
  expect(ed.getText()).toBe('kot i kot');
  ed.setEditable(true);expect(a.replaceAll('pies')).toBe(2);expect(ed.getText()).toBe('pies i pies');
 }finally{ed.destroy();}
});
it('P06-050 paragraph formatting and list indentation refuse read-only changes',()=>{
 const ed=new Editor({extensions:createExtensions(),content:'<p>Tekst</p><ul><li><p>A</p></li><li><p>B</p></li></ul>'});
 try{
  ed.commands.setTextSelection(2);
  ed.setEditable(false);const before=JSON.stringify(ed.getJSON());
  expect(setPara(ed,()=>({spaceAfter:9}))).toBe(false);expect(changeIndent(ed,1)).toBe(false);
  const pos:number[]=[];ed.state.doc.descendants((node,p)=>{if(node.isText&&node.text==='B')pos.push(p);});
  ed.commands.setTextSelection(pos[0]);expect(changeIndent(ed,1)).toBe(false);
  expect(JSON.stringify(ed.getJSON())).toBe(before);
  ed.setEditable(true);expect(changeIndent(ed,1)).toBe(true);
  expect(JSON.stringify(ed.getJSON())).not.toBe(before);
 }finally{ed.destroy();}
});
it('P06-051 wizard theme styles generated slides without recoloring existing slides or master',async()=>{
 vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
 const root=document.body.appendChild(document.createElement('main')),d=newDeck();
 d.slides[0].bg='#aabbcc';d.master={bg:'#aabbcc',els:[]};
 localStorage.setItem('obp.slides.draft.v1',JSON.stringify({deck:d,cur:0}));
 await mountSlides(root,null);
 const deck=()=> (window as any).__slides.deck as Deck;
 const prior=JSON.stringify(deck().slides[0]),master=JSON.stringify(deck().master);
 const click=(q:string)=>root.querySelector<HTMLButtonElement>(q)!.click();
 click('#slwiz');root.querySelector<HTMLInputElement>('#p-topic')!.value='New';
 root.querySelector<HTMLInputElement>('#p-n')!.value='1';
 const theme=THEMES.find(t=>t.bg!=='#aabbcc')!;
 root.querySelector<HTMLSelectElement>('#p-theme')!.value=theme.id;
 click('[data-x=draft]');
 expect(deck().slides).toHaveLength(3);expect(JSON.stringify(deck().slides[0])).toBe(prior);
 expect(JSON.stringify(deck().master)).toBe(master);expect(deck().slides[1].bg).toBe(theme.bg);expect(deck().slides[2].bg).toBe(theme.bg);
 click('#undo');expect(deck().slides).toHaveLength(1);expect(JSON.stringify(deck().slides[0])).toBe(prior);
 click('#redo');expect(deck().slides).toHaveLength(3);expect(JSON.stringify(deck().master)).toBe(master);
});
async function verify(cases:[string,number|string][]){
 const wb=newWorkbook();cases.forEach(([f],r)=>setCell(wb.sheets[0],r,0,{f}));
 const check=(copy:typeof wb)=>{
  const e=new Evaluator(copy);cases.forEach(([f,want],r)=>{
   expect(copy.sheets[0].cells[r+',0'].f).toBe(f);
   const v=e.value(0,r,0);if(typeof want==='string')expect(String(v)).toBe(want);else expect(v).toBeCloseTo(want,10);
  });
 };
 check(wb);check(await importXlsx(await exportXlsx(wb)));check(await importOds(await exportOds(wb)));
}
it('P06-052 DOLLARDE converts fractional quotations without rounding away the numerator',async()=>{
 await verify([['DOLLARDE(1.02,16)',1.125],['DOLLARDE(1.1,32)',1.3125],['DOLLARDE(-1.02,16.9)',-1.125],['DOLLARDE(1.1,10)',1.1],['DOLLARDE(1,0.5)','#DZIEL/0!'],['DOLLARDE(1,-2)','#LICZBA!']]);
});
it('P06-053 DOLLARFR preserves fractional numerator precision',async()=>{
 await verify([['DOLLARFR(1.125,16)',1.02],['DOLLARFR(1.5,3)',1.15],['DOLLARFR(-1.125,32)',-1.04],['DOLLARFR(1,0)','#DZIEL/0!'],['DOLLARFR(1,-0.5)','#LICZBA!']]);
});
