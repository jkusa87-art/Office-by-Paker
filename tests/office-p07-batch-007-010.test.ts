import {it,expect,afterEach,vi} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator,normalizeFormula} from '../src/sheets/formula';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';
import {Editor} from '@tiptap/core';
import {createExtensions} from '../src/writer/extensions';
import {insertCaption} from '../src/writer/fields';
import {exportDocx} from '../src/io/docx-export';
import {importDocx} from '../src/io/docx-import';
import {exportOdt} from '../src/io/odt-export';
import {importOdt} from '../src/io/odt-import';
import {mountSlides} from '../src/slides/slideapp';
import {newDeck,makeTable,type Deck} from '../src/slides/model';
import {exportPptx,importPptx} from '../src/slides/pptx';
import {exportOdp,importOdp} from '../src/slides/odp';

async function verify(cases:[string,number|string][]){
 const wb=newWorkbook();cases.forEach(([f],r)=>setCell(wb.sheets[0],r,0,{f}));
 const check=(copy:typeof wb)=>{
  const e=new Evaluator(copy);
  cases.forEach(([f,want],r)=>{
   expect(copy.sheets[0].cells[r+',0']?.f).toBe(f);
   const v=e.value(0,r,0);
   if(typeof want==='number')expect(v,f).toBeCloseTo(want,9);else expect(String(v),f).toBe(want);
  });
 };
 check(wb);check(await importXlsx(await exportXlsx(wb)));check(await importOds(await exportOds(wb)));
}
it('P07-007 DATEVALUE converts explicit dates, ignores time and rejects invalid calendar days',async()=>{
 expect(normalizeFormula('DATA.WARTOŚĆ("29.02.2024")')).toBe('DATEVALUE("29.02.2024")');
 const expected=Date.UTC(2024,1,29)/86400000+25569;
 await verify([['DATEVALUE("2024-02-29")',expected],['DATEVALUE("29.02.2024 12:45")',expected],
 ['DATEVALUE("2023-02-29")','#ARG!'],['DATEVALUE("12:30")','#ARG!'],['DATEVALUE(123)','#ARG!']]);
});
it('P07-008 TIMEVALUE handles clock text, meridian, seconds and rejects elapsed time',async()=>{
 await verify([['TIMEVALUE("12:00")',0.5],['TIMEVALUE("6:30 PM")',18.5/24],
 ['TIMEVALUE("12 AM")',0],['TIMEVALUE("12 PM")',0.5],['TIMEVALUE("2024-02-29 06:15:30")',(6*3600+15*60+30)/86400],
 ['TIMEVALUE("24:00")','#ARG!'],['TIMEVALUE("12:60")','#ARG!'],['TIMEVALUE("-1:30")','#ARG!']]);
});
it('P07-009 inserts a table caption in its enclosing block rather than before the whole quote',async()=>{
 const ed=new Editor({extensions:createExtensions(),content:'<blockquote><p>Wstęp</p><table><tr><td>Treść</td></tr></table><p>Koniec</p></blockquote>'});
 const check=(e:Editor)=>{
  const quote=e.state.doc.firstChild!;
  expect(quote.type.name).toBe('blockquote');
  expect(quote.child(0).textContent).toBe('Wstęp');
  expect(quote.child(1).type.name).toBe('paragraph');
  expect(quote.child(1).firstChild?.text).toContain('Tabela ');
  expect(quote.child(2).type.name).toBe('table');
  expect(quote.child(3).textContent).toBe('Koniec');
 };
 try{
  let pos=0;ed.state.doc.descendants((n,p)=>{if(n.isText&&n.text==='Treść')pos=p;});
  ed.commands.setTextSelection(pos);
  insertCaption(ed,'Tabela');check(ed);
  ed.commands.undo();expect(ed.state.doc.firstChild?.child(1).type.name).toBe('table');
  ed.commands.redo();check(ed);
  // DOCX/ODT preserve caption order and text even if another editor represents
  // the enclosing quote as paragraph style rather than a blockquote.
  for(const [save,open] of [[exportDocx,importDocx],[exportOdt,importOdt]] as const){
   const back=new Editor({extensions:createExtensions(),content:(await open(await save(ed.getJSON(),'Test'))).html});
   try{
    const t=back.getText();expect(t.indexOf('Wstęp')).toBeLessThan(t.indexOf('Tabela'));
    expect(t.indexOf('Tabela')).toBeLessThan(t.indexOf('Treść'));
    expect(t.indexOf('Treść')).toBeLessThan(t.indexOf('Koniec'));
   }finally{back.destroy();}
  }
 }finally{ed.destroy();}
});
afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();localStorage.clear();vi.unstubAllGlobals();});
it('P07-010 Tab navigates table cells and adds an undoable row from the last cell',async()=>{
 vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
 const root=document.body.appendChild(document.createElement('main')),d=newDeck(),t=makeTable(2,2);
 t.cells=[['A','B'],['C','D']];d.slides[0].els=[t];
 localStorage.setItem('obp.slides.draft.v1',JSON.stringify({deck:d,cur:0}));
 await mountSlides(root,null);
 const deck=(window as any).__slides.deck as Deck;
 const cell=(r:number,c:number)=>root.querySelector<HTMLElement>('#stage td[data-r="'+r+'"][data-c="'+c+'"][contenteditable]')!;
 const send=(target:EventTarget,key:string,options:KeyboardEventInit={})=>{const e=new KeyboardEvent('keydown',{key,bubbles:true,cancelable:true,...options});target.dispatchEvent(e);return e;};
 root.querySelector<HTMLElement>('#stage .sel-el.table')!.dispatchEvent(new MouseEvent('dblclick',{bubbles:true}));
 await vi.waitFor(()=>expect(document.activeElement).toBe(cell(0,0)));
 expect(send(cell(0,0),'Tab').defaultPrevented).toBe(true);
 expect(document.activeElement).toBe(cell(0,1));
 send(cell(0,1),'Tab',{shiftKey:true});expect(document.activeElement).toBe(cell(0,0));
 cell(1,1).focus();cell(1,1).textContent='Edited';
 expect(send(cell(1,1),'Tab').defaultPrevented).toBe(true);
 await vi.waitFor(()=>expect(document.activeElement).toBe(cell(2,0)));
 expect(deck.slides[0].els[0].cells).toEqual([['A','B'],['C','Edited'],['','']]);
 send(document,'Escape');send(document,'z',{ctrlKey:true});
 expect(deck.slides[0].els[0].cells).toEqual([['A','B'],['C','Edited']]);
 send(document,'y',{ctrlKey:true});
 for(const [save,open] of [[exportPptx,importPptx],[exportOdp,importOdp]] as const)
  expect((await open(await save(deck))).slides[0].els[0].cells).toEqual([['A','B'],['C','Edited'],['','']]);
});
