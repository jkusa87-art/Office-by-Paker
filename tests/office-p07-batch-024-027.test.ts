import {it,expect,vi} from 'vitest';
import {Editor} from '@tiptap/core';
import {createExtensions} from '../src/writer/extensions';
import {mergeDocument,readData,tableToData} from '../src/writer/mailmerge';
import {refreshDocumentFields} from '../src/writer/fields';
import {exportDocx} from '../src/io/docx-export';
import {importDocx} from '../src/io/docx-import';
import {exportOdt} from '../src/io/odt-export';
import {importOdt} from '../src/io/odt-import';
import {parseCsv,parseSeparated} from '../src/io/delimited';
import {newDeck,blankSlide,applyTheme,THEMES,type El} from '../src/slides/model';
import {exportPptx,importPptx} from '../src/slides/pptx';
import {exportOdp,importOdp} from '../src/slides/odp';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator,normalizeFormula} from '../src/sheets/formula';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';

it('P07-024 mail merge preserves independent bookmark targets and refreshes the cached references per record',async()=>{
 const ed=new Editor({extensions:createExtensions(),content:'<p></p>'});
 try{
  const source={type:'doc',content:[
   {type:'paragraph',content:[{type:'mergeField',attrs:{name:'Name'},marks:[{type:'bookmark',attrs:{name:'Customer'}}]}]},
   {type:'paragraph',content:[{type:'xref',attrs:{target:'Customer',text:'stale'}}]}
  ]};
  const merged=mergeDocument(source,[{Name:'Ala'},{Name:'Ola'}]);
  const result=refreshDocumentFields(ed.schema.nodeFromJSON(merged));
  const refs:string[][]=[],bookmarks:string[]=[];
  result.descendants(n=>{if(n.type.name==='xref')refs.push([n.attrs.target,n.attrs.text]);for(const m of n.marks)if(m.type.name==='bookmark')bookmarks.push(m.attrs.name);});
  expect(bookmarks).toHaveLength(2);expect(bookmarks[0]).toBe('Customer');expect(bookmarks[1]).not.toBe(bookmarks[0]);
  expect(refs).toEqual([[bookmarks[0],'Ala'],[bookmarks[1],'Ola']]);
  for(const [save,open] of [[exportDocx,importDocx],[exportOdt,importOdt]] as const){
   const {html}=await open(await save(result.toJSON(),'Test'));
   const root=document.createElement('div');root.innerHTML=html;
   const targets=Array.from(root.querySelectorAll('[data-xref]')).map(el=>[el.getAttribute('data-xref'),el.textContent]);
   expect(targets).toEqual(refs);
   expect(Array.from(root.querySelectorAll('[data-bm]')).map(el=>el.getAttribute('data-bm'))).toEqual(bookmarks);
  }
 }finally{ed.destroy();}
});

it('P07-025 oversized mail merge inputs are rejected before reading or expanding dense records',async()=>{
 const reader=vi.fn(async()=>new ArrayBuffer(0));
 const file={name:'large.csv',size:32*1024*1024+1,arrayBuffer:reader} as unknown as File;
 await expect(readData(file)).rejects.toThrow(/za duże/);expect(reader).not.toHaveBeenCalled();
 expect(parseSeparated('a,b\nc,d',',',4)).toEqual([['a','b'],['c','d']]);
 expect(()=>parseSeparated('a,b\nc,d',',',3)).toThrow(/limit/);
 expect(()=>parseCsv('a;b\nc;d',3)).toThrow(/limit/);
 const fields=Array.from({length:1001},(_,i)=>'F'+i);
 const table=[fields,...Array.from({length:1000},()=>['record'])];
 expect(()=>tableToData(table)).toThrow(/za duże/);
});

it('P07-026 theme changes keep text on filled and transparent presentation shapes readable',async()=>{
 const shape=(id:string,x:number,fill?:string):El=>({id,type:'rect',x,y:50,w:100,h:50,fill,paras:[{runs:[{t:id,color:'#000000',size:20}]}]});
 const a=shape('filled',20,'#ffffff'),b=shape('transparent',200);
 const deck=newDeck();deck.slides=[blankSlide()];deck.slides[0].els=[a,b];
 applyTheme(deck,THEMES.find(t=>t.id==='dark')!);
 expect(a.fill).toBe('#63b3ed');expect(a.paras![0].runs[0].color).toBe('#000000');
 expect(b.paras![0].runs[0].color).toBe('#e2e8f0');
 for(const [save,open] of [[exportPptx,importPptx],[exportOdp,importOdp]] as const){
  const copy=await open(await save(deck));
  expect(copy.slides[0].els.map(e=>e.paras?.[0].runs[0].color?.toLowerCase())).toEqual(['#000000','#e2e8f0']);
 }
});

it('P07-027 GAMMALN stays finite beyond the factorial limit and survives XLSX/ODS',async()=>{
 const wb=newWorkbook(),sh=wb.sheets[0];
 const cases:[string,number|string][]=[['GAMMALN(4)',Math.log(6)],['GAMMALN(0.5)',Math.log(Math.PI)/2],['GAMMALN(0.25)',1.2880225246980774],['GAMMALN(201)',863.2319871924054],['GAMMALN(1)',0],['GAMMALN(0)','#LICZBA!'],['GAMMALN(-2)','#LICZBA!'],['GAMMALN("abc")','#ARG!']];
 expect(normalizeFormula('ROZKŁAD.LIN.GAMMA(4)')).toBe('GAMMALN(4)');
 cases.forEach(([f],r)=>setCell(sh,r,0,{f}));
 const check=(copy:typeof wb)=>{const ev=new Evaluator(copy);cases.forEach(([f,want],r)=>{
  expect(copy.sheets[0].cells[r+',0']?.f).toBe(f);
  const got=ev.value(0,r,0);if(typeof want==='number')expect(got,f).toBeCloseTo(want,9);else expect(String(got),f).toBe(want);
 });};
 check(wb);check(await importXlsx(await exportXlsx(wb)));check(await importOds(await exportOds(wb)));
});
