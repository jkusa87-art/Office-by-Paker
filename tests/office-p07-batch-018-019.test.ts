import {it,expect} from 'vitest';
import {Editor} from '@tiptap/core';
import {createExtensions} from '../src/writer/extensions';
import {addBookmark,listBookmarks} from '../src/writer/fields';
import {exportDocx} from '../src/io/docx-export';
import {importDocx} from '../src/io/docx-import';
import {exportOdt} from '../src/io/odt-export';
import {importOdt} from '../src/io/odt-import';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';

it('P07-018 IRR and XIRR solve zero present value for regular and dated flows',async()=>{
 const wb=newWorkbook(),sh=wb.sheets[0];
 [-70000,12000,15000,18000,21000,26000].forEach((v,r)=>setCell(sh,r,0,{v}));
 [-10000,2750,4250,3250,2750].forEach((v,r)=>setCell(sh,r,1,{v}));
 ['DATE(2008,1,1)','DATE(2008,3,1)','DATE(2008,10,30)','DATE(2009,2,15)','DATE(2009,4,1)'].forEach((f,r)=>setCell(sh,r,2,{f}));
 [-100,230,-132].forEach((v,r)=>setCell(sh,r,3,{v}));
 const cases:[string,number|string][]=[
 ['IRR(A1:A5)',-0.021],
 ['IRR(A1:A6)',0.087],
 ['IRR(A1:A3,-0.1)',-0.444],
 ['XIRR(B1:B5,C1:C5)',0.373362535],
 ['IRR(D1:D3,0.09)',0.1],
 ['IRR(D1:D3,0.21)',0.2],
 ['IRR(A2:A6)','#LICZBA!'],
 ['IRR(A1:A6,-1)','#LICZBA!'],
 ['XIRR(B1:B4,C1:C5)','#LICZBA!']];
 cases.forEach(([f],r)=>setCell(sh,r,5,{f}));
 setCell(sh,9,5,{f:'NPV(F2,A1:A6)'});
 setCell(sh,10,5,{f:'XNPV(F4,B1:B5,C1:C5)'});
 const check=(copy:typeof wb)=>{const ev=new Evaluator(copy);cases.forEach(([f,want],r)=>{
  expect(copy.sheets[0].cells[r+',5']?.f).toBe(f);
  const got=ev.value(0,r,5);
  if(typeof want==='number')expect(got,f).toBeCloseTo(want,r<3?3:7);else expect(String(got),f).toBe(want);
 });
 expect(ev.value(0,9,5)).toBeCloseTo(0,5);expect(ev.value(0,10,5)).toBeCloseTo(0,5);
 };
 check(wb);check(await importXlsx(await exportXlsx(wb)));check(await importOds(await exportOds(wb)));
});

it('P07-019 invalid bookmark replacement never deletes an existing reference target',async()=>{
 const ed=new Editor({extensions:createExtensions(),content:'<p>First</p><pre><code>code</code></pre><p>Second</p>'});
 try{
  expect(addBookmark(ed,'Target',1,6)).toBe(true);
  const original=ed.getJSON();
  let code=0;ed.state.doc.descendants((node,pos)=>{if(node.type.name==='codeBlock')code=pos+1;});
  expect(code).toBeGreaterThan(0);
  expect(addBookmark(ed,'Target',code,code+4)).toBe(false);
  expect(addBookmark(ed,'Target',1,1)).toBe(false);
  expect(addBookmark(ed,'Target',-1,4)).toBe(false);
  expect(addBookmark(ed,'Target',1,ed.state.doc.content.size+1)).toBe(false);
  expect(ed.getJSON()).toEqual(original);
  for(const [save,open] of [[exportDocx,importDocx],[exportOdt,importOdt]] as const){
   const copy=new Editor({extensions:createExtensions(),content:(await open(await save(ed.getJSON(),'Test'))).html});
   try{expect(listBookmarks(copy.state.doc).map(b=>[b.name,b.text])).toEqual([['Target','First']]);}finally{copy.destroy();}
  }
  ed.setEditable(false);
  expect(addBookmark(ed,'Target',2,5)).toBe(false);expect(ed.getJSON()).toEqual(original);
 }finally{ed.destroy();}
});
