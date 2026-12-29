import {it,expect,vi} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';
import {calcTable,parseClipboardText} from '../src/writer/clipboard';
import {Editor} from '@tiptap/core';
import {createExtensions} from '../src/writer/extensions';
import {mountSlides} from '../src/slides/slideapp';

async function roundtrip(cases:[string,number|string][],relative=false){
 const wb=newWorkbook(),sh=wb.sheets[0];
 cases.forEach(([f],i)=>setCell(sh,i,0,{f}));
 const check=(copy:typeof wb)=>{const e=new Evaluator(copy);cases.forEach(([f,want],i)=>{
  const v=e.value(0,i,0);
  if(typeof want==='string')expect(String(v),f).toBe(want);
  else if(relative&&want!==0)expect((v as number)/want,f).toBeCloseTo(1,12);
  else expect(v,f).toBeCloseTo(want,12);
 });};
 check(wb);check(await importXlsx(await exportXlsx(wb)));check(await importOds(await exportOds(wb)));
}
it('P07-071: MROUND rejects opposite signs, rounds ties away from zero and survives XLSX/ODS',async()=>{
 await roundtrip([['MROUND(10,3)',9],['MROUND(-10,-3)',-9],['MROUND(5,2)',6],['MROUND(-5,-2)',-6],
 ['MROUND(1.3,0.2)',1.4],['MROUND(5,-2)','#LICZBA!'],['MROUND(-5,2)','#LICZBA!'],['MROUND(0,2)',0],['MROUND(5,0)',0]]);
});
it('P07-072: sample/population dispersion avoids intermediate overflow and underflow',async()=>{
 await roundtrip([['STDEV(1E200,-1E200)',Math.SQRT2*1e200],['STDEVP(1E200,-1E200)',1e200],
 ['STDEV(1E-200,-1E-200)',Math.SQRT2*1e-200],['STDEVP(1E-200,-1E-200)',1e-200],
 ['VARP(1E-150,-1E-150)',1e-300],['STDEV(1E308,1E308)',0],['STDEVP(7,7)',0],
 ['VARP(1E200,-1E200)','#LICZBA!'],['STDEV(4)','#DZIEL/0!']],true);
});
it('P07-073: oversized TSV bypasses table inference without changing literal paste',()=>{
 const oversized='x'.repeat(4*1024*1024)+'\tB\nC\tD';
 expect(calcTable(oversized)).toBeUndefined();
 expect(calcTable(('A\t'.repeat(25001)+'B\n').repeat(2))).toBeUndefined();
 expect(calcTable('A\tB\nC\tD')).toContain('<table>');
 const ed=new Editor({extensions:createExtensions(),content:'<p>Text</p>'});
 try{
  const slice=parseClipboardText('A\tB\nC\tD',ed.state.doc.resolve(1),true);
  expect(slice.content.firstChild?.textContent).toBe('A\tB');
 }finally{ed.destroy();}
});
it('P07-074: formatting toggle announces mixed runs and follows actual object formatting',async()=>{
 vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
 const root=document.body.appendChild(document.createElement('main'));
 try{
  await mountSlides(root,null);
  const deck=(window as any).__slides.deck;
  const first=deck.slides[0].els[0];
  first.paras[0].runs=[{t:'A',b:true},{t:'B'}];
  // Render the modified model, then select the shape in the actual stage.
  root.querySelector<HTMLButtonElement>('#master')!.click();
  root.querySelector<HTMLButtonElement>('#master-close')!.click();
  const shape=Array.from(root.querySelectorAll<HTMLElement>('#stage .sel-el')).find(e=>e.dataset.id===first.id)!;
  shape.dispatchEvent(new MouseEvent('contextmenu',{bubbles:true,cancelable:true,button:2}));
  const bold=root.querySelector<HTMLButtonElement>('#bold')!;
  expect(bold.getAttribute('aria-pressed')).toBe('mixed');
  bold.click();
  expect(bold.getAttribute('aria-pressed')).toBe('true');
  expect(first.paras[0].runs.every((r:any)=>r.b)).toBe(true);
  bold.click();
  expect(bold.getAttribute('aria-pressed')).toBe('false');
 }finally{window.dispatchEvent(new Event('paker:leave'));root.remove();localStorage.clear();vi.unstubAllGlobals();}
});
