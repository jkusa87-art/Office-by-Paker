import {it,expect,vi,afterEach} from 'vitest';
import {newSheet} from '../src/sheets/model';
import {Evaluator,adjustFormula,shiftFormula,normalizeFormula} from '../src/sheets/formula';
import {exportOds,importOds,excelToOdf} from '../src/sheets/ods';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {mountSheets} from '../src/sheets/sheetapp';

const ref="'O''Brien'!A1";
function book(){
  const data=newSheet("O'Brien"), summary=newSheet('Total');
  data.cells={'0,0':{v:12},'1,0':{v:15}};
  summary.cells={'0,0':{f:'SUM('+ref+':A2)'},'1,0':{f:'Sales'}};
  return {sheets:[data,summary],names:[{name:'Sales',ref}]};
}
it('evaluates a range with a doubled apostrophe',()=>expect(new Evaluator(book()).value(1,0,0)).toBe(27));
it('adjusts references to a quoted sheet during row insertion',()=>{
  expect(adjustFormula(ref,'Total',"O'Brien",'row',0,1)).toBe("'O''Brien'!A2");
});
it('does not shift spreadsheet-like fragments of long names',()=>{
  expect(shiftFormula('SalesA12+Data_2025+A1',1,1)).toBe('SalesA12+Data_2025+B2');
});
it('preserves punctuation inside a quoted tab during normalization',()=>{
  expect(normalizeFormula("SUMA('A;B'!A1;2)")).toBe("SUM('A;B'!A1,2)");
});
it('preserves commas in ODS sheet names',()=>{
  expect(excelToOdf("'A,B'!A1")).toBe("of:=[$'A,B'.A1]");
});
it.each(['xlsx','ods'])('keeps named and direct references through %s',async format=>{
  const wb=book();
  const data=format==='xlsx'?await exportXlsx(wb):await exportOds(wb);
  if(process.env.OBP_QUOTES_EXPORT) (await import('node:fs')).writeFileSync('../quotes269.'+format,data);
  const result=await (format==='xlsx'?importXlsx:importOds)(data);
  expect(result.names?.[0].ref).toBe(ref);
  expect(result.sheets[1].cells['0,0'].f).toBe('SUM('+ref+':A2)');
  expect(new Evaluator(result).value(1,1,0)).toBe(12);
});
afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();localStorage.clear();vi.unstubAllGlobals();});
async function rename(old:string,name:string){
  vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
  const wb=book(), key='obp.sheets.draft.v1';
  wb.sheets[0].name=old;
  const prefix=old==='Data'?'Data!':"'O''Brien'!";
  wb.names[0].ref=prefix+'A1';
  wb.sheets[1].cells['0,0'].f=prefix+'A1&"Data!A1"';
  localStorage.setItem(key,JSON.stringify({wb}));
  const root=document.body.appendChild(document.createElement('main'));
  await mountSheets(root,null);
  root.querySelector('#tabs [data-i="0"]')!.dispatchEvent(new MouseEvent('dblclick',{bubbles:true}));
  root.querySelector<HTMLInputElement>('.modal input')!.value=name;
  root.querySelector<HTMLButtonElement>('.modal .primary')!.click();
  await Promise.resolve();
  window.dispatchEvent(new Event('pagehide'));
  return JSON.parse(localStorage.getItem(key)!).wb;
}
it('keeps literal text on rename',async()=>{
  expect((await rename('Data','New')).sheets[1].cells['0,0'].f).toBe('New!A1&"Data!A1"');
});
it('quotes a new tab name and updates defined names',async()=>{
  expect((await rename('Data',"O'Brien")).names[0].ref).toBe(ref);
});
it('renames a previously escaped sheet reference',async()=>{
  expect((await rename("O'Brien",'New')).sheets[1].cells['0,0'].f).toBe('New!A1&"Data!A1"');
});
it.runIf(!!process.env.OBP_QUOTES_CALC)('recalculates Calc conversions in both directions',async()=>{
  const {readFileSync}=await import('node:fs');
  for(const wb of [await importOds(readFileSync('../lo241/quotes269.ods')),await importXlsx(readFileSync('../lo241/quotes269.xlsx'))]){
    const ev=new Evaluator(wb);
    expect(ev.value(1,0,0)).toBe(27);
    expect(ev.value(1,1,0)).toBe(12);
  }
});
