import {it,expect,vi,afterEach} from 'vitest';
import {newSheet,type Workbook} from '../src/sheets/model';
import {Evaluator,adjustFormula,shiftFormula} from '../src/sheets/formula';
import {mountSheets} from '../src/sheets/sheetapp';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';
import JSZip from 'jszip';

afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();localStorage.clear();vi.unstubAllGlobals();});
async function removeTab(){
  vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
  vi.stubGlobal('confirm',()=>true);
  const a=newSheet("O'Brien"),b=newSheet('Total'),key='obp.sheets.draft.v1';
  a.cells['0,0']={v:7};
  b.cells={'0,0':{f:"SUM('O''Brien'!A1:A2)"},'1,0':{f:'Sales'},'2,0':{f:'"O\'Brien!A1"&A4'}};
  const wb={sheets:[a,b],names:[{name:'Sales',ref:"'O''Brien'!$A$1"}]};
  localStorage.setItem(key,JSON.stringify({wb}));
  const root=document.body.appendChild(document.createElement('main'));
  await mountSheets(root,null);
  function click(id:string):Workbook{
    root.querySelector<HTMLButtonElement>('#'+id)!.click();
    window.dispatchEvent(new Event('pagehide'));
    return JSON.parse(localStorage.getItem(key)!).wb;
  }
  const removed=click('delsheet');
  const replacement=newSheet(a.name);
  replacement.cells['0,0']={v:999};
  removed.sheets.push(replacement);
  return {removed,click};
}
it('does not rebind formulas when a deleted name is reused',async()=>{
  const {removed,click}=await removeTab();
  expect(String(new Evaluator(removed).value(0,0,0))).toBe('#ADR!');
  expect(removed.sheets[0].cells['2,0'].f).toBe('"O\'Brien!A1"&A4');
  expect(new Evaluator(click('undo')).value(1,0,0)).toBe(7);
});
it('invalidates named references to a removed sheet',async()=>{
  const {removed}=await removeTab();
  expect(String(new Evaluator(removed).value(0,1,0))).toBe('#ADR!');
});
it('invalidates a fully removed interval instead of swapping its endpoints',()=>{
  expect(adjustFormula('SUM(A3:A5)','Data','Data','row',2,-3)).toBe('SUM(#REF!)');
});
it('preserves reverse ranges when deleting an endpoint',()=>{
  expect(adjustFormula('SUM(A5:A2)','Data','Data','row',4,-1)).toBe('SUM(A4:A2)');
});
it('does not leave an invalid range tail after a copy outside the grid',()=>{
  expect(shiftFormula('SUM(Data!A1:B2)',-1,0)).toBe('SUM(#REF!)');
});
it.each(['#ADR!','#REF!'])('handles %s in IFERROR with stale cached values',token=>{
  const sh=newSheet('Data');sh.cells['0,0']={f:'IFERROR('+token+',42)',v:777};
  expect(new Evaluator({sheets:[sh]}).value(0,0,0)).toBe(42);
});
it.each(['ods','xlsx'])('preserves broken references after saving %s',async format=>{
  const {removed}=await removeTab();
  const data=await (format==='ods'?exportOds:exportXlsx)(removed);
  if(process.env.OBP_REF_EXPORT) (await import('node:fs')).writeFileSync('../ref277.'+format,data);
  if(format==='xlsx')expect(await (await JSZip.loadAsync(data)).file('xl/worksheets/sheet1.xml')!.async('string')).toContain('<v>#REF!</v>');
  const wb=await (format==='ods'?importOds:importXlsx)(data);
  const ev=new Evaluator(wb);
  for(const r of [0,1])expect(String(ev.value(0,r,0))).toBe('#ADR!');
});
it.runIf(!!process.env.OBP_REF_CALC)('recalculates invalid names from Calc in both formats',async()=>{
  const {readFileSync}=await import('node:fs');
  for(const wb of [await importOds(readFileSync('../lo241/ref277.ods')),await importXlsx(readFileSync('../lo241/ref277.xlsx'))]){
    const ev=new Evaluator(wb);
    expect(String(ev.value(0,0,0))).toBe('#ADR!');
    expect(String(ev.value(0,1,0))).toBe('#ADR!');
  }
});
