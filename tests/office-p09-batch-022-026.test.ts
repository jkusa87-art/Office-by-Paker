import {it,expect,vi} from 'vitest';
import {newSheet,newWorkbook,setCell,getCell} from '../src/sheets/model';
import {Evaluator,shiftFormula,renameReferences,invalidateSheet,normalizeFormula} from '../src/sheets/formula';
import {validNamedRange} from '../src/sheets/namedRanges';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';
import {exportCsv,importCsv} from '../src/sheets/csv';
import {layoutColumns} from '../src/writer/pagination';
import {openSlideWizard} from '../src/slides/wizard';

it('P09-022: dotted tab references evaluate, shift, rename and round-trip',async()=>{
  const data=newSheet('Sales.Q1'),summary=newSheet('Total');
  setCell(data,0,0,{v:3});setCell(data,1,0,{v:4});
  setCell(summary,0,0,{f:'SUM(Sales.Q1!A1:A2)'});
  const wb={sheets:[data,summary],names:[{name:'Sales',ref:'Sales.Q1!A1'}]};
  expect(validNamedRange('Sales.Q1!A1',wb)).toBe(true);
  expect(new Evaluator(wb).value(1,0,0)).toBe(7);
  expect(shiftFormula('Sales.Q1!$A1',1,1)).toBe("'Sales.Q1'!$A2");
  expect(renameReferences('Sales.Q1!A1&"Sales.Q1!A1"','Sales.Q1','New')).toBe('New!A1&"Sales.Q1!A1"');
  expect(invalidateSheet('Sales.Q1!A1','Sales.Q1')).toBe('#REF!');
  expect(shiftFormula('[Book]Sales.Q1!A1',1,1)).toBe('[Book]Sales.Q1!A1');
  for(const copy of [await importXlsx(await exportXlsx(wb)),await importOds(await exportOds(wb))]){
    expect(new Evaluator(copy).value(1,0,0)).toBe(7);
  }
});
it('P09-023: Polish boolean translation does not rewrite a sheet or a longer defined name',()=>{
  expect(normalizeFormula('JEŻELI(PRAWDA;PRAWDA!A1;FAŁSZ)')).toBe('IF(TRUE,PRAWDA!A1,FALSE)');
  expect(normalizeFormula('PRAWDA.foo+FAŁSZ_1+"FAŁSZ"')).toBe('PRAWDA.foo+FAŁSZ_1+"FAŁSZ"');
  const data=newSheet('PRAWDA'),summary=newSheet('Total');
  setCell(data,0,0,{v:42});setCell(summary,0,0,{f:normalizeFormula('JEŻELI(PRAWDA;PRAWDA!A1;0)')});
  expect(new Evaluator({sheets:[data,summary]}).value(1,0,0)).toBe(42);
});
it('P09-024: CSV ignores distant formatting-only cells but retains formula results and literal zero',()=>{
  const wb=newWorkbook(),sh=wb.sheets[0];
  setCell(sh,0,0,{v:0});setCell(sh,0,1,{f:'2+3'});
  setCell(sh,99999,999,{s:{b:true}});
  const out=importCsv(exportCsv(wb));
  expect(getCell(out,0,0)?.v).toBe(0);
  expect(getCell(out,0,1)?.v).toBe(5);
  expect(Object.keys(out.cells)).toHaveLength(2);
  expect(getCell(sh,99999,999)?.s?.b).toBe(true);
});
it('P09-025: extreme multicolumn fragment geometry does not allocate unbounded page cuts',()=>{
  const doc=document.createElement('div'),style=document.createElement('style'),p=document.createElement('p');
  p.textContent='Treść';doc.append(p);document.body.append(doc,style);
  const old=vi.spyOn(p,'getClientRects').mockReturnValue([new DOMRect(0,0,10,1e15)] as unknown as DOMRectList);
  try{
    expect(layoutColumns(doc,style,100)).toEqual([]);
    expect(doc.textContent).toBe('Treść');
    old.mockReturnValue([new DOMRect(0,0,10,250)] as unknown as DOMRectList);
    expect(layoutColumns(doc,style,100)).toEqual([100,200]);
  }finally{old.mockRestore();doc.remove();style.remove();}
});
it('P09-026: slide wizard wraps keyboard focus within its modal and restores focus on Escape',()=>{
  const root=document.createElement('div'),outside=document.createElement('button');
  document.body.append(outside,root);outside.focus();
  const apply=vi.fn();
  try{
    openSlideWizard(root,[],apply);
    const first=root.querySelector<HTMLButtonElement>('[data-x=voice]')!,last=root.querySelector<HTMLButtonElement>('[data-x=ai]')!;
    last.focus();
    const tab=new KeyboardEvent('keydown',{key:'Tab',bubbles:true,cancelable:true});
    last.dispatchEvent(tab);expect(tab.defaultPrevented).toBe(true);expect(document.activeElement).toBe(first);
    first.dispatchEvent(new KeyboardEvent('keydown',{key:'Tab',shiftKey:true,bubbles:true,cancelable:true}));
    expect(document.activeElement).toBe(last);
    last.dispatchEvent(new KeyboardEvent('keydown',{key:'Escape',bubbles:true,cancelable:true}));
    expect(document.activeElement).toBe(outside);expect(apply).not.toHaveBeenCalled();
  }finally{window.dispatchEvent(new Event('paker:leave'));root.remove();outside.remove();}
});
