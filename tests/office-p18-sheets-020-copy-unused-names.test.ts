// @vitest-environment jsdom
import {it,expect} from 'vitest';
import {newSheet,type Workbook} from '../src/sheets/model';
import {copyWorkbookSheets} from '../src/sheets/copyWorkbook';
import {Evaluator} from '../src/sheets/formula';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';

it('P18-020: a selected independent tab can be copied despite a simple named range on an unselected tab',async()=>{
 const source:Workbook={sheets:[newSheet('Data'),newSheet('Report')],names:[{name:'Amount',ref:'Data!$A$1'}]};
 source.sheets[0].cells['0,0']={v:90};
 source.sheets[1].cells['0,0']={f:'2+3'};
 const target:Workbook={sheets:[newSheet('Report')],names:[{name:'Amount',ref:'Report!$A$1'}]};
 target.sheets[0].cells['0,0']={v:400};
 const initial=JSON.stringify([source,target]);
 const copies=copyWorkbookSheets(source,target,[1]);
 expect(copies.map(s=>s.name)).toEqual(['Report (2)']);
 const result={...target,sheets:[...target.sheets,...copies]};
 expect(new Evaluator(result).value(1,0,0)).toBe(5);
 expect(JSON.stringify([source,target])).toBe(initial);
 for(const copy of [await importXlsx(await exportXlsx(result)),await importOds(await exportOds(result))]){
  expect(copy.names?.map(n=>n.name)).toEqual(['Amount']);
  expect(new Evaluator(copy).value(1,0,0)).toBe(5);
 }
 // Whole-book and dependent selection remain fail-closed.
 expect(()=>copyWorkbookSheets(source,target)).toThrow();
 expect(()=>copyWorkbookSheets(source,target,[0])).toThrow();
 source.sheets[1].cells['0,0']={f:'Amount+1'};
 expect(()=>copyWorkbookSheets(source,target,[1])).toThrow();
 source.sheets[1].cells['0,0']={f:'2+3'};
 for(const value of ['A1','Data!A1+1','Missing!A1','Report!A1']){
  source.names![0].ref=value;
  expect(()=>copyWorkbookSheets(source,target,[1])).toThrow();
 }
});
