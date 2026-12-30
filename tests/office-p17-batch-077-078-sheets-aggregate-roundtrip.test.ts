import {it,expect} from 'vitest';
import JSZip from 'jszip';
import {newWorkbook,setCell,rowHiddenMap} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';

it('P17-077/078 persists a single-value XLSX filter, ODS filter visibility and aggregate formula results',async()=>{
  const wb=newWorkbook(),sh=wb.sheets[0];
  setCell(sh,0,0,{v:'Kategoria'});setCell(sh,0,1,{v:'Kwota'});
  setCell(sh,1,0,{v:'Tak'});setCell(sh,1,1,{v:10});
  setCell(sh,2,0,{v:'Tak'});setCell(sh,2,1,{v:20});
  setCell(sh,3,0,{v:'Nie'});setCell(sh,3,1,{v:30});
  sh.hidden={2:true};sh.filterHidden={3:true};sh.filter={r1:0,r2:3,c:0,value:'Tak'};
  setCell(sh,5,1,{f:'SUBTOTAL(9,B2:B4)'});setCell(sh,6,1,{f:'SUBTOTAL(109,B2:B4)'});
  setCell(sh,7,1,{f:'AGGREGATE(9,3,B2:B4)'});
  const x=await exportXlsx(wb);
  const xxml=await (await JSZip.loadAsync(x)).file('xl/worksheets/sheet1.xml')!.async('string');
  expect(xxml).toContain('<autoFilter ref="A1:A4">');
  expect(xxml).toContain('<filter val="Tak"/>');
  expect(xxml).toContain('_xlfn.AGGREGATE(');
  const o=await exportOds(wb);
  const oxml=await(await JSZip.loadAsync(o)).file('content.xml')!.async('string');
  expect(oxml).toContain('table:visibility="filter"');
  expect(oxml).toContain('table:visibility="collapse"');
  expect(oxml).toContain('COM.MICROSOFT.AGGREGATE(');
  for(const copy of [await importXlsx(x),await importOds(o)]){
    expect(copy.sheets[0].hidden).toEqual({2:true});
    expect(copy.sheets[0].filterHidden).toEqual({3:true});
    expect(rowHiddenMap(copy.sheets[0])).toEqual({2:true,3:true});
    const ev=new Evaluator(copy);
    expect([5,6,7].map(r=>ev.value(0,r,1))).toEqual([30,10,10]);
  }
  sh.hidden[3]=true;
  const overlap=(await importOds(await exportOds(wb))).sheets[0];
  expect(overlap.hidden).toEqual({2:true,3:true});
  expect(overlap.filterHidden).toEqual({3:true});
});
