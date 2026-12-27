import {it,expect,vi} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {parseCsv,exportCsv,importCsv} from '../src/sheets/csv';
import {dataRowSet} from '../src/sheets/selectionStats';
import {buildPivot} from '../src/sheets/pivot';
import {makeTable} from '../src/slides/model';

it('P04-009 CSV retains literal first cells that resemble separator directives',()=>{
  for (const sep of [';',',','|']) {
    for (const label of ['sep=,','sep=;','sep=|','SEP=\t']) {
      const wb=newWorkbook(), sh=wb.sheets[0];
      setCell(sh,0,0,{v:label});setCell(sh,1,0,{v:'Report'});
      const out=exportCsv(wb,0,sep);
      expect(parseCsv(out)).toEqual([[label],['Report']]);
      expect(importCsv(out).cells['0,0'].v).toBe(label);
    }
  }
  const wb=newWorkbook(),sh=wb.sheets[0];
  setCell(sh,0,0,{v:'sep=,'});setCell(sh,1,0,{v:'Report'});
  expect(importCsv(exportCsv(wb,0,'\t'),'Sheet',true).cells['0,0'].v).toBe('sep=,');
});

it('P04-010 a literal empty string does not extend an adjacent data region',()=>{
  const wb=newWorkbook(), sh=wb.sheets[0];
  setCell(sh,0,0,{v:'Header'});setCell(sh,1,0,{v:''});
  setCell(sh,2,0,{v:0});setCell(sh,3,0,{v:false});
  setCell(sh,4,0,{f:'""'});setCell(sh,5,0,{note:'annotation'});
  setCell(sh,6,0,{s:{b:true}});
  expect([...dataRowSet(sh,new Evaluator(wb),0)].sort((a,b)=>a-b)).toEqual([0,2,3,4]);
});

it('P04-011 pivot sums decimal numbers and does not coerce hexadecimal identifiers',()=>{
  const data=[['Category','Value'],['A','0x10'],['A','0b11'],['A','0o7'],['A','2,5'],['A','1e1'],['A',3]];
  expect(buildPivot(data,{rowField:0,colField:null,valField:1,fn:'sum'})).toEqual([
    ['Category','Suma: Value'],['A',15.5],['Razem',15.5]
  ]);
  expect(buildPivot(data,{rowField:0,colField:null,valField:1,fn:'count'}).at(-1)).toEqual(['Razem',6]);
});

it('P04-012 default slide table headings use the current language and numbering',()=>{
  vi.stubGlobal('PakerI18n',{T:(key:string,n:string)=>key==='Kolumna {0}'?'Column '+n:key});
  try { expect(makeTable(2,3).cells).toEqual([['Column 1','Column 2','Column 3'],['','','']]); }
  finally { vi.unstubAllGlobals(); }
  expect(makeTable(1,2).cells).toEqual([['Kolumna 1','Kolumna 2']]);
});
