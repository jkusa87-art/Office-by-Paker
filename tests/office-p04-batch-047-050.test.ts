import {it,expect} from 'vitest';
import {newWorkbook,newSheet,setCell} from '../src/sheets/model';
import {Evaluator,Err} from '../src/sheets/formula';
import {validNamedRange,validRangeName} from '../src/sheets/namedRanges';
import {planFill,planDragFill} from '../src/sheets/fill';
import {buildPivot} from '../src/sheets/pivot';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';

it('P04-047 named ranges accept escaped apostrophes and reject invalid or missing references',async()=>{
  const wb=newWorkbook();wb.sheets[0].name="O'Brien";wb.sheets.push(newSheet('Inny'));
  const ref="'O''Brien'!$A$1:$A$2";
  expect(validNamedRange(ref,wb)).toBe(true);
  for(const bad of ["'O''Brien'!A0","'O''Brien'!XFE1","'O''Brien'!A1048577","Missing!A1","A1+1","'O'Brien'!A1"])expect(validNamedRange(bad,wb)).toBe(false);
  setCell(wb.sheets[0],0,0,{v:3});setCell(wb.sheets[0],1,0,{v:5});
  wb.names=[{name:'Przychody',ref}];
  setCell(wb.sheets[1],0,0,{f:'SUM(Przychody)'});
  for(const copy of [wb,await importXlsx(await exportXlsx(wb)),await importOds(await exportOds(wb))])
    expect(new Evaluator(copy).value(1,0,0)).toBe(8);
});
it('P04-048 name validation refuses reserved boolean literals in both languages',()=>{
  for(const name of ['TRUE','False','PRAWDA','fałsz','A1'])expect(validRangeName(name)).toBe(false);
  expect(validRangeName('Przychody_2026')).toBe(true);
  expect(validRangeName('Prawda_1')).toBe(true);
});
it('P04-049 copied formulas do not inherit stale cached values in fill or drag-fill',()=>{
  const wb=newWorkbook(),sh=wb.sheets[0];
  setCell(sh,0,0,{f:'UNSUPPORTED_FUNCTION(B1)',v:99,note:'source',s:{b:true}});
  expect(new Evaluator(wb).value(0,0,0)).toBe(99);
  const rect={r1:0,c1:0,r2:1,c2:0};
  for(const plan of [planFill(wb,0,rect,'down'),planDragFill(wb,0,{...rect,r2:0},1,0)]){
    expect(plan.ok).toBe(true);
    if(!plan.ok)throw Error(plan.error);
    expect(plan.writes[0].cell).toMatchObject({f:'UNSUPPORTED_FUNCTION(B2)',note:'source',s:{b:true}});
    expect(plan.writes[0].cell?.v).toBeUndefined();
  }
  expect(sh.cells['0,0'].v).toBe(99);
});
it('P04-050 pivot numeric aggregates refuse errors rather than silently dropping affected records',()=>{
  const rows=[['Group','Value'],['A',7],['A',new Err('#DZIEL/0!')]];
  for(const fn of ['sum','avg','min','max'] as const)
    expect(()=>buildPivot(rows,{rowField:0,colField:null,valField:1,fn})).toThrow('#DZIEL/0!');
  expect(buildPivot(rows,{rowField:0,colField:null,valField:1,fn:'count'}).at(-1)).toEqual(['Razem',2]);
  expect(buildPivot([['Group','Value'],['A',7],['A',3]],{rowField:0,colField:null,valField:1,fn:'sum'}).at(-1)).toEqual(['Razem',10]);
});
