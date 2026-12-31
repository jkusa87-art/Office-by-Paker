import {it,expect} from 'vitest';
import {newWorkbook,rowHidden,rowHiddenMap,setCell} from '../src/sheets/model';
import {rows,columns} from '../src/sheets/axisGeometry';
import {Evaluator} from '../src/sheets/formula';
it('P19-084 recovered invalid filter flags do not override manual hiding or hide visible cells',()=>{
 const wb=newWorkbook(),sh=wb.sheets[0];
 sh.hidden={1:true};
 sh.filterHidden={1:false,2:'false',3:true} as unknown as typeof sh.filterHidden;
 sh.hiddenCols={2:'false'} as unknown as typeof sh.hiddenCols;
 expect(rowHiddenMap(sh)).toEqual({1:true,3:true});
 expect(rowHidden(sh,1)).toBe(true);
 expect(rowHidden(sh,2)).toBe(false);
 expect(rows(sh).size(1)).toBe(0);
 expect(rows(sh).size(2)).toBe(24);
 expect(columns(sh).size(2)).toBe(96);
 setCell(sh,0,0,{v:1});setCell(sh,1,0,{v:2});setCell(sh,2,0,{v:4});setCell(sh,3,0,{v:8});
 setCell(sh,0,1,{f:'SUBTOTAL(109,A1:A4)'});setCell(sh,1,1,{f:'SUBTOTAL(9,A1:A4)'});
 const e=new Evaluator(wb);expect(e.value(0,0,1)).toBe(5);expect(e.value(0,1,1)).toBe(7);
});
