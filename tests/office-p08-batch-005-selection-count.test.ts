import {it,expect} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {selectionStats} from '../src/sheets/selectionStats';
it('P08-005 counts empty-string formula results as occupied, consistent with COUNTA, in dense and sparse selections',()=>{
 const wb=newWorkbook(),sh=wb.sheets[0];
 setCell(sh,0,0,{f:'IF(TRUE,"","x")'});setCell(sh,1,0,{v:3});setCell(sh,2,0,{v:false});
 const e=new Evaluator(wb);
 expect(selectionStats(sh,e,0,{r1:0,c1:0,r2:3,c2:0})).toEqual({n:1,sum:3,mean:3,count:3});
 expect(selectionStats(sh,e,0,{r1:0,c1:0,r2:2000,c2:0})).toEqual({n:1,sum:3,mean:3,count:3});
});
