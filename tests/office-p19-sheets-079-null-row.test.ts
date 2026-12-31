import {it,expect} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {dataRowSet} from '../src/sheets/selectionStats';
it('P19-079 row navigation ignores null entries in recovered sparse cells',()=>{
 const wb=newWorkbook(),sh=wb.sheets[0];
 setCell(sh,2,0,{v:'data'});
 setCell(sh,5,0,{v:''});
 (sh.cells as Record<string,unknown>)['1,0']=null;
 expect([...dataRowSet(sh,new Evaluator(wb),0)]).toEqual([2]);
});
