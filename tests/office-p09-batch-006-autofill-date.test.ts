import {expect,it} from 'vitest';
import {newWorkbook,setCell,getCell} from '../src/sheets/model';
import {planDragFill} from '../src/sheets/fill';

it('extends a single calendar date per day with drag-fill, including date-times and copied styles',()=>{
  const wb=newWorkbook(),sh=wb.sheets[0];
  const date={v:45292.5,s:{fmt:'dd.mm.yyyy hh:mm',b:true}};
  setCell(sh,0,0,date);
  const source={r1:0,c1:0,r2:0,c2:0};
  const down=planDragFill(wb,0,source,2,0);
  expect(down.ok).toBe(true);
  if(!down.ok)throw Error(down.error);
  expect(down.writes.map(w=>w.cell)).toEqual([{v:45293.5,s:date.s},{v:45294.5,s:date.s}]);
  expect(down.writes[0].cell?.s).not.toBe(date.s);
  expect(getCell(sh,1,0)).toBeUndefined();
  const right=planDragFill(wb,0,source,0,1);
  expect(right.ok&&right.writes[0].cell?.v).toBe(45293.5);
  for(const cell of [{v:3},{v:0.5,s:{fmt:'hh:mm'}},{v:3,s:{fmt:'[h]:mm'}},{v:3,s:{fmt:'0 "days"'}},{v:0.5,s:{fmt:'hh:mm "day"'}}]){
    setCell(sh,0,0,cell);
    const result=planDragFill(wb,0,source,1,0);
    expect(result.ok&&result.writes[0].cell?.v).toBe(cell.v);
  }
  setCell(sh,0,0,{v:45292,s:{fmt:'dd.mm.yyyy'}});
  sh.dv=[{r1:1,c1:0,r2:1,c2:0,kind:'whole',max:45292}];
  expect(planDragFill(wb,0,source,1,0).ok).toBe(false);
  expect(getCell(sh,1,0)).toBeUndefined();
});
