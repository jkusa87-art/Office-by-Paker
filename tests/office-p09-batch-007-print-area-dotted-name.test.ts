import {expect,it} from 'vitest';
import {readAreas,writeAreas} from '../src/sheets/printAreas';

it('retains explicit print areas referring to sheet names that contain an unquoted dot',()=>{
 const one={r1:0,c1:0,r2:3,c2:1};
 const two={r1:5,c1:2,r2:5,c2:2};
 expect(readAreas('Sales.Q1!$A$1:$B$4,Sales.Q1!$C$6','Sales.Q1')).toEqual([one,two]);
 expect(readAreas("$Sales.Q1.$A$1:.$B$4 $Sales.Q1.$C$6",'Sales.Q1')).toEqual([one,two]);
 expect(readAreas("'Sales.Q1'!$A$1:$B$4",'Sales.Q1')).toEqual([one]);
 expect(readAreas('Other.Q1!$A$1:$B$4','Sales.Q1')).toEqual([]);
 expect(readAreas('Sales.Q1!$A$1:Other.Q1!$B$4','Sales.Q1')).toEqual([]);
 expect(readAreas('!$A$1','Sales.Q1')).toEqual([]);
 for(const ods of [true,false]){
  expect(readAreas(writeAreas("O'Brien.Q1",[one,two],ods),"O'Brien.Q1")).toEqual([one,two]);
 }
});
