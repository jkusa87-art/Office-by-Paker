import {it,expect} from 'vitest';
import {readAreas,writeAreas} from '../src/sheets/printAreas';
it('P19-082 validates print range geometry before serialization in either format',()=>{
 const valid={r1:0,c1:0,r2:1048575,c2:16383};
 for(const ods of [true,false]){
  expect(readAreas(writeAreas("Rok O'Brien",[valid],ods),"Rok O'Brien")).toEqual([valid]);
  for(const bad of [{...valid,r1:-1},{...valid,c2:16384},{...valid,r2:1048576},{...valid,c1:0.5},{...valid,r1:3,r2:2}]){
   expect(()=>writeAreas('Arkusz',[valid,bad],ods)).toThrow(/zakres wydruku/);
  }
  expect(()=>writeAreas('Arkusz',Array(1025).fill(valid),ods)).toThrow(/zakres wydruku/);
 }
});
