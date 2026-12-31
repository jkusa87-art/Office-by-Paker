import {it,expect} from 'vitest';
import {tableTextToColumns,type El} from '../src/slides/model';
it('P19-088 split text protects existing adjacent values by default and supports explicit replacement',()=>{
 const t:El={id:'table',type:'table',x:0,y:0,w:240,h:120,cells:[['a;b',''],['c;d','keep']],cellStyles:{'1:1':{b:true}}};
 const range={r1:0,c1:0,r2:1,c2:0},before=structuredClone(t);
 expect(tableTextToColumns(t,range,';')).toBeUndefined();expect(t).toEqual(before);
 expect(tableTextToColumns(t,{...range,r2:0},';')?.cells).toEqual([['a','b'],['c;d','keep']]);
 const patch=tableTextToColumns(t,range,';',true)!;
 expect(patch.cells).toEqual([['a','b'],['c','d']]);expect(t).toEqual(before);
 expect({...t,...patch}.cellStyles).toEqual(before.cellStyles);
});
