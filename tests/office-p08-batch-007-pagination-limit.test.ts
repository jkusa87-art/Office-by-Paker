import {it,expect} from 'vitest';
import {paginate} from '../src/writer/pagination';
it('P08-007 limits pathological visual pagination without modifying blocks or returning partial page cuts',()=>{
 const blocks=[{top:0,bottom:1e30}];const before=JSON.stringify(blocks);
 expect(paginate(blocks,100)).toEqual({cuts:[],gaps:[]});expect(JSON.stringify(blocks)).toBe(before);
 expect(paginate([{top:0,bottom:305}],100).cuts).toEqual([100,200,300]);
});
