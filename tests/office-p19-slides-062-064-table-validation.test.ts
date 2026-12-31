import {it,expect} from 'vitest';
import {type El,transferTableRange,transferBetweenSlideTables,tableNumberSeries,transposeSlideTable} from '../src/slides/model';
const table=():El=>({id:'table',type:'table',x:10,y:15,w:240,h:120,cells:[['A','B'],['C','D']],cellStyles:{'0:0':{fill:'#ff0000'}}});
const first={r1:0,c1:0,r2:0,c2:0};
it('P19-062 transfer within and across tables preflights XML text and bounded copy size',()=>{
 const source=table(),dest=table();
 for(const bad of ['A\u0000B','\uD800','x'.repeat(2000001)]){
  source.cells![0][0]=bad;const before=JSON.stringify([source,dest]);
  expect(transferTableRange(source,first,1,1,true)).toBeUndefined();
  expect(transferBetweenSlideTables(source,dest,first,1,1,true)).toBeUndefined();
  expect(JSON.stringify([source,dest])).toBe(before);
 }
 source.cells![0][0]='A😀';
 expect(transferTableRange(source,first,1,1,true)?.cells).toEqual([['','B'],['C','A😀']]);
 expect(transferBetweenSlideTables(source,dest,first,1,1)?.dest.cells?.[1][1]).toBe('A😀');
});
it('P19-063 exact decimal series accepts leading decimal marks and trailing decimal marks',()=>{
 const t=table(),range={r1:0,c1:0,r2:1,c2:1};
 expect(tableNumberSeries(t,range,'.5',',25','row')?.cells).toEqual([['0.50','0.75'],['1.00','1.25']]);
 expect(tableNumberSeries(t,range,'2.','-.5','col')?.cells).toEqual([['2.0','1.0'],['1.5','0.5']]);
 expect(tableNumberSeries(t,range,'.','1','row')).toBeUndefined();
 expect(tableNumberSeries(t,range,'1','1,2.3','row')).toBeUndefined();
});
it('P19-064 whole-table transpose rejects XML-invalid data without changing geometry or styles',()=>{
 const t=table();t.hdr=true;t.cells![1][1]='bad\u000b';
 const before=JSON.stringify(t);expect(transposeSlideTable(t)).toBeUndefined();expect(JSON.stringify(t)).toBe(before);
 t.cells![1][1]='D😀';const patch=transposeSlideTable(t)!;
 expect(patch.cells).toEqual([['A','C'],['B','D😀']]);expect(patch.hdr).toBe(false);
});
