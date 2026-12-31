import {it,expect} from 'vitest';
import {animationElements,recordAnimationOrder,tableShares,tableRemoveDuplicateRows,type El} from '../src/slides/model';
const shape=(id:string):El=>({id,type:'rect',x:0,y:0,w:100,h:100,anim:'fade'} as El);
it('P19-091 resets explicit animation order to natural order and rejects foreign or duplicate items',()=>{
 const a=shape('a'),b=shape('b'),c=shape('c'); a.animOrder=1;b.animOrder=0;
 expect(animationElements([a,b])).toEqual([b,a]);
 recordAnimationOrder([a,b],[a,b]);expect(animationElements([a,b])).toEqual([a,b]);
 recordAnimationOrder([a,b],[b,b]);expect(animationElements([a,b])).toEqual([a,b]);
 recordAnimationOrder([a,b],[b,c]);expect(c.animOrder).toBeUndefined();expect(animationElements([a,b])).toEqual([a,b]);
});
it('P19-095 normalizes missing track proportions rather than returning sparse widths',()=>{
 const sparse=Array<number>(3);sparse[0]=1;sparse[2]=2;
 expect(tableShares(sparse,3)).toEqual([1/3,1/3,1/3]);
 expect(tableShares([1,2],2)).toEqual([1/3,2/3]);
 expect(tableShares(undefined,1.5)).toEqual([]);
});
it('P19-096 rejects malformed table content atomically before removing duplicate rows',()=>{
 const el:El={id:'t',type:'table',x:0,y:0,w:100,h:100,cells:[['a','safe'],['a',123 as unknown as string]]};
 const before=JSON.stringify(el);expect(tableRemoveDuplicateRows(el,0,0,1)).toBeUndefined();expect(JSON.stringify(el)).toBe(before);
 el.cells![1][1]='valid';expect(tableRemoveDuplicateRows(el,0,0,1)?.cells).toEqual([['a','safe']]);
});