import {it,expect} from 'vitest';
import {alignSlideElements,tableTrackChange,moveSlideLayer,type El,type Slide} from '../src/slides/model';
const shape=(id:string,x:number):El=>({id,type:'rect',x,y:0,w:100,h:100});
it('P19-098 rejects an aliased selection before applying alignment twice to the same shape',()=>{
 const a=shape('a',100),b=shape('b',200);
 alignSlideElements([a,a,b],'r',960,540);
 expect(a.x).toBe(100);expect(b.x).toBe(200);
 alignSlideElements([a,b],'r',960,540);expect(a.x).toBe(200);expect(b.x).toBe(200);
});
it('P19-099 rejects unknown track axes or explicit false duplicate commands',()=>{
 const el:El={id:'t',type:'table',x:0,y:0,w:100,h:100,cells:[['a','b']]};
 expect(tableTrackChange(el,'bad' as any,0,{duplicate:true})).toBeUndefined();
 expect(tableTrackChange(el,'col',0,{duplicate:false} as any)).toBeUndefined();
 expect(tableTrackChange(el,'col',0,{duplicate:true})?.cells).toEqual([['a','a','b']]);
});
it('P19-100 rejects invalid stacking direction without entering the reorder loop',()=>{
 const a=shape('a',0),b=shape('b',100),slide:Slide={els:[a,b]};
 // Non-unit direction is sufficient to check preflight without a hanging test.
 expect(moveSlideLayer(slide,['a'],2 as any)).toBe(false);expect(slide.els).toEqual([a,b]);
 expect(moveSlideLayer(slide,['a'],1)).toBe(true);expect(slide.els).toEqual([b,a]);
});