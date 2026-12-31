import {it,expect} from 'vitest';
import {flowData,type Flow} from '../src/io/para';
it('P19-083 serializes only boolean paragraph flow settings, not malformed recovered values',()=>{
 const malformed={keepNext:'false',keepLines:Symbol('x'),widowControl:false,contextualSpacing:true} as unknown as Flow;
 expect(flowData(malformed)).toBe(' data-widow-control="0" data-contextual-spacing="1"');
 expect(flowData({keepNext:true,keepLines:false,widowControl:true,contextualSpacing:false})).toBe(' data-keep-next="1" data-keep-lines="0"');
});
