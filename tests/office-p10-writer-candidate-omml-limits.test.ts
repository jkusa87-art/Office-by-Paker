import {it,expect} from 'vitest';
import {ommlToLinear,parseEq,eqHtml} from '../src/writer/equation';
it('retains the lower and upper limit operands associated with their base',()=>{
 const math=(tag:string)=>new DOMParser().parseFromString('<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:'+tag+'><m:e><m:r><m:t>lim</m:t></m:r></m:e><m:lim><m:r><m:t>x→0</m:t></m:r></m:lim></m:'+tag+'></m:oMath>','application/xml').documentElement;
 const low=ommlToLinear(math('limLow')),up=ommlToLinear(math('limUpp'));
 expect(low).toBe('lim_(x→0)');expect(up).toBe('lim^(x→0)');
 expect(eqHtml(parseEq(low))).toContain('lim<sub>');expect(eqHtml(parseEq(up))).toContain('lim<sup>');
});