import {it,expect} from 'vitest';
import {ommlToLinear,eqHtml,parseEq} from '../src/writer/equation';
it('keeps native OMML function operators distinct from their arguments',()=>{
 const xml='<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:func><m:fName><m:r><m:t>sin</m:t></m:r></m:fName><m:e><m:r><m:t>x</m:t></m:r></m:e></m:func></m:oMath>';
 const linear=ommlToLinear(new DOMParser().parseFromString(xml,'application/xml').documentElement);
 expect(linear).toBe('sin x');expect(eqHtml(parseEq(linear))).toBe('sin<i>x</i>');
});