import {it,expect} from 'vitest';
import {ommlToLinear,parseEq,eqHtml} from '../src/writer/equation';

const ns='http://schemas.openxmlformats.org/officeDocument/2006/math';
const read=(xml:string)=>ommlToLinear(new DOMParser().parseFromString('<q:oMath xmlns:q="'+ns+'">'+xml+'</q:oMath>','application/xml').documentElement);
const bounds='<q:sub><q:r><q:t>i=1</q:t></q:r></q:sub><q:sup><q:r><q:t>n</q:t></q:r></q:sup><q:e><q:r><q:t>x</q:t></q:r></q:e>';
it('preserves visible OMML n-ary bounds and operator independently of XML prefix',()=>{
 const src=read('<q:nary><q:naryPr><q:chr q:val="∏"/></q:naryPr>'+bounds+'</q:nary>');
 expect(src).toBe('∏_(i=1)^n x');
 const h=eqHtml(parseEq(src));
 expect(h).toContain('<sub>');expect(h).toContain('<sup>');
 expect(h).toContain('∏');
});
it('does not expose explicitly hidden n-ary limits',()=>{
 expect(read('<q:nary><q:naryPr><q:subHide q:val="1"/><q:supHide q:val="true"/></q:naryPr>'+bounds+'</q:nary>')).toBe('∑x');
 expect(read('<q:nary><q:naryPr><q:subHide/><q:supHide/></q:naryPr>'+bounds+'</q:nary>')).toBe('∑x');
});
it('keeps a following variable separate from the bound token',()=>{
 const src=read('<q:nary><q:sup><q:r><q:t>p</q:t></q:r></q:sup><q:e><q:r><q:t>i</q:t></q:r></q:e></q:nary>');
 expect(src).toBe('∑^p i');
 expect(eqHtml(parseEq(src))).toBe('∑<sup><i>p</i></sup><i>i</i>');
});
