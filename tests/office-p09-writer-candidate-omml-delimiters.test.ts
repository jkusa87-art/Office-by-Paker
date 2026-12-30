import {it,expect} from 'vitest';
import {ommlToLinear,parseEq,eqPlain} from '../src/writer/equation';
const ns='http://schemas.openxmlformats.org/officeDocument/2006/math';
const read=(xml:string)=>ommlToLinear(new DOMParser().parseFromString('<q:oMath xmlns:q="'+ns+'">'+xml+'</q:oMath>','application/xml').documentElement);
const args='<q:e><q:r><q:t>x</q:t></q:r></q:e><q:e><q:r><q:t>y</q:t></q:r></q:e>';
it('preserves explicit OMML delimiter characters, separators and empty delimiters',()=>{
  expect(read('<q:d><q:dPr><q:begChr q:val="["/><q:endChr q:val="]"/><q:sepChr q:val=";"/></q:dPr>'+args+'</q:d>')).toBe('[x;y]');
  expect(read('<q:d><q:dPr><q:begChr q:val=""/><q:endChr q:val=""/><q:sepChr q:val=""/></q:dPr>'+args+'</q:d>')).toBe('xy');
  expect(read('<q:d>'+args+'</q:d>')).toBe('(x|y)');
  expect(read('<q:d><q:dPr><q:sepChr/></q:dPr>'+args+'</q:d>')).toBe('(xy)');
  expect(eqPlain('[x;y]')).toBe('[x;y]');
  expect(parseEq('[x;y]').k).toBe('seq');
});
