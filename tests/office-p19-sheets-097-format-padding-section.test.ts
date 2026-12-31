import {it,expect} from 'vitest';
import {fmtSections} from '../src/sheets/formatTokens';
it('P19-097 keeps semicolons used as a fill or spacing character inside number-format sections',()=>{
 expect(fmtSections('0_;0;[Red]-0')).toEqual(['0_;0','[Red]-0']);
 expect(fmtSections('0*;0;0')).toEqual(['0*;0','0']);
 expect(fmtSections('0";";0')).toEqual(['0";"','0']);
});