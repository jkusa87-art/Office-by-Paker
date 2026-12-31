import {it,expect} from 'vitest';
import {parseLine,paraCss} from '../src/io/para';
it('P19-093 rejects non-text line spacing from recovered documents without throwing',()=>{
 for(const v of [null,undefined,14,{},Symbol('bad')])expect(parseLine(v)).toBeNull();
 expect(parseLine('min14pt')).toEqual({mode:'atLeast',n:14});
});
it('P19-094 does not coerce damaged paragraph spacing or indent to CSS numbers',()=>{
 for(const v of [null,{},' ','0x10',true,Symbol('bad')])expect(paraCss('spaceBefore',v as any)).toBe('');
 expect(paraCss('spaceBefore','1.2e1')).toBe('margin-top:12pt');expect(paraCss('indentFirst',-0.5)).toBe('text-indent:-0.5cm');
});