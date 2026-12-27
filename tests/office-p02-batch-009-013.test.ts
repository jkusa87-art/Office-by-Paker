import {expect,it} from 'vitest';
import {parseInput} from '../src/sheets/model';
import {importCsv} from '../src/sheets/csv';
import {validateInput} from '../src/sheets/rules';
import {parseSeparated} from '../src/io/delimited';
import {widthAttr} from '../src/io/util';

it('009 percentage entry accepts fractional and scientific decimal notation',()=>{
 expect(parseInput('.5%')?.v).toBe(.005);
 expect(parseInput('1e3%')?.v).toBe(10);
 expect(parseInput('-2,5e-2%')?.v).toBe(-.00025);
 expect(parseInput('2e999%')?.v).toBe('2e999%');
});
it('010 imported grouped integers are numbers without losing long identifiers',()=>{
 const s=importCsv('sep=;\n1 234;1\u202f234\u202f567;1 234 567 890 123 456');
 expect(s.cells['0,0'].v).toBe(1234);
 expect(s.cells['0,1'].v).toBe(1234567);
 expect(s.cells['0,2'].v).toBe('1 234 567 890 123 456');
});
it('011 numeric validation rejects hexadecimal and incomplete formula text',()=>{
 const rule={r1:0,c1:0,r2:0,c2:0,kind:'decimal' as const};
 for(const value of ['0x10','0b10','0o10','='])expect(validateInput(rule,value)).not.toBeNull();
 for(const value of ['1,25','.5','1e3','=1+2'])expect(validateInput(rule,value)).toBeNull();
});
it('012 unclosed quoted CSV fields fail explicitly instead of combining records',()=>{
 expect(()=>parseSeparated('"first\nsecond',',')).toThrow();
 expect(parseSeparated('"first\nsecond",x',',')).toEqual([['first\nsecond','x']]);
 expect(parseSeparated('"a""b",c',',')).toEqual([['a"b','c']]);
});
it('013 invalid table width metadata does not emit unusable layout attributes',()=>{
 expect(widthAttr([Infinity],0,1)).toBe('');
 expect(widthAttr([10,20],-1,1)).toBe('');
 expect(widthAttr([10,20],0,0)).toBe('');
 expect(widthAttr([10.4,20.6],0,2)).toBe(' colwidth="10,21"');
});
