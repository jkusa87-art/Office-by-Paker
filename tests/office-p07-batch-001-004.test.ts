import {it,expect} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator,normalizeFormula} from '../src/sheets/formula';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';
import JSZip from 'jszip';

async function verify(cases:[string,number|string][],checkXlsx?: (xml:string)=>void){
 const wb=newWorkbook(),sh=wb.sheets[0];
 cases.forEach(([f],r)=>setCell(sh,r,0,{f}));
 const check=(copy:typeof wb)=>{
  const e=new Evaluator(copy);
  cases.forEach(([f,want],r)=>{
   expect(copy.sheets[0].cells[r+',0']?.f).toBe(f);
   const v=e.value(0,r,0);
   expect(typeof v==='number'?v:String(v),f).toBe(want);
  });
 };
 check(wb);
 const x=await exportXlsx(wb);
 if(checkXlsx){const z=await JSZip.loadAsync(x);checkXlsx(await z.file('xl/worksheets/sheet1.xml')!.async('string'));}
 check(await importXlsx(x));
 check(await importOds(await exportOds(wb)));
}
it('P07-001 ADDRESS returns A1/R1C1 text, mixed references, sheet quoting and errors',async()=>{
 expect(normalizeFormula('ADRES(2;3)')).toBe('ADDRESS(2,3)');
 await verify([['ADDRESS(2,3)','$C$2'],['ADDRESS(2,3,2)','C$2'],['ADDRESS(2,3,3)','$C2'],
 ['ADDRESS(2,3,4)','C2'],['ADDRESS(2,3,4,FALSE)','R[2]C[3]'],
 ['ADDRESS(0,3,4,FALSE)','R[0]C[3]'],['ADDRESS(2,3,1,TRUE,"O\'Brien")',"'O''Brien'!$C$2"],
 ['ADDRESS(1,16384)','$XFD$1'],['ADDRESS(1,16385)','#ARG!'],['ADDRESS(0,1)','#ARG!'],
 ['ADDRESS(1/0,1)','#DZIEL/0!']]);
});
it('P07-002 ROMAN produces the five documented styles and validates input',async()=>{
 await verify([['ROMAN(499,0)','CDXCIX'],['ROMAN(499,1)','LDVLIV'],['ROMAN(499,2)','XDIX'],
 ['ROMAN(499,3)','VDIV'],['ROMAN(499,4)','ID'],['ROMAN(499,FALSE)','ID'],['ROMAN(499,TRUE)','CDXCIX'],
 ['ROMAN(3999)','MMMCMXCIX'],['ROMAN(0)',''],['ROMAN(-1)','#ARG!'],['ROMAN(4000)','#ARG!']]);
});
it('P07-003 ARABIC accepts text, case, signs, whitespace and preserves Excel modern prefix',async()=>{
 await verify([['ARABIC("LVII")',57],['ARABIC("mcmxii")',1912],['ARABIC(" -MMXI ")',-2011],
 ['ARABIC("ID")',499],['ARABIC("")',0],['ARABIC("ABC")','#ARG!'],['ARABIC(12)','#ARG!']],
 xml=>expect(xml).toContain('_xlfn.ARABIC('));
});
it('P07-004 FIXED rounds values and returns localized text with optional grouping',async()=>{
 await verify([['FIXED(1234.565,2,TRUE)','1234,57'],['FIXED(1234.565,2,FALSE)','1\u00a0234,57'],
 ['FIXED(1234,-2,TRUE)','1200'],['FIXED(-1.25,1,TRUE)','-1,3'],['FIXED(1,101)','#ARG!'],
 ['FIXED(1/0)','#DZIEL/0!']]);
});
