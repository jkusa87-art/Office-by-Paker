// @vitest-environment jsdom
import {it,expect} from 'vitest';
import {newSheet,type Workbook} from '../src/sheets/model';
import {copyWorkbookSheets} from '../src/sheets/copyWorkbook';
import {Evaluator} from '../src/sheets/formula';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';
function setup(formula:string){
 const source:Workbook={sheets:[newSheet('Data'),newSheet('Results')]};
 source.sheets[0].cells['0,0']={v:7};source.sheets[1].cells['0,0']={f:formula};
 const target:Workbook={sheets:[newSheet('Data')],names:[{name:'amount',ref:'Data!A1'}]};
 target.sheets[0].cells['0,0']={v:100};
 return {source,target};
}
async function verify(formula:string,value:number){
 const {source,target}=setup(formula);
 const result={...target,sheets:[...target.sheets,...copyWorkbookSheets(source,target)]};
 expect(result.sheets.map(s=>s.name)).toEqual(['Data','Data (2)','Results']);
 expect(result.sheets[2].cells['0,0'].f).toContain("'Data (2)'!A1");
 expect(new Evaluator(result).value(2,0,0)).toBe(value);
 expect(target.sheets).toHaveLength(1);expect(source.sheets[1].cells['0,0'].f).toBe(formula);
 for(const [save,open] of [[exportXlsx,importXlsx],[exportOds,importOds]] as const){
  const reopened=await open(await save(result));expect(new Evaluator(reopened).value(2,0,0)).toBe(value);
 }
}
it('P15-083 copies LET with sequential local bindings and renamed source references, rejecting free names',async()=>{
 await verify('LET(amount,Data!A1,total,amount*2,total+1)',15);
 for(const formula of ['LET(amount,amount+1,amount)','LET(amount,Data!A1,missing+amount)','LET(amount,INDIRECT("Data!A1"),amount)']){
  const {source,target}=setup(formula);expect(()=>copyWorkbookSheets(source,target)).toThrow();expect(target.sheets).toHaveLength(1);
 }
});
it('P15-084 copies LAMBDA parameters and local calls without binding free names from the destination',async()=>{
 await verify('LAMBDA(amount,amount+Data!A1)(3)',10);
 await verify('LET(calc,LAMBDA(amount,amount+Data!A1),calc(5))',12);
 for(const formula of ['LAMBDA(x,x+amount)(2)','LAMBDA(x,x,1)(2)','LAMBDA(x,INDIRECT("Data!A1")+x)(2)']){
  const {source,target}=setup(formula);expect(()=>copyWorkbookSheets(source,target)).toThrow();
 }
});
