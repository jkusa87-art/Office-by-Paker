import {it,expect} from 'vitest';
import {newWorkbook,parseInput,literalEditText,setCell} from '../src/sheets/model';
import {scatterXValues,chartSvg} from '../src/sheets/chart';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';
it('P18-015: typed unsafe integer digits survive editing and native XLSX/ODS roundtrip',async()=>{
 for(const t of ['9007199254740993','-9007199254740993','123456789012345678901']){
  const cell=parseInput(t)!;expect(cell.v).toBe(t);expect(parseInput(literalEditText(cell),cell)?.v).toBe(t);
 }
 expect(parseInput('9007199254740991')?.v).toBe(Number.MAX_SAFE_INTEGER);
 expect(parseInput('1e16')?.v).toBe(1e16);
 expect(parseInput('10000000000000000',{v:1e16})?.v).toBe(1e16);
 const wb=newWorkbook();setCell(wb.sheets[0],0,0,parseInput('9007199254740993'));
 for(const copy of [await importXlsx(await exportXlsx(wb)),await importOds(await exportOds(wb))])expect(copy.sheets[0].cells['0,0'].v).toBe('9007199254740993');
});
it('P18-016: overflowing decimal scatter X coordinates never become invented ordinal points',()=>{
 expect(scatterXValues(['1e309','-1e309'])).toEqual({numeric:true,values:[NaN,NaN]});
 expect(scatterXValues(['1','1e309','0x10'])).toEqual({numeric:true,values:[1,NaN,NaN]});
 expect(scatterXValues(['a','b'])).toEqual({numeric:false,values:[1,2]});
 const svg=chartSvg({type:'scatter',title:''},{cats:['1e309','-1e309'],series:[{name:'Y',vals:[1,2]}]},480,320);
 expect(svg).toContain('Brak par danych liczbowych');expect(svg).not.toContain('<circle');
});