import {it,expect} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {formatValue,dateToSerial} from '../src/sheets/format';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';
import JSZip from 'jszip';
async function check(cases:[number,string,string][]){
 const wb=newWorkbook();cases.forEach(([v,fmt],i)=>setCell(wb.sheets[0],i,0,{v,s:{fmt}}));
 const ods=await exportOds(wb);
 for(const copy of [wb,await importXlsx(await exportXlsx(wb)),await importOds(ods)]){
  cases.forEach(([v,fmt,expected],i)=>{
    const cell=copy.sheets[0].cells[i+',0'];
    expect(cell.v,fmt).toBeCloseTo(v,9);
    expect(formatValue(cell.v!,cell.s?.fmt),fmt).toBe(expected);
  });
 }
 return (await (await JSZip.loadAsync(ods)).file('content.xml')!.async('string'));
}
it('P07-075: literal bracket text and escaped date/time letters survive both spreadsheet formats',async()=>{
 const v=dateToSerial(new Date('2028-02-29T12:34:56Z'));
 const xml=await check([[v,'"[raport]" dd.mm.yyyy','[raport] 29.02.2028'],
 [v,'dd\\d mm yyyy','29d 02 2028'],[0.5,'hh:mm\\d','12:00d']]);
 expect(xml).toContain('office:time-value="PT12H0M0S"');
 expect(xml).toContain('<number:text>[raport]</number:text>');
});
it('P07-076: ODS month/minute classification follows adjacent format tokens, not punctuation',async()=>{
 const v=dateToSerial(new Date('2028-02-29T12:34:56Z'));
 await check([[v,'yyyy-mm-dd hh" godz "mm','2028-02-29 12 godz 34'],
 [v,'dd:mm:yyyy','29:02:2028'],
 [v,'dd.mm.yyyy mm" min "ss','29.02.2028 34 min 56']]);
});
it('P07-077: optional integer digit hides zero while required zeros and decimals remain visible',async()=>{
 await check([[0,'#',''],[0.5,'#.##',',5'],[0,'#.00',',00'],[0,'0','0'],
 [0,'#,###',''],[1200,'#,###','1\u00a0200'],[0.5,'0.##','0,5']]);
});
