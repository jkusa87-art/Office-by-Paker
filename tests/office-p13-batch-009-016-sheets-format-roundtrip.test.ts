import JSZip from 'jszip';
import {expect,it} from 'vitest';
import {newWorkbook,setCell,parseInput} from '../src/sheets/model';
import {formatValue} from '../src/sheets/format';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';

it('P13-009: XLSX uses native built-in fraction format IDs 12 and 13 and retains exact numbers',async()=>{
 const wb=newWorkbook(),sh=wb.sheets[0];
 setCell(sh,0,0,{v:1.5,s:{fmt:'# ?/?'}});setCell(sh,0,1,{v:1/7,s:{fmt:'# ??/??'}});
 const bytes=await exportXlsx(wb),zip=await JSZip.loadAsync(bytes);
 const styles=await zip.file('xl/styles.xml')!.async('string');
 expect(styles).toContain('numFmtId="12"');expect(styles).toContain('numFmtId="13"');
 const out=(await importXlsx(bytes)).sheets[0];
 expect(out.cells['0,0']).toMatchObject({v:1.5,s:{fmt:'# ?/?'}});
 expect(out.cells['0,1']).toMatchObject({v:1/7,s:{fmt:'# ??/??'}});
});

it('P13-010: native ODS currency code remains typed through import, value edits and export even when display label differs',async()=>{
 const wb=newWorkbook(),sh=wb.sheets[0];
 setCell(sh,0,0,{v:10,currency:'EUR',s:{fmt:'#,##0.00 "EUR"'}});
 setCell(sh,0,1,{v:15,currency:'EUR',s:{fmt:'0.0 "USD"'}});
 const zip=await JSZip.loadAsync(await exportOds(wb)),xml=await zip.file('content.xml')!.async('string');
 expect(xml).toContain('office:value-type="currency" office:currency="EUR" office:value="10"');
 expect(xml).toContain('office:value-type="currency" office:currency="EUR" office:value="15"');
 const out=await importOds(await exportOds(wb)),s=out.sheets[0];
 expect(s.cells['0,0'].currency).toBe('EUR');expect(s.cells['0,1'].currency).toBe('EUR');
 expect(formatValue(s.cells['0,1'].v!,s.cells['0,1'].s?.fmt)).toBe('15,0 USD');
 setCell(s,0,0,parseInput('20,5',s.cells['0,0']));
 expect((await importOds(await exportOds(out))).sheets[0].cells['0,0']).toMatchObject({v:20.5,currency:'EUR'});
 expect(parseInput('tekst',s.cells['0,0'])?.currency).toBeUndefined();
});

it('P13-011: ODS explicit numerical condition style maps preserve order and fallback display',async()=>{
 const wb=newWorkbook(),sh=wb.sheets[0],fmt='[>=100]0" duże";[<10]0.00;0.0';
 [150,5,50].forEach((v,r)=>setCell(sh,r,0,{v,s:{fmt}}));
 const bytes=await exportOds(wb),zip=await JSZip.loadAsync(bytes),xml=await zip.file('content.xml')!.async('string');
 expect(xml).toContain('style:condition="value()&gt;=100"');expect(xml).toContain('style:condition="value()&lt;10"');
 const out=(await importOds(bytes)).sheets[0];
 expect([0,1,2].map(r=>{const c=out.cells[r+',0'];return formatValue(c.v!,c.s?.fmt)})).toEqual(['150 duże','5,00','50,0']);
 const again=(await importOds(await exportOds(await importOds(bytes)))).sheets[0];
 expect(formatValue(150,again.cells['0,0'].s?.fmt)).toBe('150 duże');
});

it('P13-015: native XLSX date styles 15-17 retain their abbreviated day/month/year patterns instead of becoming full calendar dates',async()=>{
 const wb=newWorkbook(),sh=wb.sheets[0];
 const formats=['d-mmm-yy','d-mmm','mmm-yy'];
 formats.forEach((fmt,c)=>setCell(sh,0,c,{v:45292,s:{fmt}}));
 const bytes=await exportXlsx(wb),zip=await JSZip.loadAsync(bytes);
 const xml=await zip.file('xl/styles.xml')!.async('string');
 [15,16,17].forEach(id=>expect(xml).toContain('numFmtId="'+id+'"'));
 const out=(await importXlsx(bytes)).sheets[0];
 formats.forEach((fmt,c)=>expect(out.cells['0,'+c].s?.fmt).toBe(fmt));
 expect(formats.map(fmt=>formatValue(45292,fmt))).toEqual(['1-I-24','1-I','I-24']);
});

it('P13-016: engineering format survives XLSX native style 48 and ODS exponent interval 3',async()=>{
 const wb=newWorkbook();setCell(wb.sheets[0],0,0,{v:123456,s:{fmt:'##0.0E+0'}});
 const x=await exportXlsx(wb),zx=await JSZip.loadAsync(x);
 expect(await zx.file('xl/styles.xml')!.async('string')).toContain('numFmtId="48"');
 expect((await importXlsx(x)).sheets[0].cells['0,0'].s?.fmt).toBe('##0.0E+0');
 const o=await exportOds(wb),zo=await JSZip.loadAsync(o);
 expect(await zo.file('content.xml')!.async('string')).toContain('number:exponent-interval="3"');
 expect((await importOds(o)).sheets[0].cells['0,0'].s?.fmt).toBe('##0.0E+0');
});
