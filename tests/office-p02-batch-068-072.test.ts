import {it,expect} from 'vitest';
import JSZip from 'jszip';
import {newWorkbook,newSheet,parseInput,setCell} from '../src/sheets/model';
import {exportOds,importOds} from '../src/sheets/ods';

async function editPart(wb:ReturnType<typeof newWorkbook>,part:string,change:(xml:string)=>string) {
 const z=await JSZip.loadAsync(await exportOds(wb));
 const xml=await z.file(part)!.async('string');
 const edited=change(xml); expect(edited).not.toBe(xml);
 z.file(part,edited);
 return z.generateAsync({type:'uint8array'});
}

it('P02-068 rejects a non-spreadsheet body and ignores nested tables',async()=>{
 const wb=newWorkbook();setCell(wb.sheets[0],0,0,{v:'data'});
 const bad=await editPart(wb,'content.xml',s=>s.replace(/office:spreadsheet/g,'office:text'));
 await expect(importOds(bad)).rejects.toThrow('office:spreadsheet');
 const nested=await editPart(wb,'content.xml',s=>s.replace('</text:p>','</text:p><table:table table:name="nested"><table:table-row><table:table-cell/></table:table-row></table:table>'));
 expect((await importOds(nested)).sheets.map(s=>s.name)).toEqual(['Arkusz1']);
});
it('P02-069 named range with quoted punctuation round-trips and foreign end does not silently retarget',async()=>{
 const wb=newWorkbook();wb.sheets[0].name="Q:1 O'Brien";wb.sheets.push(newSheet('Other'));
 wb.names=[{name:'Sales',ref:"'Q:1 O''Brien'!A1:B2"}];
 expect((await importOds(await exportOds(wb))).names).toEqual(wb.names);
 const broken=await editPart(wb,'content.xml',s=>s.replace(/(table:cell-range-address="[^"]*):\);
 expect((await importOds(broken)).names).toEqual([{name:'Sales',ref:'#REF!'}]);
});
it('P02-070 invalid freeze positions are ignored independently of valid axes',async()=>{
 const wb=newWorkbook();wb.sheets[0].freeze={rows:2,cols:3};
 expect((await importOds(await exportOds(wb))).sheets[0].freeze).toEqual({rows:2,cols:3});
 for(const bad of ['-2','3oops','999999999999999999999']){
  const data=await editPart(wb,'settings.xml',s=>s.replace(/(config:name="HorizontalSplitPosition"[^>]*>)3</,(_m,prefix)=>prefix+bad+'<'));
  expect((await importOds(data)).sheets[0].freeze).toEqual({rows:2,cols:0});
 }
});
it('P02-071 hidden worksheets remain hidden without discarding cell data',async()=>{
 const wb=newWorkbook();const hidden=newSheet('Hidden');hidden.visibility='hidden';setCell(hidden,0,0,{v:23});wb.sheets.push(hidden);
 const data=await exportOds(wb);
 const z=await JSZip.loadAsync(data);expect(await z.file('content.xml')!.async('string')).toContain('table:display="false"');
 const out=await importOds(data);
 expect(out.sheets[0].visibility).toBeUndefined();expect(out.sheets[1].visibility).toBe('hidden');expect(out.sheets[1].cells['0,0'].v).toBe(23);
});
it('P02-072 plain-text cell format retains leading zero input after ODS round-trip',async()=>{
 const wb=newWorkbook();setCell(wb.sheets[0],0,0,{v:'00123',s:{fmt:'@'}});
 const data=await exportOds(wb);
 const z=await JSZip.loadAsync(data);expect(await z.file('content.xml')!.async('string')).toContain('<number:text-content/>');
 const cell=(await importOds(data)).sheets[0].cells['0,0'];
 expect(cell.v).toBe('00123');expect(cell.s?.fmt).toBe('@');
 expect(parseInput('00456',cell)?.v).toBe('00456');
});
Q:1 O''Brien'\.\$B\$2"/, (_m,prefix)=>prefix+":);
 expect((await importOds(broken)).names).toEqual([{name:'Sales',ref:'#REF!'}]);
});
it('P02-070 invalid freeze positions are ignored independently of valid axes',async()=>{
 const wb=newWorkbook();wb.sheets[0].freeze={rows:2,cols:3};
 expect((await importOds(await exportOds(wb))).sheets[0].freeze).toEqual({rows:2,cols:3});
 for(const bad of ['-2','3oops','999999999999999999999']){
  const data=await editPart(wb,'settings.xml',s=>s.replace(/(config:name="HorizontalSplitPosition"[^>]*>)3</,(_m,prefix)=>prefix+bad+'<'));
  expect((await importOds(data)).sheets[0].freeze).toEqual({rows:2,cols:0});
 }
});
it('P02-071 hidden worksheets remain hidden without discarding cell data',async()=>{
 const wb=newWorkbook();const hidden=newSheet('Hidden');hidden.visibility='hidden';setCell(hidden,0,0,{v:23});wb.sheets.push(hidden);
 const data=await exportOds(wb);
 const z=await JSZip.loadAsync(data);expect(await z.file('content.xml')!.async('string')).toContain('table:display="false"');
 const out=await importOds(data);
 expect(out.sheets[0].visibility).toBeUndefined();expect(out.sheets[1].visibility).toBe('hidden');expect(out.sheets[1].cells['0,0'].v).toBe(23);
});
it('P02-072 plain-text cell format retains leading zero input after ODS round-trip',async()=>{
 const wb=newWorkbook();setCell(wb.sheets[0],0,0,{v:'00123',s:{fmt:'@'}});
 const data=await exportOds(wb);
 const z=await JSZip.loadAsync(data);expect(await z.file('content.xml')!.async('string')).toContain('<number:text-content/>');
 const cell=(await importOds(data)).sheets[0].cells['0,0'];
 expect(cell.v).toBe('00123');expect(cell.s?.fmt).toBe('@');
 expect(parseInput('00456',cell)?.v).toBe('00456');
});
Other'.$B$2"+'"'));
 expect((await importOds(broken)).names).toEqual([{name:'Sales',ref:'#REF!'}]);
});
it('P02-070 invalid freeze positions are ignored independently of valid axes',async()=>{
 const wb=newWorkbook();wb.sheets[0].freeze={rows:2,cols:3};
 expect((await importOds(await exportOds(wb))).sheets[0].freeze).toEqual({rows:2,cols:3});
 for(const bad of ['-2','3oops','999999999999999999999']){
  const data=await editPart(wb,'settings.xml',s=>s.replace(/(config:name="HorizontalSplitPosition"[^>]*>)3</,(_m,prefix)=>prefix+bad+'<'));
  expect((await importOds(data)).sheets[0].freeze).toEqual({rows:2,cols:0});
 }
});
it('P02-071 hidden worksheets remain hidden without discarding cell data',async()=>{
 const wb=newWorkbook();const hidden=newSheet('Hidden');hidden.visibility='hidden';setCell(hidden,0,0,{v:23});wb.sheets.push(hidden);
 const data=await exportOds(wb);
 const z=await JSZip.loadAsync(data);expect(await z.file('content.xml')!.async('string')).toContain('table:display="false"');
 const out=await importOds(data);
 expect(out.sheets[0].visibility).toBeUndefined();expect(out.sheets[1].visibility).toBe('hidden');expect(out.sheets[1].cells['0,0'].v).toBe(23);
});
it('P02-072 plain-text cell format retains leading zero input after ODS round-trip',async()=>{
 const wb=newWorkbook();setCell(wb.sheets[0],0,0,{v:'00123',s:{fmt:'@'}});
 const data=await exportOds(wb);
 const z=await JSZip.loadAsync(data);expect(await z.file('content.xml')!.async('string')).toContain('<number:text-content/>');
 const cell=(await importOds(data)).sheets[0].cells['0,0'];
 expect(cell.v).toBe('00123');expect(cell.s?.fmt).toBe('@');
 expect(parseInput('00456',cell)?.v).toBe('00456');
});
