import { it, expect } from 'vitest';
import JSZip from 'jszip';
import { newWorkbook } from '../src/sheets/model';
import { exportXlsx, importXlsx } from '../src/sheets/xlsx';

async function edited(source: Uint8Array, path: string, change: (xml:string)=>string) {
  const zip = await JSZip.loadAsync(source);
  const xml = await zip.file(path)!.async('string');
  const next = change(xml);
  expect(next).not.toBe(xml);
  zip.file(path,next);
  return zip.generateAsync({type:'uint8array'});
}
const workbookPath = 'xl/workbook.xml', sheetPath = 'xl/worksheets/sheet1.xml';
it('P03-046: XLSX date system follows the actual workbook properties, not extensions', async () => {
  const wb = newWorkbook(); wb.sheets[0].cells['0,0'] = {v:42,s:{fmt:'dd.mm.yyyy'}};
  const source = await exportXlsx(wb);
  const nested = await edited(source,workbookPath,s=>s.replace('</workbook>','<extLst><ext uri="test"><workbookPr date1904="1"/></ext></extLst></workbook>'));
  expect((await importXlsx(nested)).sheets[0].cells['0,0'].v).toBe(42);
  const real = await edited(source,workbookPath,s=>s.replace('<bookViews>','<workbookPr date1904="1"/><bookViews>'));
  expect((await importXlsx(real)).sheets[0].cells['0,0'].v).toBe(1504);
  await expect(importXlsx(await edited(real,workbookPath,s=>s.replace('<bookViews>','<workbookPr date1904="0"/><bookViews>')))).rejects.toThrow(/powielone właściwości/);
});
it('P03-047: XLSX names use only the real definedNames list', async () => {
  const wb = newWorkbook(); wb.names = [{name:'Actual',ref:'$A$1'}];
  const source = await exportXlsx(wb);
  const nested = await edited(source,workbookPath,s=>s.replace('</workbook>','<extLst><ext uri="test"><definedName name="Ghost">$A$2</definedName></ext></extLst></workbook>'));
  expect((await importXlsx(nested)).names).toEqual([{name:'Actual',ref:'$A$1'}]);
  await expect(importXlsx(await edited(source,workbookPath,s=>s.replace('</definedNames>','</definedNames><definedNames/>')))).rejects.toThrow(/powielona lista nazw/);
});
it('P03-048: XLSX shared string ordering excludes extension entries and checks the root', async () => {
  const wb = newWorkbook(); wb.sheets[0].cells['0,0'] = {v:'actual'};
  const source = await exportXlsx(wb), path='xl/sharedStrings.xml';
  const nested = await edited(source,path,s=>s.replace('<si>','<extLst><ext uri="test"><si><t>ghost</t></si></ext></extLst><si>'));
  expect((await importXlsx(nested)).sheets[0].cells['0,0'].v).toBe('actual');
  await expect(importXlsx(await edited(source,path,s=>s.replace(/<sst(?=[ >])/,'<foreign').replace('</sst>','</foreign>')))).rejects.toThrow(/tabela tekstów/);
});
it('P03-049: XLSX refuses broken shared string indexes instead of losing text', async () => {
  const wb = newWorkbook(); wb.sheets[0].cells['0,0'] = {v:'actual'};
  const source = await exportXlsx(wb);
  for (const index of ['0junk','-1','1','0.5','']) {
    await expect(importXlsx(await edited(source,sheetPath,s=>s.replace('<v>0</v>','<v>'+index+'</v>')))).rejects.toThrow(/indeks tekstu/);
  }
  expect((await importXlsx(source)).sheets[0].cells['0,0'].v).toBe('actual');
  const absent = await edited(source,sheetPath,s=>s.replace('<v>0</v>',''));
  expect((await importXlsx(absent)).sheets[0].cells['0,0']?.v).toBeUndefined();
});
it('P03-050: XLSX duplicate cell addresses cannot silently overwrite existing values', async () => {
  const wb = newWorkbook(); wb.sheets[0].cells['0,0'] = {v:42};
  const source = await exportXlsx(wb);
  await expect(importXlsx(await edited(source,sheetPath,s=>s.replace('</row>','<c r="A1"><v>99</v></c></row>')))).rejects.toThrow(/powielona komórka/);
  expect((await importXlsx(source)).sheets[0].cells['0,0'].v).toBe(42);
});
it('P03-051: XLSX sheet protection is determined only by the actual protection element', async () => {
  const wb = newWorkbook(); wb.sheets[0].protect = true;
  const source = await exportXlsx(wb);
  const nested = await edited(source,sheetPath,s=>s.replace('<sheetProtection','<extLst><ext uri="test"><sheetProtection sheet="0"/></ext></extLst><sheetProtection'));
  expect((await importXlsx(nested)).sheets[0].protect).toBe(true);
  await expect(importXlsx(await edited(source,sheetPath,s=>s.replace('<sheetProtection','<sheetProtection sheet="0"/><sheetProtection')))).rejects.toThrow(/powielona ochrona/);
});
