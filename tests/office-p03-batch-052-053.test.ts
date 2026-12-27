import { it, expect } from 'vitest';
import JSZip from 'jszip';
import { newWorkbook } from '../src/sheets/model';
import { exportXlsx, importXlsx } from '../src/sheets/xlsx';

async function fixture(change:(xml:string)=>string) {
  const wb = newWorkbook(); wb.sheets[0].cells['0,0'] = {v:42};
  const zip = await JSZip.loadAsync(await exportXlsx(wb));
  const path = 'xl/_rels/workbook.xml.rels';
  const xml = await zip.file(path)!.async('string');
  const next=change(xml); expect(next).not.toBe(xml); zip.file(path,next);
  return zip.generateAsync({type:'uint8array'});
}
it('P03-052: XLSX workbook relationships must be direct, unique and from the OPC namespace', async () => {
  const nested = await fixture(s=>s.replace('</Relationships>','<ext><Relationship Id="rId1" Target="missing.xml"/></ext></Relationships>'));
  expect((await importXlsx(nested)).sheets[0].cells['0,0'].v).toBe(42);
  await expect(importXlsx(await fixture(s=>s.replace('</Relationships>','<Relationship Id="rId1" Target="missing.xml"/></Relationships>')))).rejects.toThrow(/niejednoznaczna relacja/);
  await expect(importXlsx(await fixture(s=>s.replace('http://schemas.openxmlformats.org/package/2006/relationships','urn:foreign')))).rejects.toThrow(/dokument relacji/);
  const external=await fixture(s=>s.replace('Target="worksheets/sheet1.xml"','TargetMode="External" Target="worksheets/sheet1.xml"'));
  await expect(importXlsx(external)).rejects.toThrow(/brak pliku arkusza/);
});
it('P03-053: XLSX resolves safe relative package paths without accepting encoded separators or traversal outside the archive', async () => {
  const relative = await fixture(s=>s.replace('worksheets/sheet1.xml','./worksheets/../worksheets/sheet1.xml'));
  expect((await importXlsx(relative)).sheets[0].cells['0,0'].v).toBe(42);
  const absolute = await fixture(s=>s.replace('worksheets/sheet1.xml','/xl/worksheets/sheet1.xml'));
  expect((await importXlsx(absolute)).sheets[0].cells['0,0'].v).toBe(42);
  for (const target of ['worksheets%2Fsheet1.xml','../..//xl/worksheets/sheet1.xml','worksheets/%2e%2e/worksheets/sheet1.xml']) {
    await expect(importXlsx(await fixture(s=>s.replace('worksheets/sheet1.xml',target)))).rejects.toThrow(/brak pliku arkusza/);
  }
});
