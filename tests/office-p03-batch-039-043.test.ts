import { it, expect } from 'vitest';
import JSZip from 'jszip';
import { newWorkbook } from '../src/sheets/model';
import { exportXlsx, importXlsx } from '../src/sheets/xlsx';
import { exportOds, importOds } from '../src/sheets/ods';
import { newDeck } from '../src/slides/model';
import { exportPptx, importPptx } from '../src/slides/pptx';

async function edited(source: Uint8Array, path: string, change: (xml:string)=>string) {
  const zip = await JSZip.loadAsync(source);
  const xml = await zip.file(path)!.async('string');
  const next = change(xml);
  expect(next).not.toBe(xml);
  zip.file(path,next);
  return zip.generateAsync({type:'uint8array'});
}
async function workbookBytes() {
  const wb = newWorkbook();
  wb.sheets[0].cells['0,0'] = {v:42};
  return exportXlsx(wb);
}
it('P03-039: XLSX rejects ambiguous workbook structure and ignores unrelated nested sheet descriptors', async () => {
  const source = await workbookBytes();
  const path = 'xl/workbook.xml';
  for (const change of [
    (s:string)=>s.replace(/<workbook(?=[ >])/,'<foreign').replace('</workbook>','</foreign>'),
    (s:string)=>s.replace('</sheets>','</sheets><sheets/>')
  ]) await expect(importXlsx(await edited(source,path,change))).rejects.toThrow(/lista arkuszy/);
  const nested = await edited(source,path,s=>s.replace('</sheets>','</sheets><extLst><ext uri="test"><sheet name="Ghost" sheetId="2" r:id="invalid"/></ext></extLst>'));
  const wb = await importXlsx(nested);
  expect(wb.sheets).toHaveLength(1);
  expect(wb.sheets[0].cells['0,0'].v).toBe(42);
});
it('P03-040: XLSX fails visibly when a referenced sheet part or relationship is missing', async () => {
  const source = await workbookBytes();
  const zip = await JSZip.loadAsync(source);
  zip.remove('xl/worksheets/sheet1.xml');
  await expect(importXlsx(await zip.generateAsync({type:'uint8array'}))).rejects.toThrow(/brak pliku arkusza/);
  const noRel = await edited(source,'xl/workbook.xml',s=>s.replace('r:id="rId1"','r:id="missing"'));
  await expect(importXlsx(noRel)).rejects.toThrow(/brak pliku arkusza/);
});
it('P03-041: XLSX data comes from exactly one real sheetData, not rows in extensions', async () => {
  const source = await workbookBytes(), path = 'xl/worksheets/sheet1.xml';
  for (const change of [
    (s:string)=>s.replace('</sheetData>','</sheetData><sheetData/>'),
    (s:string)=>s.replace('<sheetData>','<extLst><ext uri="test"><sheetData>').replace('</sheetData>','</sheetData></ext></extLst>'),
    (s:string)=>s.replace(/<worksheet(?=[ >])/,'<foreign').replace('</worksheet>','</foreign>')
  ]) await expect(importXlsx(await edited(source,path,change))).rejects.toThrow(/niepoprawn/);
  const nested = await edited(source,path,s=>s.replace('</sheetData>','</sheetData><extLst><ext uri="test"><row r="1"><c r="A1"><v>99</v></c></row></ext></extLst>'));
  expect((await importXlsx(nested)).sheets[0].cells['0,0'].v).toBe(42);
});
it('P03-042: ODS rejects duplicate or incorrect body/spreadsheet rather than dropping a table', async () => {
  const wb = newWorkbook(); wb.sheets[0].cells['0,0'] = {v:42};
  const source = await exportOds(wb);
  for (const change of [
    (s:string)=>s.replace(/office:document-content/g,'office:foreign'),
    (s:string)=>s.replace('</office:body>','</office:body><office:body><office:spreadsheet/></office:body>'),
    (s:string)=>s.replace('</office:spreadsheet>','</office:spreadsheet><office:spreadsheet/>')
  ]) await expect(importOds(await edited(source,'content.xml',change))).rejects.toThrow(/office:spreadsheet/);
  expect((await importOds(source)).sheets[0].cells['0,0'].v).toBe(42);
});
it('P03-043: PPTX uses only the actual slide size and refuses ambiguous dimensions', async () => {
  const source = await exportPptx(newDeck()), path = 'ppt/presentation.xml';
  const nested = await edited(source,path,s=>s.replace('<p:sldSz','<p:extLst><p:ext uri="test"><p:sldSz cx="1270000" cy="1270000"/></p:ext></p:extLst><p:sldSz'));
  const deck = await importPptx(nested);
  expect([deck.w,deck.h]).toEqual([960,540]);
  const duplicate = await edited(source,path,s=>s.replace('<p:sldSz','<p:sldSz cx="1270000" cy="1270000"/><p:sldSz'));
  await expect(importPptx(duplicate)).rejects.toThrow(/powielony rozmiar/);
});
