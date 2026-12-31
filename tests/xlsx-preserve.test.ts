import { readFileSync } from 'node:fs';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { exportXlsx, importXlsx } from '../src/sheets/xlsx';
import { Evaluator } from '../src/sheets/formula';

const load = () => importXlsx(new Uint8Array(readFileSync('tests/fixtures/zachowanie.xlsx')));
async function parts(data: Uint8Array) { const z = await JSZip.loadAsync(data); return { z, sheet: await z.file('xl/worksheets/sheet1.xml')!.async('string'), wb: await z.file('xl/workbook.xml')!.async('string'), styles: await z.file('xl/styles.xml')!.async('string') }; }

describe('XLSX: nic nie ginie po otwarciu i zapisaniu', () => {
  it('odczytuje tabelę i liczy odwołania do kolumn', async () => {
    const wb = await load(), ev = new Evaluator(wb);
    expect(wb.sheets[0].tables?.[0]).toMatchObject({ name: 'Tab1', cols: ['Nazwa', 'Ile', 'Cena', 'Razem'], r2: 10, style: 'TableStyleMedium9', stripes: true });
    expect(ev.value(0, 1, 3)).toBe(2.5); expect(ev.value(0, 0, 5)).toBe(962.5); expect(ev.value(0, 1, 5)).toBe('Ile');
  });
  it('zapisuje z powrotem wszystkie elementy arkusza', async () => {
    const { z, sheet, wb, styles } = await parts(await exportXlsx(await load()));
    expect(sheet).toContain('<tablePart r:id='); expect(await z.file('xl/tables/table1.xml')!.async('string')).toContain('displayName="Tab1" ref="A1:D11"');
    for (const x of ['type="dataBar"', 'type="iconSet"', 'type="expression"', 'stopIfTrue="1"', 'type="duplicateValues"', '<formula>$H$1</formula>', '<formula>$B2&gt;5</formula>',
      'orientation="landscape"', 'paperSize="8"', 'fitToHeight="0"', '<pageSetUpPr fitToPage="1"/>', 'gridLines="1"', 'Naglowek', '&amp;P/&amp;N', '<brk id="5"', 'outlineLevel="1"',
      'location="Lista!A1"', '<formula1>Lista!$A$1:$A$3</formula1>', 'prompt="z listy"', 'LEN(M1)&gt;3', '=Tab1[[#This Row],[Ile]]'.slice(1)]) expect(sheet).toContain(x);
    for (const x of ['style="dashed"', '<strike/>', 'val="double"', 'textRotation="45"', 'indent="2"', 'locked="0"', 'lightGrid']) expect(styles).toContain(x);
    for (const x of ['_xlnm.Print_Titles', '$1:$1', 'name="Stawka"', 'name="Podwojna"']) expect(wb).toContain(x);
    expect(await z.file('xl/worksheets/_rels/sheet1.xml.rels')!.async('string')).toContain('Target="https://pakersoft.com/"');
    expect(await z.file('xl/sharedStrings.xml')!.async('string')).toMatch(/<b(\s[^>]*)?\/>|<b val="1"/);
    expect(await z.file('xl/worksheets/sheet2.xml')!.async('string')).toContain('<autoFilter ref="C1:D4"><filterColumn colId="1"><filters><filter val="x"/>');
  });
  it('drugi zapis daje ten sam wynik', async () => {
    const a = await parts(await exportXlsx(await load())), b = await parts(await exportXlsx(await importXlsx(await exportXlsx(await load()))));
    let i = 0; while (i < a.sheet.length && a.sheet[i] === b.sheet[i]) i++; const same = (x: string) => x.replace(/dxfId="\d+"/g, ""); void i; expect(same(b.sheet)).toBe(same(a.sheet)); expect(b.wb).toBe(a.wb);
  });
});
it('tabela przestawna wraca do pliku razem z pamięcią podręczną', async () => {
  const wb = await importXlsx(new Uint8Array(readFileSync('tests/fixtures/przestawna.xlsx')));
  expect(wb.sheets[1].pivots).toHaveLength(1); expect(wb.caches).toHaveLength(1);
  const z = await JSZip.loadAsync(await exportXlsx(wb)), rels = await z.file('xl/worksheets/_rels/sheet2.xml.rels')!.async('string');
  expect(rels).toContain('/pivotTable"'); expect(await z.file('xl/workbook.xml')!.async('string')).toMatch(/<\/definedNames>?.*<pivotCaches>|<\/sheets><pivotCaches>/);
  const types = await z.file('[Content_Types].xml')!.async('string'); for (const n of Object.keys(z.files).filter((f) => /pivot.*\.xml$/.test(f))) expect(types).toContain(`PartName="/${n}"`);
  expect((await importXlsx(await z.generateAsync({ type: 'uint8array' }))).sheets[1].pivots).toEqual(wb.sheets[1].pivots);
});
it('wykres z pliku zachowuje wygląd, a po zmianie zakresu powstaje od nowa', async () => {
  const z0 = await JSZip.loadAsync(await exportXlsx({ sheets: [{ name: 'A', colW: {}, merges: [], cells: { '0,0': { v: 'x' }, '0,1': { v: 'y' }, '1,0': { v: 'a' }, '1,1': { v: 1 }, '2,0': { v: 'b' }, '2,1': { v: 2 } }, charts: [{ id: 'c', type: 'column', title: 'T', r1: 0, c1: 0, r2: 2, c2: 1, x: 300, y: 50, w: 400, h: 250 }] }] }));
  z0.file('xl/charts/chart1.xml', (await z0.file('xl/charts/chart1.xml')!.async('string')).replace(/2B6CB0/g, 'ABCDEF'));
  const wb = await importXlsx(await z0.generateAsync({ type: 'uint8array' })), text = async () => { const z = await JSZip.loadAsync(await exportXlsx(wb)); return (await Promise.all(Object.keys(z.files).filter((f) => /charts\/[^/]*\.xml$/.test(f)).map((f) => z.file(f)!.async('string')))).join(''); };
  wb.sheets[0].charts![0].x += 100; expect(await text()).toContain('ABCDEF'); wb.sheets[0].charts![0].r2 = 1; expect(await text()).not.toContain('ABCDEF');
});
