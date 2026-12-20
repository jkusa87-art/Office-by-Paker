import { expect, it } from 'vitest';
import { parseCsv } from '../src/sheets/csv';
import { newWorkbook } from '../src/sheets/model';
import { exportOds, importOds } from '../src/sheets/ods';
import JSZip from 'jszip';

it('CSV rozpoznaje separator poza cytowanym tekstem', () => {
  expect(parseCsv('"Nazwa,\n opis, ""uwagi""";Cena\r\nA;1,20')).toEqual([['Nazwa,\n opis, "uwagi"', 'Cena'], ['A', '1,20']]);
  expect(parseCsv('sep=;\n1,2;3,4')).toEqual([['1,2','3,4']]);
  expect(parseCsv('1,2\t3,4')).toEqual([['1,2','3,4']]);
  expect(parseCsv('""')).toEqual([['']]);
});

it('ODS zachowuje odstępy w atrybutach, akapitach i komentarzach', async () => {
  const wb = newWorkbook();
  const v = '  A  B\tC & D\n\nE  ';
  wb.sheets[0].cells['0,0'] = { v, note: v };
  const bytes = await exportOds(wb);
  const check = async (data: Uint8Array) => expect((await importOds(data)).sheets[0].cells['0,0']).toMatchObject({ v, note: v });
  await check(bytes);
  const zip = await JSZip.loadAsync(bytes);
  const xml = await zip.file('content.xml')!.async('string');
  zip.file('content.xml', xml.replace(/ office:string-value="[^"]*"/g, ''));
  await check(await zip.generateAsync({ type: 'uint8array' }));
});

it('rozpoznaje arkusze z przecinkami dziesiętnymi bez nagłówka i zachowuje puste wiersze', () => {
  expect(parseCsv('12,50;3,75;0,00\r\n-1,20;2,30;4,50')).toEqual([
    ['12,50','3,75','0,00'], ['-1,20','2,30','4,50'],
  ]);
  expect(parseCsv('\r\n\nA;B\n1,2;3,4')).toEqual([[''],[''],['A','B'],['1,2','3,4']]);
  expect(parseCsv('sep=,\n12,50;3,75')).toEqual([['12','50;3','75']]);
  expect(parseCsv('1,2,3;4,5')).toEqual([['1','2','3;4','5']]);
  expect(parseCsv('opis; uwagi,produkt,cena')).toEqual([['opis; uwagi','produkt','cena']]);
});
