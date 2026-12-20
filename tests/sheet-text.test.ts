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

it('imports measurements, pipe directives and escaped multiline text', () => {
  expect(parseCsv('Monitor 24";Opis\nTV;LCD')).toEqual([['Monitor 24"', 'Opis'],['TV','LCD']]);
  expect(parseCsv('"sep=|"\r\n"Łódź|port"|2,50')).toEqual([['Łódź|port','2,50']]);
  expect(parseCsv('"a ""b""\nc";d')).toEqual([['a "b"\nc','d']]);
});
it('keeps identifiers and padded data while reading grouped Polish prices', async () => {
  const {importCsv,exportCsv} = await import('../src/sheets/csv');
  const {newWorkbook} = await import('../src/sheets/model');
  const wb = newWorkbook();
  const sh = wb.sheets[0] = importCsv('Kod;Konto;Pole;Kwota\n0012;12345678901234567890; 42 ;1 234 567,89');
  expect(Object.values(sh.cells).slice(4).map(c=>c.v)).toEqual(['0012','12345678901234567890',' 42 ',1234567.89]);
  expect(exportCsv(wb)).toContain('" 42 "');
  sh.cells = {'0,0':{v:'A'},'1,0':{v:''}};
  expect(parseCsv(exportCsv(wb))).toEqual([['A'],['']]);
});

it('round trips a single column containing commas and explicit pipe exports', async () => {
  const {exportCsv,importCsv} = await import('../src/sheets/csv');
  const {newWorkbook} = await import('../src/sheets/model');
  const wb = newWorkbook();
  wb.sheets[0].cells = {'0,0':{v:'Łódź, Polska'}};
  expect(parseCsv(exportCsv(wb))).toEqual([['Łódź, Polska']]);
  wb.sheets[0].cells['0,1'] = {v:'A|B'};
  expect(parseCsv(exportCsv(wb,0,'|'))).toEqual([['Łódź, Polska','A|B']]);
  expect(importCsv('1e999').cells['0,0'].v).toBe('1e999');
});
