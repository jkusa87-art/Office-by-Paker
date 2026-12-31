import { expect, it } from 'vitest';
import JSZip from 'jszip';
import { newSheet, key, type Workbook } from '../src/sheets/model';
import { Evaluator } from '../src/sheets/formula';
import { chartSvg, readChartData, type ChartDef } from '../src/sheets/chart';
import { exportXlsx, importXlsx } from '../src/sheets/xlsx';

const chart = (o: Partial<ChartDef> = {}): ChartDef => ({ id: 'a', type: 'combo', title: 'Sprzedaż', r1: 0, c1: 0, r2: 3, c2: 3, x: 300, y: 60, w: 440, h: 300, ...o });
const data = () => {
  const sh = newSheet('Dane');
  [['M', 'Sztuki', 'Zwroty', 'Marża'], ['sty', 10, 1, 0.2], ['lut', 20, 3, 0.3], ['mar', 15, 2, 0.25]].forEach((row, r) => row.forEach((v, c) => { sh.cells[key(r, c)] = { v }; }));
  return sh;
};

it('wykres złożony: kolumny, linia i druga oś przechodzą przez XLSX', async () => {
  const sh = data(); sh.charts = [chart({ look: { 1: { kind: 'column' }, 2: { kind: 'area' }, 3: { kind: 'line', sec: true } } })];
  const svg = chartSvg(sh.charts[0], readChartData((r, c) => sh.cells[key(r, c)]?.v, sh.charts[0]), 440, 280);
  expect(svg).toContain('<polyline'); expect(svg).toContain('<polygon'); expect((svg.match(/<title>Sztuki/g) ?? []).length).toBeGreaterThan(2);
  const bytes = await exportXlsx({ sheets: [sh] });
  const xml = await (await JSZip.loadAsync(bytes)).file('xl/charts/chart1.xml')!.async('string');
  for (const t of ['c:barChart', 'c:lineChart', 'c:areaChart']) expect(xml).toContain('<' + t);
  expect(xml).toContain('<c:axId val="444"/>');
  const back = (await importXlsx(bytes)).sheets[0].charts![0];
  expect(back.type).toBe('combo'); expect(back.look).toEqual(sh.charts[0].look); expect([back.c1, back.c2]).toEqual([0, 3]);
});

it('po zmianie jednej komórki przeliczają się tylko zależne formuły, a wynik jest taki jak od zera', () => {
  const a = newSheet('A'), b = newSheet('B');
  a.cells = { '0,0': { v: 1 }, '1,0': { v: 2 }, '2,0': { f: 'SUM(A1:A2)' }, '3,0': { f: 'A3*2' }, '4,0': { f: 'B!A1' }, '5,0': { f: 'INDIRECT("A1")' }, '6,0': { v: 7 } };
  b.cells = { '0,0': { f: 'A!A4+1' } };
  const wb: Workbook = { sheets: [a, b] }, ev = new Evaluator(wb);
  const all = (e: Evaluator) => [0, 1, 2, 3, 4, 5, 6].map((r) => e.value(0, r, 0)).concat([e.value(1, 0, 0)]);
  all(ev);
  const set = (k: string, cell: any) => { const before = a.cells[k]; if (cell) a.cells[k] = cell; else delete a.cells[k]; const ok = ev.touch(0, k, before); expect(ok).toBe(true); expect(all(ev)).toEqual(all(new Evaluator(wb))); };
  set('0,0', { v: 10 }); expect(ev.value(0, 4, 0)).toBe(25);
  set('6,0', { f: 'A4+A1' }); set('1,0', { f: 'A1*3' }); set('0,0', { v: 5 }); set('1,0', undefined); set('2,0', { v: 'x' });
  set('3,0', { f: 'IF(A1>3,A1,0)' }); set('0,0', { v: 1 }); set('0,0', { v: 9 }); expect(ev.value(0, 3, 0)).toBe(9);
  a.cells['8,0'] = { f: 'SEQUENCE(3)' };
  expect(ev.touch(0, '8,0', undefined)).toBe(false);
});

it('ODS zachowuje łącza, układ strony i wykres złożony', async () => {
  const { exportOds, importOds } = await import('../src/sheets/ods');
  const sh = data();
  sh.cells['5,0'] = { v: 'Strona' }; sh.cells['6,0'] = { v: 12 }; sh.cells['7,0'] = { v: 'Skok' };
  sh.links = [{ r1: 5, c1: 0, r2: 5, c2: 0, url: 'https://example.com/?a=1&b=2', tip: 'Opis' }, { r1: 6, c1: 0, r2: 6, c2: 0, url: 'mailto:a@example.com' }, { r1: 7, c1: 0, r2: 7, c2: 1, loc: "'Mój arkusz'!B2" }];
  sh.page = { landscape: true, paper: 8, fitW: 1, fitH: 0, margins: { left: 0.5, right: 0.6, top: 1, bottom: 0.9, header: 0.3, footer: 0.4 }, header: '&LFirma A&&B&CStrona &P z &N', footer: '&R&D', grid: true, centerH: true, titleRows: [0, 0], titleCols: [0, 1], rowBreaks: [3, 20], colBreaks: [2] };
  sh.charts = [chart({ look: { 1: { kind: 'column' }, 2: { kind: 'column' }, 3: { kind: 'line', sec: true } } })];
  const wb = { sheets: [sh, newSheet('Mój arkusz')] };
  const bytes = await exportOds(wb);
  if (process.env.ZAPISZ) (await import('node:fs')).writeFileSync(process.env.ZAPISZ + '/t.ods', bytes);
  if (process.env.ZAPISZ) (await import('node:fs')).writeFileSync(process.env.ZAPISZ + '/t.xlsx', await exportXlsx(wb));
  const back = (await importOds(bytes)).sheets[0];
  expect(back.links).toEqual(sh.links); expect(back.page).toEqual(sh.page);
  expect(back.charts![0].type).toBe('combo'); expect(back.charts![0].look).toEqual(sh.charts[0].look);
  expect(back.cells['6,0'].v).toBe(12); expect(back.cells['5,0'].v).toBe('Strona');
});

it('ODS i XLSX przenoszą kolumny powyżej dwusetnej', async () => {
  const { exportOds, importOds } = await import('../src/sheets/ods');
  const sh = newSheet('Szeroki'); sh.cells = { '0,0': { v: 1 }, '2,16383': { v: 'XFD' }, '1,700': { f: 'A1+1' } }; sh.colW = { 700: 150 };
  for (const back of [(await importOds(await exportOds({ sheets: [sh] }))).sheets[0], (await importXlsx(await exportXlsx({ sheets: [sh] }))).sheets[0]]) {
    expect(back.cells['2,16383'].v).toBe('XFD'); expect(back.cells['1,700'].f).toBe('A1+1'); expect(Math.round(back.colW[700])).toBe(150);
  }
});
