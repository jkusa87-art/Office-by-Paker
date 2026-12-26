import { afterEach, expect, it, vi } from 'vitest';
import { newWorkbook, parseInput } from '../src/sheets/model';
import { formatValue } from '../src/sheets/format';
import { mountSheets } from '../src/sheets/sheetapp';
import { parseCsv } from '../src/io/delimited';

it('detects CSV and TSV after single-cell report titles without losing decimal commas', () => {
  expect(parseCsv('Raport\r\nTowar;Cena\r\nA;10,50')).toEqual([['Raport'], ['Towar','Cena'], ['A','10,50']]);
  expect(parseCsv('\ufeff"Raport,\n grudzień"\r\nTowar\tCena\r\nA\t10,50')).toEqual([['Raport,\n grudzień'], ['Towar','Cena'], ['A','10,50']]);
  expect(parseCsv('\n"Raport, grudzień"\nTowar;Cena\nA;10,50')).toEqual([[''],['Raport, grudzień'],['Towar','Cena'],['A','10,50']]);
  expect(parseCsv('sep=,\nRaport\nA;B,10')).toEqual([['Raport'],['A;B','10']]);
  expect(parseCsv('"Raport, A"\n"Raport; B"')).toEqual([['Raport, A'], ['Raport; B']]);
  expect(parseCsv('12,50;3,75;0,00')).toEqual([['12,50','3,75','0,00']]);
});

it('parses fractional time without changing an elapsed format selected for the cell', () => {
  const prior = { v: 1.25, s: { fmt: '[m]:ss', b: true } };
  const cell = parseInput('31:01:02,125', prior)!;
  expect(cell.v).toBeCloseTo((31 * 3600 + 62.125) / 86400, 12);
  expect(cell.s).toEqual(prior.s);
  expect(formatValue(cell.v!, cell.s?.fmt)).toBe('1861:02');
  const seconds = parseInput('-00:01:30.125', { s: { fmt: '[s].000' } })!;
  expect(seconds.v).toBeCloseTo(-90.125 / 86400, 12);
  expect(formatValue(seconds.v!, seconds.s?.fmt)).toBe('-90,125');
  expect(parseInput('09:21:07,125')?.s?.fmt).toBe('hh:mm:ss.000');
  expect(parseInput('29.02.2028 09:21:07.125')?.s?.fmt).toBe('dd.mm.yyyy hh:mm:ss.000');
  expect(parseInput('02:60:00,125')?.v).toBe('02:60:00,125');
});

afterEach(() => {
  window.dispatchEvent(new Event('paker:leave'));
  document.body.replaceChildren();
  localStorage.removeItem('obp.sheets.draft.v1');
  vi.unstubAllGlobals();
});

it('edits a duration in the formula bar and exposes duration/text formats', async () => {
  vi.stubGlobal('matchMedia', () => ({ matches:false, addEventListener(){}, removeEventListener(){} }));
  const wb = newWorkbook();
  wb.sheets[0].cells['0,0'] = { v: 90.125 / 86400, s: { fmt: '[s].000' }, note: 'Pomiar' };
  const k = 'obp.sheets.draft.v1';
  localStorage.setItem(k, JSON.stringify({ wb }));
  const root = document.body.appendChild(document.createElement('main'));
  await mountSheets(root,null);
  const numberFormat = root.querySelector<HTMLSelectElement>('#numfmt')!;
  expect([...numberFormat.options].map(o=>o.value)).toEqual(expect.arrayContaining(['[m]:ss','[s].000','@','hh:mm:ss']));
  const fx = root.querySelector<HTMLInputElement>('#fx')!;
  expect(fx.value).toBe('00:01:30,125');
  fx.focus(); fx.value='00:01:31,125'; fx.dispatchEvent(new Event('input'));
  fx.dispatchEvent(new KeyboardEvent('keydown',{key:'Enter', bubbles:true,cancelable:true}));
  window.dispatchEvent(new Event('pagehide'));
  const current=JSON.parse(localStorage.getItem(k)!).wb.sheets[0].cells['0,0'];
  expect(current.v).toBeCloseTo(91.125 / 86400,12);
  expect(current.s.fmt).toBe('[s].000');
  expect(current.note).toBe('Pomiar');
});
