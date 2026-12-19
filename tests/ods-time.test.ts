import { expect, it } from 'vitest';
import { newWorkbook } from '../src/sheets/model';
import { exportOds, importOds } from '../src/sheets/ods';
import { formatValue, dateToSerial } from '../src/sheets/format';
import JSZip from 'jszip';

it('zapisuje daty, czas i sumy godzin jako natywne wartości ODS', async () => {
  const wb = newWorkbook();
  const values = [
    [dateToSerial(new Date('2028-02-29T12:34:56Z')), 'dd.mm.yyyy hh:mm:ss', '29.02.2028 12:34:56'],
    [0.375, 'hh:mm:ss', '09:00:00'],
    [1.25, '[hh]:mm:ss', '30:00:00'],
    [-0.125, '[hh]:mm:ss', '-03:00:00'],
  ] as const;
  values.forEach(([v, fmt], i) => { wb.sheets[0].cells[i + ',0'] = { v, s: { fmt } }; });
  const bytes = await exportOds(wb);
  const xml = await (await JSZip.loadAsync(bytes)).file('content.xml')!.async('string');
  expect(xml).toContain('office:time-value="PT30H0M0S"');
  expect(xml).toContain('office:date-value="2028-02-29T12:34:56"');
  const back = await importOds(bytes);
  expect(back.sheets[0].colW[0]).toBeGreaterThan(160);
  expect(wb.sheets[0].colW[0]).toBeUndefined();
  values.forEach(([v, , expected], i) => {
    const cell = back.sheets[0].cells[i + ',0'];
    expect(cell.v).toBeCloseTo(v, 9);
    expect(formatValue(cell.v!, cell.s?.fmt)).toBe(expected);
  });
});

it('odróżnia czas zegarowy od liczby przepracowanych godzin', () => {
  expect(formatValue(1.5, 'hh:mm')).toBe('12:00');
  expect(formatValue(1.5, '[h]:mm')).toBe('36:00');
});
