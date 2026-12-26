import { expect, it } from 'vitest';
import { newWorkbook } from '../src/sheets/model';
import { exportOds, importOds } from '../src/sheets/ods';
import { formatValue, dateToSerial } from '../src/sheets/format';
import JSZip from 'jszip';
import { exportXlsx, importXlsx } from '../src/sheets/xlsx';

it('zapisuje daty, czas i sumy godzin jako natywne wartości ODS', async () => {
  const wb = newWorkbook();
  const values = [
    [dateToSerial(new Date('2028-02-29T12:34:56Z')), 'dd.mm.yyyy hh:mm:ss', '29.02.2028 12:34:56'],
    [dateToSerial(new Date('2028-02-29T12:34:56Z')), 'dddd, d mmmm yyyy hh:mm', 'wtorek, 29 lutego 2028 12:34'],
    [dateToSerial(new Date('2028-02-29T00:00:00Z')), 'mmmm yyyy', 'luty 2028'],
    [dateToSerial(new Date('2028-02-29T00:00:00Z')), 'ddd d mmm', 'wt. 29 II'],
    [0.375, 'hh:mm:ss', '09:00:00'],
    [1.25, '[hh]:mm:ss', '30:00:00'],
    [-0.125, '[hh]:mm:ss', '-03:00:00'],
  ] as const;
  values.forEach(([v, fmt], i) => { wb.sheets[0].cells[i + ',0'] = { v, s: { fmt } }; });
  const bytes = await exportOds(wb);
  const xml = await (await JSZip.loadAsync(bytes)).file('content.xml')!.async('string');
  expect(xml).toContain('office:time-value="PT30H0M0S"');
  expect(xml).toContain('office:date-value="2028-02-29T12:34:56"');
  expect(xml).toContain('<number:day-of-week number:style="long"');
  expect(xml).toContain('<number:month number:textual="true"');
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

it('odróżnia nazwę dnia od numeru dnia i pomija tekst w cudzysłowie', async () => {
  const v = dateToSerial(new Date('2028-03-01T00:00:00Z'));
  expect(formatValue(v, 'dddd mmmm')).toBe('środa marzec');
  expect(formatValue(v, '"d" mmmm')).toBe('d marzec');
  expect(formatValue(v, 'ddd d mmm')).toBe('śr. 1 III');
  const wb = newWorkbook();
  wb.sheets[0].colW[0] = 155;
  wb.sheets[0].cells['0,0'] = { v, s: { fmt: 'dddd, d mmmm yyyy' } };
  expect((await importOds(await exportOds(wb))).sheets[0].colW[0]).toBe(155);
});

it('preserves 12-hour clocks, short time components and fractional seconds in Calc', async()=>{
  const wb=newWorkbook();
  const values = [
    [0,'h:mm AM/PM','12:00 AM'],
    [0.5,'hh:mm AM/PM','12:00 PM'],
    [13.5/24,'h:mm AM/PM','1:30 PM'],
    [3723/86400,'h:m:s','1:2:3'],
    [3723.125/86400,'hh:mm:ss.000','01:02:03,125'],
    [59.999/86400,'mm:ss.00','01:00,00'],
    [1.125,'[h]:mm:ss','27:00:00'],
    [0.125,'[h]:mm:ss','3:00:00'],
  ] as const;
  values.forEach(([v,fmt],i)=>{wb.sheets[0].cells[i+',0']={v,s:{fmt}};});
  const data=await exportOds(wb);
  const xml=await (await JSZip.loadAsync(data)).file('content.xml')!.async('string');
  expect(xml).toContain('<number:am-pm/>');
  expect(xml).toContain('number:decimal-places="3"');
  const back=await importOds(data);
  values.forEach(([v,fmt,expected],i)=>{
    const cell=back.sheets[0].cells[i+',0'];
    expect(formatValue(v,fmt)).toBe(expected);
    expect(formatValue(cell.v!,cell.s?.fmt)).toBe(expected);
    expect(cell.v).toBeCloseTo(v,9);
  });
});

it('preserves elapsed minutes and seconds without wrapping at an hour or minute', async () => {
  const values = [
    [1.25, '[m]:ss', '1800:00'],
    [0.125, '[mm]:ss', '180:00'],
    [-90 / 86400, '[m]:ss', '-1:30'],
    [90 / 86400, '[s]', '90'],
    [1 / 86400, '[ss]', '01'],
    [90.125 / 86400, '[s].000', '90,125'],
    [59.999 / 86400, '[s].00', '60,00'],
    [1.25, '[m]', '1800'],
  ] as const;
  const wb = newWorkbook();
  values.forEach(([v, fmt, expected], i) => {
    expect(formatValue(v, fmt)).toBe(expected);
    wb.sheets[0].cells[i + ',0'] = { v, s: { fmt } };
  });
  const ods = await exportOds(wb);
  const xml = await (await JSZip.loadAsync(ods)).file('content.xml')!.async('string');
  expect(xml).toContain('number:truncate-on-overflow="false"><number:minutes');
  expect(xml).toContain('number:truncate-on-overflow="false"><number:seconds');
  for (const back of [await importOds(ods), await importXlsx(await exportXlsx(wb))]) {
    values.forEach(([v, , expected], i) => {
      const cell = back.sheets[0].cells[i + ',0'];
      expect(cell.v).toBeCloseTo(v, 9);
      expect(formatValue(cell.v!, cell.s?.fmt)).toBe(expected);
    });
  }
});
