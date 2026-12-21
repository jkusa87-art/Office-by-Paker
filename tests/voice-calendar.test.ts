import { test, expect, vi } from 'vitest';
import { parseSpokenDate, spokenToday } from '../src/speech';
import { spokenField } from '../src/writer/formfields';

const base = new Date(2028, 1, 29, 12);
test.each([
  ['przedwczoraj', '2028-02-27'],
  ['na jutro', '2028-03-01'],
  ['po jutrze', '2028-03-02'],
  ['w zeszłą środę', '2028-02-23'],
  ['ostatni wtorek', '2028-02-22'],
  ['najbliższa sobota', '2028-03-04'],
  ['za rok', '2029-02-28'],
  ['za cztery lata', '2032-02-29'],
  ['dwa lata temu', '2026-02-28'],
  ['za pół roku', '2028-08-29'],
  ['półtora roku temu', '2026-08-29'],
  ['koniec miesiąca', '2028-02-29'],
  ['ostatni dzień przyszłego miesiąca', '2028-03-31'],
  ['pierwszy dzień poprzedniego kwartału', '2027-10-01'],
  ['koniec kwartału', '2028-03-31'],
  ['początek następnego roku', '2029-01-01'],
  ['koniec zeszłego roku', '2027-12-31'],
  ['z dnia pierwszego maja 2027 roku', '2027-05-01'],
  ['w dniu 12 stycznia tego roku', '2028-01-12'],
  ['na dzień 21 grudnia zeszłego roku', '2027-12-21'],
  ['1 marca przyszłego roku', '2029-03-01'],
  ['29 lutego przyszłego roku', null],
  ['nie dzisiaj', null],
  ['za kilka lat', null],
  ['za pół roku temu', null],
] as const)('spoken calendar: %s', (words, expected) => {
  expect(parseSpokenDate(words, base)).toBe(expected);
});

test('today is an explicit choice, not a substring', () => {
  expect(spokenToday('Dzisiejszą datę')).toBe(true);
  expect(spokenToday('nie dzisiaj, jutro')).toBe(false);
  expect(spokenToday('bez daty obecnej')).toBe(false);
});

test('contract dates use explicit relative context, never infer an omitted purchase year', () => {
  vi.useFakeTimers();
  try {
    vi.setSystemTime(base);
    expect(spokenField('Data zakupu','12 stycznia')).toBe('12 stycznia');
    expect(spokenField('Data zakupu','12 stycznia tego roku')).toBe('12.01.2028');
    expect(spokenField('Data zawarcia umowy','przedwczoraj')).toBe('27.02.2028');
    expect(spokenField('Data płatności','koniec kwartału')).toBe('31.03.2028');
  } finally { vi.useRealTimers(); }
});
