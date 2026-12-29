import { expect, it } from 'vitest';
import { formatValue } from '../src/sheets/format';

it('scales each real percent token while leaving quoted or escaped percentages literal', () => {
  expect(formatValue(0.125, '0.0%%')).toBe('1250,0%%');
  expect(formatValue(0.00125, '%%0.0')).toBe('%%12,5');
  expect(formatValue(-0.125, '%0.0%')).toBe('-%1250,0%');
  expect(formatValue(0.125, '"%"0.0%')).toBe('%12,5%');
  expect(formatValue(0.125, '0.0\\%%')).toBe('12,5%%');
  expect(formatValue(0.125, '0.0%')).toBe('12,5%');
  expect(formatValue(0, '0.0%%')).toBe('0,0%%');
  expect(formatValue(1e307, '0%%')).toBe('1,00000E+311%%');
});

it('formats abbreviated 12-hour clock markers and preserves quoted markers', () => {
  expect(formatValue(13/24, 'h:mm A/P')).toBe('1:00 P');
  expect(formatValue(0, 'h:mm A/P')).toBe('12:00 A');
  expect(formatValue(0.5, 'hh:mm a/p')).toBe('12:00 p');
  expect(formatValue(1/24, 'hh:mm A/P')).toBe('01:00 A');
  expect(formatValue(13/24, 'h:mm "A/P"')).toBe('13:00 A/P');
  expect(formatValue(13/24, 'h:mm AM/PM')).toBe('1:00 PM');
});
