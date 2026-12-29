import { expect, it } from 'vitest';
import { parseInput, calendarInput } from '../src/sheets/model';
import { formatValue } from '../src/sheets/format';

it('accepts 12-hour clock entry including midnight, noon and date-time', () => {
  const values:[string,number,string][]=[
    ['1:30 PM',13.5/24,'1:30 PM'],
    ['12:00 AM',0,'12:00 AM'],
    ['12:00 pm',0.5,'12:00 PM'],
    ['2:15:30 am',(2*3600+15*60+30)/86400,'2:15:30 AM'],
    ['2024-01-01 9:05 PM',45292+(21*60+5)/1440,'01.01.2024 9:05 PM'],
  ];
  values.forEach(([text,value,display])=>{
    const cell=parseInput(text)!;
    expect(cell.v).toBeCloseTo(value,10);
    expect(formatValue(cell.v!,cell.s?.fmt)).toBe(display);
  });
  for (const text of ['0:30 AM','13:30 PM','-1:00 AM','12:60 PM','PM','2024-01-011:00 PM']) {
    expect(calendarInput(text)).toBeUndefined();
    expect(parseInput(text)?.v).toBe(text);
  }
  expect(parseInput('23:10')?.s?.fmt).toBe('hh:mm');
  expect(parseInput('1:15 PM',{s:{fmt:'@'}})?.v).toBe('1:15 PM');
});
