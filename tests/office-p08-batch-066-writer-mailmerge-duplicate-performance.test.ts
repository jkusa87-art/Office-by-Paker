import { expect, it, vi } from 'vitest';
import { tableToData } from '../src/writer/mailmerge';

it('numeruje setki powielonych nazw danych seryjnych bez ponownych kwadratowych poszukiwań i nie zajmuje istniejących nazw', () => {
  const count = 400;
  const header = [...Array(count).fill('Pole'), 'Pole (2)', 'Pole (3)'];
  const row = header.map((_,i)=>String(i));
  const has = vi.spyOn(Set.prototype,'has');
  let result:ReturnType<typeof tableToData>, checks:number;
  try {
    result = tableToData([header,row]);
    checks = has.mock.calls.filter(([name])=>typeof name==='string' && name.startsWith('Pole')).length;
  } finally { has.mockRestore(); }
  expect(checks!).toBeLessThan(5000);
  expect(result!.fields).toHaveLength(count+2);
  expect(new Set(result!.fields).size).toBe(count+2);
  expect(result!.fields.slice(0,4)).toEqual(['Pole','Pole (4)','Pole (5)','Pole (6)']);
  expect(result!.fields.slice(-3)).toEqual(['Pole (402)','Pole (2)','Pole (3)']);
  expect(result!.rows[0]['Pole (402)']).toBe('399');
  expect(result!.rows[0]['Pole (2)']).toBe('400');
});
