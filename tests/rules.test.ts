import { describe, it, expect } from 'vitest';
import { exportXlsx, importXlsx } from '../src/sheets/xlsx';
import { newWorkbook } from '../src/sheets/model';
import { condFor, validateInput, shiftRect } from '../src/sheets/rules';

describe('reguły arkusza', () => {
  it('ocena reguł', () => {
    const sh: any = { cf: [{ r1: 0, c1: 0, r2: 5, c2: 0, op: 'gt', v1: '10', bg: '#ff0000' }, { r1: 0, c1: 1, r2: 5, c2: 1, op: 'contains', v1: 'ab' }] };
    expect(condFor(sh, 1, 0, 11)).toBeTruthy(); expect(condFor(sh, 1, 0, 9)).toBeUndefined(); expect(condFor(sh, 1, 1, 'xABy')).toBeTruthy();
    expect(validateInput({ r1: 0, c1: 0, r2: 0, c2: 0, kind: 'list', items: ['Tak', 'Nie'] }, 'tak')).toBeNull();
    expect(validateInput({ r1: 0, c1: 0, r2: 0, c2: 0, kind: 'list', items: ['Tak', 'Nie'] }, 'Może')).toBeTruthy();
    expect(validateInput({ r1: 0, c1: 0, r2: 0, c2: 0, kind: 'whole', min: 1, max: 5 }, '7')).toBeTruthy();
    expect(validateInput({ r1: 0, c1: 0, r2: 0, c2: 0, kind: 'whole', min: 1, max: 5 }, '3')).toBeNull();
    expect(shiftRect({ r1: 2, c1: 0, r2: 4, c2: 0 }, 'row', 1, 2)).toMatchObject({ r1: 4, r2: 6 });
  });
  it('XLSX: zapis i odczyt reguł', async () => {
    const wb = newWorkbook(); const sh = wb.sheets[0];
    sh.cells['0,0'] = { v: 5 }; sh.cells['1,0'] = { v: 50 };
    sh.cf = [{ r1: 0, c1: 0, r2: 9, c2: 0, op: 'between', v1: '10', v2: '100', bg: '#ffc7ce', color: '#9c0006', b: true }, { r1: 0, c1: 1, r2: 9, c2: 1, op: 'contains', v1: 'x' }, { r1: 0, c1: 2, r2: 0, c2: 2, op: 'empty', bg: '#ffff00' }];
    sh.dv = [{ r1: 0, c1: 3, r2: 9, c2: 3, kind: 'list', items: ['Tak', 'Nie'] }, { r1: 0, c1: 4, r2: 9, c2: 4, kind: 'whole', min: 1, max: 5 }];
    const x = await exportXlsx(wb);
    (await import('node:fs')).writeFileSync('/tmp/obp/rules.xlsx', x);
    const b = (await importXlsx(x)).sheets[0];
    expect(b.cf?.length).toBe(3);
    expect(b.cf![0]).toMatchObject({ op: 'between', v1: '10', v2: '100', bg: '#ffc7ce', color: '#9c0006', b: true });
    expect(b.cf![1]).toMatchObject({ op: 'contains', v1: 'x' }); expect(b.cf![2].op).toBe('empty');
    expect(b.dv![0]).toMatchObject({ kind: 'list', items: ['Tak', 'Nie'] }); expect(b.dv![1]).toMatchObject({ kind: 'whole', min: 1, max: 5 });
  });
});

import { exportOds, importOds } from '../src/sheets/ods';
describe('ODS: reguły', () => {
  it('zapis i odczyt', async () => {
    const wb = newWorkbook(); const sh = wb.sheets[0]; sh.name = 'Moje dane';
    sh.cells['0,0'] = { v: 5 };
    sh.cf = [{ r1: 0, c1: 0, r2: 9, c2: 0, op: 'between', v1: '10', v2: '100', bg: '#ffc7ce', color: '#9c0006', b: true }, { r1: 0, c1: 1, r2: 9, c2: 1, op: 'contains', v1: 'x' }, { r1: 0, c1: 2, r2: 0, c2: 2, op: 'empty', bg: '#ffff00' }, { r1: 0, c1: 5, r2: 4, c2: 5, op: 'gt', v1: '7', bg: '#00ff00' }];
    sh.dv = [{ r1: 0, c1: 3, r2: 9, c2: 3, kind: 'list', items: ['Tak', 'Nie'] }, { r1: 0, c1: 4, r2: 9, c2: 4, kind: 'whole', min: 1, max: 5 }];
    const x = await exportOds(wb); (await import('node:fs')).writeFileSync('/tmp/obp/rules.ods', x);
    const b = (await importOds(x)).sheets[0];
    expect(b.cf?.length).toBe(4);
    expect(b.cf![0]).toMatchObject({ op: 'between', v1: '10', v2: '100', bg: '#ffc7ce', color: '#9c0006', b: true });
    expect(b.cf![1]).toMatchObject({ op: 'contains', v1: 'x' }); expect(b.cf![2].op).toBe('empty'); expect(b.cf![3]).toMatchObject({ op: 'gt', v1: '7' });
    expect(b.dv).toHaveLength(2);
    expect(b.dv![0]).toMatchObject({ kind: 'list', items: ['Tak', 'Nie'], r1: 0, r2: 9, c1: 3 }); expect(b.dv![1]).toMatchObject({ kind: 'whole', min: 1, max: 5 });
  });
});

describe('ODS: wykresy i zamrożone panele', () => {
  it('zapis i odczyt', async () => {
    const wb = newWorkbook(); const sh = wb.sheets[0];
    sh.cells['0,0'] = { v: 'Owoc' }; sh.cells['0,1'] = { v: 'Ilość' };
    ['jabłko', 'gruszka', 'śliwka'].forEach((n, i) => { sh.cells[`${i + 1},0`] = { v: n }; sh.cells[`${i + 1},1`] = { v: (i + 1) * 3 }; });
    sh.charts = [{ id: 'a', type: 'pie', title: 'Owoce', r1: 0, c1: 0, r2: 3, c2: 1, x: 300, y: 80, w: 400, h: 260 }];
    sh.freeze = { rows: 1, cols: 1 };
    const x = await exportOds(wb); (await import('node:fs')).writeFileSync('/tmp/obp/chart.ods', x);
    const b = (await importOds(x)).sheets[0];
    expect(b.freeze).toEqual({ rows: 1, cols: 1 });
    expect(b.charts?.length).toBe(1);
    expect(b.charts![0]).toMatchObject({ type: 'pie', title: 'Owoce', r1: 0, c1: 0, r2: 3, c2: 1 });
    expect(Math.abs(b.charts![0].x - 300)).toBeLessThan(2); expect(Math.abs(b.charts![0].w - 400)).toBeLessThan(2);
  });
});
