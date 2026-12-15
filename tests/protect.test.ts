import { describe, it, expect } from 'vitest';
import { newWorkbook, setCell } from '../src/sheets/model';
import { exportXlsx, importXlsx } from '../src/sheets/xlsx';
import { exportOds, importOds } from '../src/sheets/ods';

describe('ochrona arkusza', () => {
  const mk = () => { const wb = newWorkbook(); setCell(wb.sheets[0], 0, 0, { v: 1 }); wb.sheets[0].protect = true; return wb; };
  it('XLSX', async () => { const wb = await importXlsx(await exportXlsx(mk())); expect(wb.sheets[0].protect).toBe(true); });
  it('ODS', async () => { const wb = await importOds(await exportOds(mk())); expect(wb.sheets[0].protect).toBe(true); });
  it('brak ochrony', async () => { const w = mk(); w.sheets[0].protect = false; expect((await importXlsx(await exportXlsx(w))).sheets[0].protect).toBeFalsy(); });
});
