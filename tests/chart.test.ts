import { describe, it, expect } from 'vitest';
import { chartSvg, readChartData } from '../src/sheets/chart';
const grid = [['Miesiąc', 'Sprzedaż', 'Koszt'], ['Sty', 10, 4], ['Lut', 25, 8], ['Mar', 15, 6]];
const get = (r: number, c: number) => grid[r]?.[c] ?? null;
describe('wykresy', () => {
  it('czyta kategorie, nagłówki i serie', () => {
    const d = readChartData(get, { r1: 0, c1: 0, r2: 3, c2: 2 });
    expect(d.cats).toEqual(['Sty', 'Lut', 'Mar']);
    expect(d.series.map((s) => s.name)).toEqual(['Sprzedaż', 'Koszt']);
    expect(d.series[0].vals).toEqual([10, 25, 15]);
  });
  it('rysuje wszystkie typy', () => {
    const d = readChartData(get, { r1: 0, c1: 0, r2: 3, c2: 2 });
    for (const t of ['column', 'line', 'pie'] as const) { const s = chartSvg({ type: t, title: 'T' }, d, 400, 260); expect(s.startsWith('<svg')).toBe(true); expect(s).toContain('Sty'); }
    expect(chartSvg({ type: 'column', title: '' }, { cats: [], series: [] }, 300, 200)).toContain('Brak danych');
  });
});
