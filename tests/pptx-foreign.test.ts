import { it, expect } from 'vitest';
import { readFileSync } from 'node:fs';
import { importPptx } from '../src/slides/pptx';

it('PPTX z PowerPointa/python-pptx: wykres i wyrównanie symboli zastępczych', async () => {
  const d: any = await importPptx(readFileSync('tests/fixtures/foreign-chart.pptx') as any);
  const ch = d.slides[2].els.find((e: any) => e.type === 'chart');
  expect(ch?.ch.type).toBe('column');
  expect(ch.ch.cats).toEqual(['A', 'B', 'C']);
  expect(ch.ch.series[0]).toEqual({ name: 'Sprzedaż', vals: [1, 3, 2] });
  const title = d.slides[0].els.find((e: any) => e.paras?.[0]?.runs?.[0]?.t === 'Tytuł prezentacji');
  expect(title.paras[0].align).toBe('center');
});

it('kolor tekstu z stylu kształtu (fontRef lt1 = biały)', async () => {
  const d: any = await importPptx(readFileSync('tests/fixtures/shape-style.pptx') as any);
  const sh = d.slides[0].els.find((e: any) => e.paras?.[0]?.runs?.[0]?.t === 'Prostokąt');
  expect(sh.paras[0].runs[0].color).toBe('#ffffff');
});
