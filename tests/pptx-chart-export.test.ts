import { it, expect } from 'vitest';
import { writeFileSync } from 'node:fs';
import JSZip from 'jszip';
import { newDeck, blankSlide, newId } from '../src/slides/model';
import { exportPptx, importPptx } from '../src/slides/pptx';

it('wykres prezentacji eksportuje się jako edytowalny wykres z osadzonym arkuszem', async () => {
  const d = newDeck(); d.slides = [blankSlide()];
  const ch = { type: 'column' as const, title: 'Sprzedaż', cats: ['Q1', 'Q2', 'Q3'], series: [{ name: 'A', vals: [3, 5, 2] }, { name: 'B', vals: [1, 4, 6] }] };
  d.slides[0].els.push({ id: newId(), type: 'chart', alt: 'Porównanie A & B', x: 60, y: 60, w: 520, h: 300, ch });
  const bytes = await exportPptx(d); writeFileSync('/tmp/w/chart-edit.pptx', bytes);
  const z = await JSZip.loadAsync(bytes);
  expect(z.file('ppt/charts/chart1.xml')).toBeTruthy();
  expect(z.file('ppt/embeddings/Microsoft_Excel_Sheet1.xlsx')).toBeTruthy();
  const back = await importPptx(bytes as any);
  expect(back.slides[0].els.find(e => e.ch)?.alt).toBe('Porównanie A & B');
  const got = back.slides[0].els.find((e: any) => e.ch)!.ch!;
  expect(got.type).toBe('column'); expect(got.title).toBe('Sprzedaż');
  expect(got.cats).toEqual(['Q1', 'Q2', 'Q3']);
  expect(got.series).toEqual(ch.series);
});
