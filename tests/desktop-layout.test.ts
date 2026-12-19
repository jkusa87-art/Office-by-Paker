import { it, expect } from 'vitest';
import { legacyColumnEnds, mountPrintLayout, printSections } from '../src/writer/pagination';
import { slidePrintSize } from '../src/slides/printSize';
import { readyForPrint } from '../src/printing';

it('balances older browsers at paragraph boundaries and respects headings and explicit breaks', () => {
  const block = (height:number,keep=false,span=false) => ({height,keep,span});
  expect(legacyColumnEnds([block(170),block(15,true),block(30),block(0,false,true),block(170)],200)).toEqual([0]);
});

it('prints the cover and custom sections outside the main columns', () => {
  const doc = document.createElement('div');
  doc.style.columnCount = '3';
  doc.innerHTML = '<h1>T</h1><div data-page-break data-title></div><p>A</p><div data-columns data-count="2">B</div><p>C</p>';
  const copy = printSections(doc);
  expect(copy.children).toHaveLength(2);
  expect(copy.children[0].firstElementChild?.tagName).toBe('H1');
  expect(copy.querySelector('p')?.parentElement?.style.columnCount).toBe('3');
  expect(copy.querySelector('[data-columns]')?.parentElement?.tagName).toBe('SECTION');
  expect(copy.textContent).toBe('TABC');
});

it('repeated print previews leave the editable document untouched', () => {
  const doc = document.body.appendChild(document.createElement('div'));
  doc.innerHTML = '<p>A</p><div data-page-break></div><p>B</p>';
  const original = doc.innerHTML;
  const clear = mountPrintLayout(doc);
  try {
    window.dispatchEvent(new Event('beforeprint'));
    window.dispatchEvent(new Event('beforeprint'));
    expect(document.querySelectorAll('.print-sections')).toHaveLength(1);
    window.dispatchEvent(new Event('afterprint'));
    expect(document.querySelector('.print-sections')).toBeNull();
    expect(doc.innerHTML).toBe(original);
    expect(doc.classList.contains('printing-source')).toBe(false);
  } finally { clear(); doc.remove(); }
});

it('fits tall slides to A4 and exports the original PDF size', () => {
  const portrait = slidePrintSize(540,720,false);
  expect(portrait.height).toBeLessThanOrEqual(194 * 96 / 25.4);
  expect(portrait.width/portrait.height).toBeCloseTo(0.75);
  expect(slidePrintSize(720,540,true)).toMatchObject({width:960,height:720});
});

it('waits for images and tolerates a broken image', async () => {
  const sheet = document.body.appendChild(document.createElement('div'));
  sheet.id = 'sheet';
  const img = sheet.appendChild(document.createElement('img'));
  let called = false;
  img.decode = async () => { called = true; throw Error('missing'); };
  try { await readyForPrint(); expect(called).toBe(true); } finally { sheet.remove(); }
});
