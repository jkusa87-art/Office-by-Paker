import { expect } from 'vitest';
import { approximatedSlides, importPptx } from '../src/slides/pptx';
/** Uszkodzony obiekt nie blokuje pliku, ale nie znika po cichu: zostaje w oryginale, a slajd trafia do ostrzeżenia. */
export async function expectKept(file: Uint8Array) {
  const deck = await importPptx(file), kept = deck.slides[0].els.filter((e) => e.raw);
  expect(kept).toHaveLength(1);
  expect(deck.keep?.[kept[0].raw!]?.xml).toBeTruthy();
  expect(approximatedSlides.get(deck)).toEqual([1]);
}
