import { describe, it, expect } from 'vitest';
import { parseRanges, countPdfPages } from '../src/printing';

describe('drukowanie', () => {
  it('czyta zakresy stron', () => {
    expect(parseRanges('1-3, 5', 9)).toEqual([{ from: 0, to: 2 }, { from: 4, to: 4 }]);
    expect(parseRanges('7-20', 9)).toEqual([{ from: 6, to: 8 }]);
    for (const bad of ['', 'abc', '3-1', '0', '12']) expect(parseRanges(bad, 9)).toBeNull();
  });
  it('liczy strony PDF', () => {
    expect(countPdfPages(new TextEncoder().encode('<< /Type /Pages /Count 2 >> << /Type /Page >> <</Type/Page/Parent 1 0 R>>'))).toBe(2);
  });
});
