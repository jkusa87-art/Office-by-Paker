import { describe, it, expect } from 'vitest';
import { parseEq, eqHtml, eqPlain, ommlToLinear } from '../src/writer/equation';

describe('równania', () => {
  it('ułamek, potęga, pierwiastek', () => {
    const h = eqHtml(parseEq('(a+b)/c + x^2 + sqrt(y)'));
    expect(h).toContain('eq-f'); expect(h).toContain('<sup>'); expect(h).toContain('eq-r');
    expect(h).not.toContain('(<i>a'); // nawiasy licznika zdjęte
  });
  it('litery greckie i operatory', () => { expect(eqPlain('alpha<=pi')).toBe('α≤π'); });
  it('OMML -> zapis liniowy', () => {
    const x = '<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:f><m:num><m:r><m:t>a</m:t></m:r></m:num><m:den><m:r><m:t>bc</m:t></m:r></m:den></m:f><m:sSup><m:e><m:r><m:t>x</m:t></m:r></m:e><m:sup><m:r><m:t>2</m:t></m:r></m:sup></m:sSup></m:oMath>';
    const el = new DOMParser().parseFromString(x, 'application/xml').documentElement;
    expect(ommlToLinear(el)).toBe('a/(bc)x^2');
  });
});

import { Editor } from '@tiptap/core';
import { writeFileSync } from 'node:fs';
import { createExtensions } from '../src/writer/extensions';
import { defaultPage } from '../src/io/page';
import { exportDocx } from '../src/io/docx-export';
import { importDocx } from '../src/io/docx-import';
describe('równania w DOCX', () => {
  it('zapis jako OMML i odczyt', async () => {
    const ed = new Editor({ extensions: createExtensions(), content: '<p>Wzór: <span data-eq="(a+b)/c + x^2"></span> koniec</p>' });
    const bytes = await exportDocx(ed.getJSON() as any, 'T', defaultPage());
    writeFileSync('/tmp/w/eq.docx', bytes);
    const back: any = await importDocx(bytes as any);
    const ed2 = new Editor({ extensions: createExtensions(), content: typeof back === 'string' ? back : back.html ?? back });
    const src: string[] = []; ed2.state.doc.descendants((n) => { if (n.type.name === 'equation') src.push(n.attrs.src); });
    expect(src.length).toBe(1);
    expect(eqPlain(src[0])).toBe(eqPlain('(a+b)/c + x^2'));
  });
});
