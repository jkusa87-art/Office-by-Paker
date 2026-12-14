import { describe, it, expect } from 'vitest';
import JSZip from 'jszip';
import { exportXlsx, importXlsx } from '../src/sheets/xlsx';
import { newWorkbook } from '../src/sheets/model';
import { exportPptx, importPptx } from '../src/slides/pptx';
import { newDeck } from '../src/slides/model';
import { exportDocx } from '../src/io/docx-export';
import { importDocx } from '../src/io/docx-import';

// Pliki z makrami (XLSM/PPTM/DOCM) to ten sam pakiet z innym typem zawartości i opcjonalnym vbaProject.bin.
async function asMacro(bytes: Uint8Array, from: string, to: string): Promise<Uint8Array> {
  const z = await JSZip.loadAsync(bytes);
  const ct = await z.file('[Content_Types].xml')!.async('string');
  expect(ct).toContain(from);
  z.file('[Content_Types].xml', ct.replace(from, to).replace('</Types>', '<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/></Types>'));
  z.file(from.includes('sheet') ? 'xl/vbaProject.bin' : from.includes('presentation') ? 'ppt/vbaProject.bin' : 'word/vbaProject.bin', new Uint8Array([1, 2, 3]));
  return z.generateAsync({ type: 'uint8array' });
}

describe('pliki z makrami', () => {
  it('XLSM', async () => {
    const wb = newWorkbook(); wb.sheets[0].cells['0,0'] = { v: 'Makro' };
    const out = await importXlsx(await asMacro(await exportXlsx(wb), 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml', 'application/vnd.ms-excel.sheet.macroEnabled.main+xml'));
    expect(out.sheets[0].cells['0,0'].v).toBe('Makro');
  });
  it('PPTM', async () => {
    const d = newDeck();
    const out = await importPptx(await asMacro(await exportPptx(d), 'application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml', 'application/vnd.ms-powerpoint.presentation.macroEnabled.main+xml'));
    expect(out.slides.length).toBe(1);
    expect(JSON.stringify(out.slides[0])).toContain('Tytuł prezentacji');
  });
  it('DOCM', async () => {
    const json = { type: 'doc', content: [{ type: 'paragraph', content: [{ type: 'text', text: 'Treść z makrem' }] }] };
    const out = await importDocx(await asMacro(await exportDocx(json as never), 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml', 'application/vnd.ms-word.document.macroEnabled.main+xml'));
    expect(out.html).toContain('Treść z makrem');
  });
});
