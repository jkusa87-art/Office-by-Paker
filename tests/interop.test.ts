import { it, expect } from 'vitest';
import { Editor } from '@tiptap/core';
import { existsSync, readFileSync } from 'node:fs';
import { createExtensions } from '../src/writer/extensions';
import { importDocx } from '../src/io/docx-import';
import { importOdt } from '../src/io/odt-import';

// Pliki zapisane przez LibreOffice (generowane skryptem w /tmp/obp/lo/conv); pomijane, gdy brak.
const docx = '/tmp/obp/lo/conv/from_odt.docx';
const odt = '/tmp/obp/lo/conv/from_docx.odt';
const text = (html: string) => new Editor({ extensions: createExtensions(), content: html }).getText({ blockSeparator: '\n' });

it.runIf(existsSync(docx))('importuje DOCX zapisany przez LibreOffice', async () => {
  const { html } = await importDocx(readFileSync(docx));
  const t = text(html);
  expect(t).toContain('Tytuł dokumentu');
  expect(t).toContain('ąęółśżźćń');
  expect(html).toContain('<table');
  expect(html).toContain('colspan="2"');
  expect(html).toContain('<img');
  expect(html).toContain('text-align:center');
  expect(html).toContain('<ul>');
  expect(html).toContain('<ol>');
});

it.runIf(existsSync(odt))('importuje ODT zapisany przez LibreOffice', async () => {
  const { html } = await importOdt(readFileSync(odt));
  const t = text(html);
  expect(t).toContain('Tytuł dokumentu');
  expect(html).toContain('<table');
  expect(html).toContain('colspan="2"');
  expect(html).toContain('<img');
  expect(html).toContain('text-align:center');
  expect(html).toContain('<ul>');
  expect(html).toContain('<ol>');
  expect(html).toContain('<blockquote>');
});
