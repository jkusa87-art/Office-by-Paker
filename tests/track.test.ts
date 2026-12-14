import { describe, it, expect } from 'vitest';
import { Editor } from '@tiptap/core';
import { createExtensions } from '../src/writer/extensions';
import { listChanges, resolveChanges } from '../src/writer/track';
import { exportDocx } from '../src/io/docx-export';
import { importDocx } from '../src/io/docx-import';

const mk = (html: string) => { const el = document.createElement('div'); document.body.appendChild(el); return new Editor({ element: el, extensions: createExtensions(), content: html }); };
const press = (ed: Editor, key: string) => { const ev = new KeyboardEvent('keydown', { key, bubbles: true, cancelable: true }); ed.view.someProp('handleKeyDown', (f: any) => f(ed.view, ev)); };

describe('śledzenie zmian', () => {
  it('wstawianie i usuwanie są rejestrowane; akceptacja/odrzucenie', () => {
    const ed = mk('<p>Ala ma kota</p>'); const st = (ed.storage as any).trackChanges; st.enabled = true; st.author = 'Jan';
    // usuń „kota” (Backspace od końca ×4)
    ed.commands.setTextSelection(12); for (let i = 0; i < 4; i++) press(ed, 'Backspace');
    ed.commands.insertContentAt(ed.state.doc.content.size - 1, 'psa');
    const ch = listChanges(ed.state.doc);
    expect(ch.some((c) => c.kind === 'del' && c.text === 'kota')).toBe(true);
    expect(ch.some((c) => c.kind === 'ins' && c.text === 'psa' && c.author === 'Jan')).toBe(true);
    expect(ed.getText()).toContain('Ala ma kotapsa');
    // DOCX w obie strony
    return exportDocx(ed.getJSON() as any, 't').then(async (b) => {
      (await import('node:fs')).writeFileSync('/tmp/obp/track.docx', b);
      const r = await importDocx(b);
      expect(r.html).toContain('data-del'); expect(r.html).toContain('data-ins'); expect(r.html).toContain('data-author="Jan"');
      const ed2 = mk(r.html); const c2 = listChanges(ed2.state.doc);
      expect(c2.map((c) => c.kind + ':' + c.text).sort()).toEqual(['del:kota', 'ins:psa']);
      resolveChanges(ed2, null, true); expect(ed2.getText()).toBe('Ala ma psa'); expect(listChanges(ed2.state.doc)).toHaveLength(0);
      resolveChanges(ed, null, false); expect(ed.getText()).toBe('Ala ma kota');
    });
  });
  it('wpisanie nad zaznaczeniem zachowuje stary tekst jako usunięty', () => {
    const ed = mk('<p>abc def</p>'); const st = (ed.storage as any).trackChanges; st.enabled = true;
    ed.commands.setTextSelection({ from: 1, to: 4 });
    ed.view.someProp('handleTextInput', (f: any) => f(ed.view, 1, 4, 'X'));
    const ch = listChanges(ed.state.doc);
    expect(ch.find((c) => c.kind === 'del')?.text).toBe('abc'); expect(ch.find((c) => c.kind === 'ins')?.text).toBe('X');
  });
});

import { exportOdt } from '../src/io/odt-export';
import { importOdt } from '../src/io/odt-import';
describe('zmiany śledzone w ODT', () => {
  it('round trip', async () => {
    const m = (t: string, id: string) => ({ type: t, attrs: { id, author: 'Jan', date: '2026-12-14T10:00:00' } });
    const doc = { type: 'doc', content: [{ type: 'paragraph', content: [
      { type: 'text', text: 'Ala ' }, { type: 'text', text: 'ma ', marks: [m('insertion', 'a1')] }, { type: 'text', text: 'kota', marks: [m('deletion', 'd1')] }, { type: 'text', text: ' psa.' }] }] };
    const bytes = await exportOdt(doc as never, 'T');
    const { html } = await importOdt(bytes);
    expect(html).toMatch(/<span data-ins[^>]*data-author="Jan"[^>]*>ma <\/span>/);
    expect(html).toMatch(/<span data-del[^>]*>kota<\/span>/);
  });
});
