import { describe, it, expect } from 'vitest';
import { Editor } from '@tiptap/core';
import JSZip from 'jszip';
import { writeFileSync, mkdirSync } from 'node:fs';
import { createExtensions } from '../src/writer/extensions';
import { MISSING, addBookmark, insertCaption, insertRef, listBookmarks, refTargets, removeBookmark } from '../src/writer/fields';
import { exportDocx } from '../src/io/docx-export';
import { importDocx } from '../src/io/docx-import';
import { exportOdt } from '../src/io/odt-export';
import { importOdt } from '../src/io/odt-import';

// jak w aplikacji: treść trafia przez setContent, więc pola od razu się przeliczają
const make = (content: string) => { const e = new Editor({ extensions: createExtensions() }); e.commands.setContent(content, { emitUpdate: true }); return e; };
const text = (e: Editor) => e.getText({ blockSeparator: '\n' });
const count = (e: Editor, type: string) => { let n = 0; e.state.doc.descendants((x) => { if (x.type.name === type) n++; }); return n; };

function sample(): Editor {
  const ed = make('<h1>Wstęp</h1><p>Zobacz </p><p>obraz</p><p><em>inny</em> ważny fragment</p>');
  ed.commands.setTextSelection(ed.state.doc.content.size - 1);
  insertCaption(ed, 'Rysunek'); ed.commands.insertContent('kot');
  insertCaption(ed, 'Tabela'); ed.commands.insertContent('dane');
  insertCaption(ed, 'Rysunek'); ed.commands.insertContent('pies');
  const cursor = () => { let at = 0; ed.state.doc.descendants((n, p) => { if (n.isTextblock && n.textContent.startsWith('Zobacz')) at = p + n.nodeSize - 1; }); ed.commands.setTextSelection(at); };
  for (const title of ['Rysunek 2', 'Wstęp']) { cursor(); insertRef(ed, refTargets(ed.state.doc).find((t) => t.title === title)!); }
  return ed;
}

describe('podpisy, zakładki i odsyłacze', () => {
  it('numeruje osobno każdą etykietę i aktualizuje odsyłacze', () => {
    const ed = sample();
    expect(text(ed)).toContain('Rysunek 1: kot\nTabela 1: dane\nRysunek 2: pies');
    expect(text(ed)).toContain('ZobaczRysunek 2Wstęp');
    // nowy rysunek przed pozostałymi przesuwa numery i odsyłacz
    ed.commands.setTextSelection(2);
    insertCaption(ed, 'Rysunek');
    expect(text(ed)).toContain('Rysunek 3: pies');
    expect(text(ed)).toContain('ZobaczRysunek 3Wstęp');
    ed.commands.setTextSelection(3);
    ed.commands.insertContent('!');
    expect(text(ed)).toContain('ZobaczRysunek 3Ws!tęp');
  });

  it('usunięta zakładka daje komunikat o błędzie', () => {
    const ed = sample();
    removeBookmark(ed, listBookmarks(ed.state.doc)[0]!.name);
    expect(text(ed)).toContain(MISSING);
  });

  it('przeliczanie pól nie tworzy śledzonych zmian', () => {
    const ed = sample();
    (ed.storage as any).trackChanges.enabled = true;
    ed.commands.setTextSelection(2);
    insertCaption(ed, 'Rysunek');
    const marked: string[] = [];
    ed.state.doc.descendants((n) => { if (n.marks.some((m) => m.type.name === 'insertion')) marked.push(n.type.name === 'seqField' ? `#${n.attrs.n}` : n.textContent); });
    expect(marked).toEqual(['Rysunek ', '#1', ': ']);
  });

  for (const [fmt, exp, imp] of [['docx', exportDocx, importDocx], ['odt', exportOdt, importOdt]] as const) {
    it(`${fmt}: pola i zakładki przeżywają zapis`, async () => {
      const ed = sample();
      addBookmark(ed, 'Ważne', 1, 4);
      const bytes = await exp(ed.getJSON() as any, 'Test');
      mkdirSync('/tmp/obp', { recursive: true });
      writeFileSync(`/tmp/obp/fields.${fmt}`, bytes);
      const ed2 = make((await imp(bytes)).html);
      expect(text(ed2)).toBe(text(ed));
      expect(count(ed2, 'seqField')).toBe(3);
      expect(count(ed2, 'xref')).toBe(2);
      const bms = (e: Editor) => listBookmarks(e.state.doc).map((b) => `${b.name}=${b.text}`).sort();
      expect(bms(ed2)).toEqual(bms(ed));
    });
  }

  it('DOCX: fldSimple i zakładka przez kilka akapitów', async () => {
    const zip = new JSZip();
    const r = (t: string) => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`;
    zip.file('word/document.xml', `<?xml version="1.0"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:bookmarkStart w:id="1" w:name="Dwa"/>${r('pierwszy')}</w:p><w:p>${r('drugi')}<w:bookmarkEnd w:id="1"/>${r(' po')}</w:p><w:p>${r('Rys. ')}<w:fldSimple w:instr=" SEQ Rysunek \\* ARABIC ">${r('7')}</w:fldSimple></w:p></w:body></w:document>`);
    const ed = make((await importDocx(await zip.generateAsync({ type: 'uint8array' }))).html);
    expect(listBookmarks(ed.state.doc)[0]).toMatchObject({ name: 'Dwa', text: 'pierwszy drugi' });
    expect(text(ed)).toContain('Rys. 1');
    const d = await exportDocx(ed.getJSON() as any);
    const xml = await (await JSZip.loadAsync(d)).file('word/document.xml')!.async('string');
    expect(xml.match(/w:bookmarkStart /g)).toHaveLength(1);
    expect(xml.match(/w:bookmarkEnd /g)).toHaveLength(1);
    expect(xml).not.toContain('');
  });
});

it('rozpoznaje pola rozdzielone formatowaniem w DOCX i ODT bez łączenia wierszy', async () => {
  const { findFields } = await import('../src/writer/formfields');
  const source = make('<p>Przed [wpi<strong>sz: imię</strong>] po [wpisz: adres]</p><p>[wpisz:<br>osobno]</p>');
  try {
    for (const [save, open] of [[exportDocx, importDocx], [exportOdt, importOdt]] as const) {
      const result = await open(await save(source.getJSON(), 'Pola'));
      const ed = make(result.html);
      try {
        const doc = ed.state.doc;
        const hits = findFields(doc);
        expect(hits.map(h => doc.textBetween(h.from, h.to))).toEqual(['[wpisz: imię]', '[wpisz: adres]']);
        ed.view.dispatch(ed.state.tr.insertText('Ewa', hits[0].from, hits[0].to));
        expect(text(ed)).toContain('Przed Ewa po [wpisz: adres]');
      } finally { ed.destroy(); }
    }
  } finally { source.destroy(); }
});
