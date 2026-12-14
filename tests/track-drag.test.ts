import { describe, it, expect } from 'vitest';
import { Editor } from '@tiptap/core';
import { CellSelection } from '@tiptap/pm/tables';
import { Slice } from '@tiptap/pm/model';
import { TextSelection } from '@tiptap/pm/state';
import JSZip from 'jszip';
import { writeFileSync, mkdirSync } from 'node:fs';
import { createExtensions } from '../src/writer/extensions';
import { listChanges, resolveChanges } from '../src/writer/track';
import { exportDocx } from '../src/io/docx-export';
import { importDocx } from '../src/io/docx-import';

(globalThis as any).ClipboardEvent ??= class extends Event {};
const mk = (html: string) => { const el = document.createElement('div'); document.body.appendChild(el); const e = new Editor({ element: el, extensions: createExtensions(), content: html }); const st = (e.storage as any).trackChanges; st.enabled = true; st.author = 'Jan'; return e; };
const TABLE = '<table><tbody><tr><td><p>a1</p></td><td><p>b1</p></td><td><p>c1</p></td></tr><tr><td><p>a2</p></td><td><p>b2</p></td><td><p>c2</p></td></tr></tbody></table><p>koniec</p>';
const cellPos = (ed: Editor, text: string) => { let at = -1; ed.state.doc.descendants((n, p) => { if (n.type.name === 'tableCell' && n.textContent === text) at = p; }); return at; };
const pick = (ed: Editor, a: string, b: string) => ed.view.dispatch(ed.state.tr.setSelection(CellSelection.create(ed.state.doc, cellPos(ed, a), cellPos(ed, b))));
const cells = (ed: Editor) => { const out: string[] = []; ed.state.doc.descendants((n) => { if (n.type.name === 'tableCell') out.push(n.textContent); }); return out; };
const changes = (ed: Editor) => listChanges(ed.state.doc).map((c) => `${c.kind}:${c.text}`).sort();
const press = (ed: Editor, key: string) => { const ev = new KeyboardEvent('keydown', { key, bubbles: true, cancelable: true }); ed.view.someProp('handleKeyDown', (f: any) => f(ed.view, ev)); };
/** Po akceptacji / odrzuceniu wszystkich zmian. */
const after = (ed: Editor, accept: boolean) => { resolveChanges(ed, null, accept); return cells(ed); };

describe('śledzenie zmian: komórki tabeli', () => {
  it('Delete na zaznaczonej kolumnie usuwa tylko jej komórki', () => {
    const ed = mk(TABLE); pick(ed, 'b1', 'b2'); press(ed, 'Delete');
    expect(cells(ed)).toEqual(['a1', 'b1', 'c1', 'a2', 'b2', 'c2']);
    expect(changes(ed)).toEqual(['del:b1b2']);
    expect(after(ed, true)).toEqual(['a1', '', 'c1', 'a2', '', 'c2']);
  });
  it('Delete na całej tabeli zostawia ją z usuniętą treścią', () => {
    const ed = mk(TABLE); pick(ed, 'a1', 'c2'); press(ed, 'Backspace');
    expect(cells(ed)).toHaveLength(6);
    expect(after(ed, false)).toEqual(['a1', 'b1', 'c1', 'a2', 'b2', 'c2']);
  });
  it('pisanie zastępuje treść komórek, odrzucenie przywraca', () => {
    for (const accept of [true, false]) {
      const ed = mk(TABLE); pick(ed, 'a1', 'b1');
      ed.view.someProp('handleTextInput', (f: any) => f(ed.view, ed.state.selection.from, ed.state.selection.to, 'X', () => ed.state.tr));
      expect(cells(ed)).toEqual(['a1X', 'b1', 'c1', 'a2', 'b2', 'c2']);
      expect(after(ed, accept)).toEqual(accept ? ['X', '', 'c1', 'a2', 'b2', 'c2'] : ['a1', 'b1', 'c1', 'a2', 'b2', 'c2']);
    }
  });
  it('wklejenie komórek na komórki', () => {
    for (const accept of [true, false]) {
      const ed = mk(TABLE);
      pick(ed, 'a1', 'b1'); const slice = ed.state.selection.content();
      pick(ed, 'b2', 'c2');
      ed.view.someProp('handlePaste', (f: any) => f(ed.view, new Event('paste'), slice));
      expect(cells(ed)).toEqual(['a1', 'b1', 'c1', 'a2', 'b2a1', 'c2b1']);
      expect(after(ed, accept)).toEqual(accept ? ['a1', 'b1', 'c1', 'a2', 'a1', 'b1'] : ['a1', 'b1', 'c1', 'a2', 'b2', 'c2']);
    }
  });
});

describe('śledzenie zmian: przeciąganie', () => {
  const drop = (ed: Editor, at: number) => {
    ed.view.posAtCoords = () => ({ pos: at, inside: -1 }) as any;
    const slice = ed.state.selection.content();
    ed.view.someProp('handleDrop', (f: any) => f(ed.view, new Event('drop', { cancelable: true }), slice, true));
  };
  for (const [name, from, to, at] of [['w przód', 1, 5, 17], ['w tył', 8, 12, 1]] as const) {
    it(`przeniesienie ${name}: stare miejsce usunięte, nowe wstawione`, () => {
      for (const accept of [true, false]) {
        const ed = mk('<p>Ala ma kota </p><p>i psa</p>');
        const orig = ed.getText({ blockSeparator: '|' });
        ed.view.dispatch(ed.state.tr.setSelection(TextSelection.create(ed.state.doc, from, to)));
        const moved = ed.state.doc.textBetween(from, to);
        drop(ed, at);
        expect(changes(ed)).toEqual([`del:${moved}`, `ins:${moved}`].sort());
        resolveChanges(ed, null, accept);
        const text = ed.getText({ blockSeparator: '|' });
        if (accept) { expect(text).not.toBe(orig); expect(text.replace(/\|/g, '')).toHaveLength(orig.length - 1); } else expect(text).toBe(orig);
      }
    });
  }
  it('upuszczenie na to samo miejsce nic nie zmienia', () => {
    const ed = mk('<p>Ala ma kota</p>');
    ed.view.dispatch(ed.state.tr.setSelection(TextSelection.create(ed.state.doc, 1, 5)));
    drop(ed, 3);
    expect(changes(ed)).toEqual([]);
  });
  it('przenoszony obraz i przeniesiony wynik zapisują się w DOCX jako w:del / w:ins', async () => {
    const png = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';
    const ed = mk(`<p>ab<img src="${png}">cd<sup data-footnote="x"></sup></p><p>ef</p>`);
    ed.view.dispatch(ed.state.tr.setSelection(TextSelection.create(ed.state.doc, 1, 7)));
    press(ed, 'Delete');
    const bytes = await exportDocx(ed.getJSON() as any, 'T');
    mkdirSync('/tmp/obp', { recursive: true }); writeFileSync('/tmp/obp/trackimg.docx', bytes);
    const xml = await (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string');
    expect(xml).toContain('<w:del ');
    expect(new DOMParser().parseFromString(xml, 'application/xml').getElementsByTagName('parsererror')).toHaveLength(0);
    const e2 = mk((await importDocx(bytes)).html);
    resolveChanges(e2, null, true);
    expect(JSON.stringify(e2.getJSON())).not.toContain('"image"');
    expect(e2.getText()).not.toContain('ab');
  });
});
