import { it, expect } from 'vitest';
import { Editor } from '@tiptap/core';
import { NodeSelection } from '@tiptap/pm/state';
import { createExtensions } from '../src/writer/extensions';
import { moveImage } from '../src/writer/ctxmenu';

const PX = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==';
const order = (ed: Editor) => ed.getJSON().content!.map((n: any) => (n.content?.some((c: any) => c.type === 'image') ? 'IMG' : n.content?.[0]?.text));

it('obraz sam w akapicie przesuwa się o blok w górę i w dół', () => {
  const ed = new Editor({ extensions: createExtensions(), content: `<p>A</p><p><img src="${PX}"></p><p>B</p>` });
  let pos = -1; ed.state.doc.descendants((n, p) => { if (n.type.name === 'image') pos = p; });
  ed.view.dispatch(ed.state.tr.setSelection(NodeSelection.create(ed.state.doc, pos)));
  expect(moveImage(ed, -1)).toBe(true); expect(order(ed)).toEqual(['IMG', 'A', 'B']);
  expect(moveImage(ed, -1)).toBe(false);
  expect(moveImage(ed, 1)).toBe(true); expect(moveImage(ed, 1)).toBe(true); expect(order(ed)).toEqual(['A', 'B', 'IMG']);
  expect(moveImage(ed, 1)).toBe(false);
});

it('obraz w środku tekstu przechodzi do sąsiedniego akapitu', () => {
  const ed = new Editor({ extensions: createExtensions(), content: `<p>A</p><p>x<img src="${PX}">y</p>` });
  let pos = -1; ed.state.doc.descendants((n, p) => { if (n.type.name === 'image') pos = p; });
  ed.view.dispatch(ed.state.tr.setSelection(NodeSelection.create(ed.state.doc, pos)));
  expect(moveImage(ed, -1)).toBe(true);
  const j = ed.getJSON().content!;
  expect(j[0].content!.some((c: any) => c.type === 'image')).toBe(true);
  expect(j[1].content!.map((c: any) => c.text).join('')).toBe('xy');
});
