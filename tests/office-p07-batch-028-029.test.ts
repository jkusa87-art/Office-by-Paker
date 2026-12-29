import { it, expect } from 'vitest';
import { Editor } from '@tiptap/core';
import { NodeSelection } from '@tiptap/pm/state';
import { createExtensions } from '../src/writer/extensions';
import { captureImageTarget, applyImageAttrs, moveImage } from '../src/writer/ctxmenu';

const PX = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==';
function select(ed: Editor, i = 0) {
  const positions: number[] = [];
  ed.state.doc.descendants((node, pos) => { if (node.type.name === 'image') positions.push(pos); });
  ed.view.dispatch(ed.state.tr.setSelection(NodeSelection.create(ed.state.doc, positions[i])));
}
it('P07-028 delayed image attributes cannot overwrite another selection or a newer document revision', () => {
  const ed = new Editor({extensions:createExtensions(),content:`<p><img src="${PX}" alt="first"></p><p><img src="${PX}" alt="second"></p>`});
  try {
    select(ed); const target = captureImageTarget(ed)!;
    select(ed,1); const before = ed.getJSON();
    expect(applyImageAttrs(ed,target,{alt:'late'})).toBe(false);
    expect(ed.getJSON()).toEqual(before);
    select(ed); const old = captureImageTarget(ed)!;
    expect(applyImageAttrs(ed,old,{alt:'new'})).toBe(true);
    expect((ed.state.selection as NodeSelection).node.attrs.alt).toBe('new');
    expect(applyImageAttrs(ed,old,{alt:'late'})).toBe(false);
    const now = captureImageTarget(ed)!;
    ed.setEditable(false);
    expect(applyImageAttrs(ed,now,{alt:'late'})).toBe(false);
    expect((ed.state.selection as NodeSelection).node.attrs.alt).toBe('new');
    ed.setEditable(true); expect(ed.commands.undo()).toBe(true);
    expect(ed.getJSON()).toEqual(before);
  } finally { ed.destroy(); }
});
it('P07-029 image movement rejects incompatible destination and read-only state without deleting content', () => {
  const ed = new Editor({extensions:createExtensions(),content:`<pre><code>literal</code></pre><p>left<img src="${PX}">right</p><p>end</p>`});
  try {
    select(ed); const before = ed.getJSON();
    expect(moveImage(ed,-1)).toBe(false); expect(ed.getJSON()).toEqual(before);
    ed.setEditable(false); expect(moveImage(ed,1)).toBe(false); expect(ed.getJSON()).toEqual(before);
    ed.setEditable(true); expect(moveImage(ed,1)).toBe(true);
    expect(ed.getJSON().content![1].content!.map(n=>'text' in n?n.text:'').join('')).toBe('leftright');
    expect(ed.getJSON().content![2].content![0].type).toBe('image');
    expect(ed.commands.undo()).toBe(true); expect(ed.getJSON()).toEqual(before);
  } finally { ed.destroy(); }
});
