import {it,expect} from 'vitest';
import {Editor} from '@tiptap/core';
import {TextSelection} from '@tiptap/pm/state';
import {createExtensions} from '../src/writer/extensions';
import {moveBlock} from '../src/writer/everyday';
import {makeRegex} from '../src/findbar';
import {eqPlain,eqHtml,parseEq} from '../src/writer/equation';

it('P02-037 whole-word search treats a manual newline as a boundary',()=>{
 const opts={matchCase:true,whole:true};
 expect(makeRegex('kot',opts)!.exec('a\nkot')?.index).toBe(2);
 expect(makeRegex('kot',opts)!.exec('𐐀kot')).toBeNull();
 expect(makeRegex('kot',opts)!.exec('🐈kot')?.index).toBe(2);
});
it('P02-038 preserves unfinished equations and text after unmatched parentheses',()=>{
 expect(eqPlain('a)+b')).toBe('a)+b');
 expect(eqPlain('(a+b')).toBe('(a+b');
 expect(eqPlain('sqrt(x')).toBe('sqrt(x');
 expect(eqPlain('a/(bc)')).toBe('a/bc');
 expect(eqPlain('constructor')).toBe('constructor');
 expect(eqPlain('toString')).toBe('toString');
 expect(eqHtml(parseEq('constructor'))).toContain('<i>c</i>');
});
it('P02-039 keeps deeply nested or long equations as editable literal text',()=>{
 for(const src of ['('.repeat(5000)+'x'+')'.repeat(5000),'('.repeat(65)+'x'+')'.repeat(65),'x'+ '^2'.repeat(257)]){
  expect(eqPlain(src)).toBe(src);
  expect(eqHtml(parseEq(src))).toBe(src);
 }
 expect(eqHtml(parseEq('x^2'))).toContain('<sup>');
 expect(eqPlain('alpha<=pi')).toBe('α≤π');
});
it('P02-040 moving paragraphs preserves backward selections, and refuses cross-parent selections',()=>{
 const ed=new Editor({extensions:createExtensions(),content:'<p>abc</p><p>def</p><p>ghi</p>'});
 try{
  ed.view.dispatch(ed.state.tr.setSelection(TextSelection.create(ed.state.doc,8,7)));
  expect(moveBlock(ed,-1)).toBe(true);
  expect(ed.state.doc.firstChild?.textContent).toBe('def');
  expect(ed.state.selection.anchor).toBe(3);
  expect(ed.state.selection.head).toBe(2);
  expect(moveBlock(ed,1)).toBe(true);
  expect(ed.state.selection.anchor).toBe(8);
  expect(ed.state.selection.head).toBe(7);
  ed.commands.setContent('<p>A</p><blockquote><p>B</p><p>C</p></blockquote><p>D</p>');
  let a=0,b=0;
  ed.state.doc.descendants((node,pos)=>{if(node.isText&&node.text==='B')a=pos;if(node.isText&&node.text==='D')b=pos;});
  ed.view.dispatch(ed.state.tr.setSelection(TextSelection.create(ed.state.doc,a,b)));
  const before=ed.state.doc;
  expect(moveBlock(ed,1)).toBe(false);
  expect(ed.state.doc.eq(before)).toBe(true);
 }finally{ed.destroy();}
});
