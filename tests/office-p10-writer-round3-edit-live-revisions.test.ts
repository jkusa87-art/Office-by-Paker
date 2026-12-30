import {it,expect,vi} from 'vitest';
import {Editor} from '@tiptap/core';
import {createExtensions} from '../src/writer/extensions';
import {changeCase,mountFormatPainter} from '../src/writer/everyday';
import {listChanges,resolveChanges} from '../src/writer/track';
it('case conversion edits only current text and leaves a retained deletion recoverable',()=>{
 const ed=new Editor({extensions:createExtensions(),content:'<p>live<span data-del data-id="r" data-author="Ewa">old</span>text</p>'});
 try{
  ed.commands.selectAll();expect(changeCase(ed,'upper')).toBe(true);
  expect(ed.getText()).toBe('LIVEoldTEXT');expect(listChanges(ed.state.doc).map(c=>c.text)).toEqual(['old']);
  resolveChanges(ed,null,false);expect(ed.getText()).toBe('LIVEoldTEXT');
 }finally{ed.destroy();}
});
it('format painter applies bold to live text but keeps historical deletion formatting',()=>{
 vi.useFakeTimers();const btn=document.body.appendChild(document.createElement('button'));
 const root=document.body.appendChild(document.createElement('div'));
 const ed=new Editor({element:root,extensions:createExtensions(),content:'<p><strong>A</strong></p><p><span data-del data-id="r" data-author="Ewa"><em>old</em></span>new</p>'});
 try{
  ed.commands.setTextSelection(1);const painter=mountFormatPainter(ed,btn,()=>{});painter.toggle();
  ed.commands.setTextSelection({from:4,to:10});ed.view.dom.dispatchEvent(new MouseEvent('mouseup',{bubbles:true}));vi.runOnlyPendingTimers();
  const marks=new Map<string,string[]>();ed.state.doc.descendants(n=>{if(n.isText)marks.set(n.text!,n.marks.map(m=>m.type.name));});
  expect(marks.get('old')).toEqual(expect.arrayContaining(['deletion','italic']));expect(marks.get('old')).not.toContain('bold');
  expect(marks.get('new')).toContain('bold');resolveChanges(ed,null,false);expect(ed.getHTML()).toContain('<em>old</em>');
 }finally{ed.destroy();root.remove();btn.remove();vi.useRealTimers();}
});
