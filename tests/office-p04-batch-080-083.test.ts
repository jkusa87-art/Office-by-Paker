import {it,expect,vi} from 'vitest';
import {Editor} from '@tiptap/core';
import {createExtensions} from '../src/writer/extensions';
import {changeCase,mountOutline} from '../src/writer/everyday';
import {insertRef,listBookmarks,refTargets} from '../src/writer/fields';
import {exportDocx} from '../src/io/docx-export';
import {importDocx} from '../src/io/docx-import';
import {exportOdt} from '../src/io/odt-export';
import {importOdt} from '../src/io/odt-import';

const make=(content:string)=>new Editor({extensions:createExtensions(),content});
it('P04-080 title and sentence case keep context and formatting across expanding Unicode letters',async()=>{
 const ed=make('<p>ß<strong>TRA</strong>ße. <em>ß</em>ATZ</p>');
 try{
  ed.commands.selectAll();changeCase(ed,'sentence');
  expect(ed.state.doc.textContent).toBe('SStraße. SSatz');
  expect(ed.getHTML()).toContain('<strong>tra</strong>');
  expect(ed.getHTML()).toContain('<em>SS</em>');
  ed.commands.undo();expect(ed.state.doc.textContent).toBe('ßTRAße. ßATZ');
  ed.commands.redo();expect(ed.state.doc.textContent).toBe('SStraße. SSatz');
  for(const [save,load] of [[exportDocx,importDocx],[exportOdt,importOdt]] as const){
    const copy=make((await load(await save(ed.getJSON(),'Case'))).html);
    expect(copy.state.doc.textContent).toBe('SStraße. SSatz');expect(copy.getHTML()).toContain('<strong>tra</strong>');copy.destroy();
  }
 }finally{ed.destroy();}
});
it('P04-081 change case at a caret covers astral letters and decomposed accents as one word',()=>{
 const ed=make('<p>𐐨abc e\u0301lan</p>');
 try{
  ed.commands.setTextSelection(3);changeCase(ed,'upper');
  expect(ed.state.doc.textContent).toBe('𐐀ABC e\u0301lan');
  ed.commands.setTextSelection(9);changeCase(ed,'upper');
  expect(ed.state.doc.textContent).toBe('𐐀ABC E\u0301LAN');
 }finally{ed.destroy();}
});
it('P04-082 a stale outline position is refreshed instead of navigating to the wrong text',()=>{
 const ed=make('<h1>Heading</h1><p>Body</p>');
 const host=document.body.appendChild(document.createElement('div'));
 try{
  const outline=mountOutline(ed,host,vi.fn());outline.set(true);
  const old=host.querySelector<HTMLButtonElement>('[data-pos]')!;
  ed.commands.insertContentAt(0,{type:'paragraph',content:[{type:'text',text:'New paragraph'}]});
  ed.commands.setTextSelection(ed.state.doc.content.size-1);
  const before=ed.state.selection.from;
  old.click();
  expect(ed.state.selection.from).toBe(before);
  expect(host.querySelector('[data-pos]')?.getAttribute('data-pos')).not.toBe(old.getAttribute('data-pos'));
 }finally{ed.destroy();host.remove();}
});
it('P04-083 implicit reference bookmark and reference share one undo and redo step',()=>{
 const ed=make('<h1>Heading</h1><p>Separate paragraph</p>');
 try{
  ed.commands.setTextSelection(ed.state.doc.content.size-1);
  insertRef(ed,refTargets(ed.state.doc).find(t=>t.kind==='heading')!);
  expect(listBookmarks(ed.state.doc)).toHaveLength(1);
  expect(ed.getHTML()).toContain('data-xref');
  ed.commands.undo();
  expect(ed.getHTML()).not.toContain('data-xref');
  expect(listBookmarks(ed.state.doc)).toHaveLength(0);
  ed.commands.redo();
  expect(ed.getHTML()).toContain('data-xref');
  expect(listBookmarks(ed.state.doc)).toHaveLength(1);
 }finally{ed.destroy();}
});
