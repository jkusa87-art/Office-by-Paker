import {expect,it} from 'vitest';
import {Editor} from '@tiptap/core';
import {createExtensions} from '../src/writer/extensions';
import {CYCLIC_REF,bookmarkName} from '../src/writer/fields';
import {fillFieldsDialog} from '../src/writer/formfields';

const make=()=>new Editor({extensions:createExtensions()});
it('P02-050 cyclic cross-references stabilize and acyclic chains use current source text',()=>{
 const ed=make();
 const bm=(name:string)=>[{type:'bookmark',attrs:{name}}];
 const xref=(target:string,owner?:string)=>({type:'xref',attrs:{target,text:'stale'},...(owner?{marks:bm(owner)}:{})});
 try{
  ed.commands.setContent({type:'doc',content:[
   {type:'paragraph',content:[{type:'text',text:'Self ',marks:bm('A')},xref('A','A')]},
   {type:'paragraph',content:[xref('C','B')]},
   {type:'paragraph',content:[xref('B','C')]},
   {type:'paragraph',content:[{type:'text',text:'Current',marks:bm('D')}]},
   {type:'paragraph',content:[xref('D','E')]},
   {type:'paragraph',content:[xref('E')]},
  ]});
  const values=()=>{const out:string[]=[];ed.state.doc.descendants(n=>{if(n.type.name==='xref')out.push(n.attrs.text);});return out;};
  expect(values()).toEqual([CYCLIC_REF,CYCLIC_REF,CYCLIC_REF,'Current','Current']);
  ed.commands.insertContentAt(ed.state.doc.content.size-1,'!');
  expect(values()).toEqual([CYCLIC_REF,CYCLIC_REF,CYCLIC_REF,'Current','Current']);
 }finally{ed.destroy();}
});
it('P02-051 bookmark names never truncate in the middle of a supplementary Unicode letter',()=>{
 const astral='\u{10400}';
 expect(bookmarkName('A'.repeat(39)+astral)).toBe('A'.repeat(39));
 expect(bookmarkName('A'.repeat(38)+astral)).toBe('A'.repeat(38)+astral);
 expect(bookmarkName('  123 Żółty tekst ')).toBe('Żółty_tekst');
});
it('P02-052 keyboard users can remain in and dismiss the fill-fields dialog',()=>{
 const ed=make();const root=document.body.appendChild(document.createElement('main'));
 try{
  ed.commands.setContent('<p>[wpisz: imię]</p>');
  fillFieldsDialog(root,ed,()=>{});
  const dialog=root.querySelector<HTMLElement>('[role="dialog"]')!;
  expect(dialog.getAttribute('aria-modal')).toBe('true');
  const input=dialog.querySelector<HTMLInputElement>('input')!;
  const last=dialog.querySelectorAll<HTMLButtonElement>('button')[1];
  expect(document.activeElement).toBe(input);
  input.dispatchEvent(new KeyboardEvent('keydown',{key:'Tab',shiftKey:true,bubbles:true,cancelable:true}));
  expect(document.activeElement).toBe(last);
  last.dispatchEvent(new KeyboardEvent('keydown',{key:'Tab',bubbles:true,cancelable:true}));
  expect(document.activeElement).toBe(input);
  input.dispatchEvent(new KeyboardEvent('keydown',{key:'Escape',bubbles:true,cancelable:true}));
  expect(root.querySelector('.fillfields')).toBeNull();
  expect(ed.state.doc.textContent).toBe('[wpisz: imię]');
 }finally{ed.destroy();root.remove();}
});
