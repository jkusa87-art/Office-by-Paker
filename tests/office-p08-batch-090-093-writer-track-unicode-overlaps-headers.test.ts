import { expect, it } from 'vitest';
import { Editor } from '@tiptap/core';
import { createExtensions } from '../src/writer/extensions';
import { listChanges, resolveChanges } from '../src/writer/track';
import { fillFieldsDialog } from '../src/writer/formfields';

const make=(content:string)=>new Editor({extensions:createExtensions(),content});
const press=(ed:Editor,key:string)=>{const event=new KeyboardEvent('keydown',{key,bubbles:true,cancelable:true});ed.view.someProp('handleKeyDown',f=>f(ed.view,event));};

it('accepting or rejecting tracked changes cannot edit a read-only document',()=>{
  const ed=make('<p>A<span data-ins data-id="i">B</span><span data-del data-id="d">C</span></p>');
  try{
    expect(listChanges(ed.state.doc)).toHaveLength(2);
    ed.setEditable(false);
    const before=ed.getJSON();
    resolveChanges(ed,null,true);
    resolveChanges(ed,null,false);
    expect(ed.getJSON()).toEqual(before);
    ed.setEditable(true);
    resolveChanges(ed,null,true);
    expect(ed.getText()).toBe('AB');
  }finally{ed.destroy();}
});

it('resolving overlapping revisions never removes the marks of an adjacent unselected revision',()=>{
  for(const accept of [true,false]){
    const ed=make('<p><span data-ins data-id="x"><span data-del data-id="y">X</span></span><span data-ins data-id="keepi"><span data-del data-id="keepd">YZ</span></span>!</p>');
    try{
      expect(listChanges(ed.state.doc).map(c=>c.id).sort()).toEqual(['keepd','keepi','x','y']);
      resolveChanges(ed,['insx','dely'],accept);
      expect(ed.getText()).toBe('YZ!');
      expect(listChanges(ed.state.doc).map(c=>[c.id,c.text]).sort()).toEqual([['keepd','YZ'],['keepi','YZ']]);
    }finally{ed.destroy();}
  }
});

it('Backspace and Delete track a complete non-BMP Unicode character without splitting surrogate pairs',()=>{
  for(const [key,pos] of [['Backspace',4],['Delete',2]] as const){
    const ed=make('<p>A😀B</p>');
    try{
      (ed.storage as any).trackChanges.enabled=true;
      ed.commands.setTextSelection(pos);
      press(ed,key);
      expect(listChanges(ed.state.doc).map(c=>[c.kind,c.text])).toEqual([['del','😀']]);
      resolveChanges(ed,null,true);
      expect(ed.getText()).toBe('AB');
    }finally{ed.destroy();}
  }
});

it('fill-field prompts match visual column headers when header cells or preceding data cells span columns',()=>{
  const ed=make('<table><tr><th colspan="2"><p>Dane</p></th><th><p>Kontakt</p></th></tr><tr><td><p>[wpisz: imię]</p></td><td><p>[wpisz: nazwisko]</p></td><td><p>[wpisz: telefon]</p></td></tr><tr><td colspan="2"><p>[wpisz: adres]</p></td><td><p>[wpisz: email]</p></td></tr></table>');
  const root=document.createElement('div');document.body.appendChild(root);
  try{
    fillFieldsDialog(root,ed,()=>{});
    const prompts=Array.from(root.querySelectorAll<HTMLInputElement>('.fillfields input'),el=>el.dataset.prompt);
    expect(prompts).toEqual(['Dane — imię','Dane — nazwisko','Kontakt — telefon','Dane — adres','Kontakt — email']);
  }finally{ed.destroy();root.remove();}
});
