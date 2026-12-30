import {afterEach,it,expect} from 'vitest';
import {Editor} from '@tiptap/core';
import {createExtensions} from '../src/writer/extensions';
import {editParagraphDirection,editParagraphBackground,editParagraphWidows,editParagraphContextSpacing} from '../src/writer/paragraphCommands';
import {exportDocx} from '../src/io/docx-export';
import {importDocx} from '../src/io/docx-import';
import {exportOdt} from '../src/io/odt-export';
import {importOdt} from '../src/io/odt-import';
import type {PMNode} from '../src/io/util';
let ed:Editor|undefined;
afterEach(()=>{ed?.destroy();ed=undefined;document.body.replaceChildren();});
function setup(){
 const root=document.body.appendChild(document.createElement('main')),host=root.appendChild(document.createElement('div'));
 ed=new Editor({element:host,extensions:createExtensions(),content:'<p>A</p><p>B</p><p>C</p>'});
 ed.commands.setTextSelection({from:1,to:5});
 return {root,e:ed};
}
function answer(root:HTMLElement,values:string[]){
 const form=root.querySelector<HTMLFormElement>('form[role=dialog]')!;
 expect(form).toBeTruthy();
 values.forEach((v,i)=>(form.elements.namedItem('f'+i) as HTMLInputElement).value=v);
 form.dispatchEvent(new Event('submit',{bubbles:true,cancelable:true}));
}
const attrs=(e:Editor,k:string)=>{const a:unknown[]=[];e.state.doc.descendants(n=>{if(n.type.name==='paragraph')a.push(n.attrs[k]);});return a;};
async function reopens(e:Editor,key:string,value:unknown){
 const doc=e.getJSON() as PMNode;
 for(const html of [(await importDocx(await exportDocx(doc))).html,(await importOdt(await exportOdt(doc))).html]){
  const copy=new Editor({extensions:createExtensions(),content:html});
  try{
   const actual=attrs(copy,key);
   // Native OOXML/ODF colors are case-insensitive hexadecimal RGB.
   if(key==='pbg'&&typeof value==='string'){
    for(const v of actual.slice(0,2)){expect(v).toMatch(/^#[0-9a-f]{6}$/i);expect(String(v).toLowerCase()).toBe(value.toLowerCase());}
    expect(actual[2]).toBeNull();
   }else expect(actual.slice(0,2)).toEqual([value,value]);
  }finally{copy.destroy();}
 }
}
it('P15-069 direction command edits selected paragraphs, retains other paragraph and roundtrips',async()=>{
 const {root,e}=setup();const pending=editParagraphDirection(e,root);
 answer(root,['Od prawej do lewej']);expect(await pending).toBe(true);
 expect(attrs(e,'direction')).toEqual(['rtl','rtl',null]);await reopens(e,'direction','rtl');
 expect(e.commands.undo()).toBe(true);expect(attrs(e,'direction')).toEqual([null,null,null]);
 expect(e.commands.redo()).toBe(true);expect(attrs(e,'direction')).toEqual(['rtl','rtl',null]);
 const stale=editParagraphDirection(e,root);e.commands.setTextSelection(7);
 answer(root,['Od lewej do prawej']);expect(await stale).toBe(false);expect(attrs(e,'direction')).toEqual(['rtl','rtl',null]);
});
it('P15-070 background command edits whole paragraphs, rejects invalid colors and supports reset',async()=>{
 const {root,e}=setup();const bad=editParagraphBackground(e,root);
 answer(root,['Ustaw kolor','url(test)']);expect(await bad).toBe(false);expect(attrs(e,'pbg')).toEqual([null,null,null]);
 const pending=editParagraphBackground(e,root);answer(root,['Ustaw kolor','#aabbcc']);expect(await pending).toBe(true);
 expect(attrs(e,'pbg')).toEqual(['#aabbcc','#aabbcc',null]);await reopens(e,'pbg','#aabbcc');
 const reset=editParagraphBackground(e,root);answer(root,['Usuń tło','#aabbcc']);expect(await reset).toBe(true);
 expect(attrs(e,'pbg')).toEqual([null,null,null]);
});
it('P15-071 widow control explicitly disables default and survives both file formats',async()=>{
 const {root,e}=setup();const pending=editParagraphWidows(e,root);answer(root,['Wyłączona']);expect(await pending).toBe(true);
 expect(attrs(e,'widowControl')).toEqual([false,false,null]);await reopens(e,'widowControl',false);
 expect(e.commands.undo()).toBe(true);expect(attrs(e,'widowControl')).toEqual([null,null,null]);
});
it('P15-072 contextual paragraph spacing is separately editable and stored in native files',async()=>{
 const {root,e}=setup();const pending=editParagraphContextSpacing(e,root);answer(root,['Nie dodawaj odstępu']);expect(await pending).toBe(true);
 expect(attrs(e,'contextualSpacing')).toEqual([true,true,null]);await reopens(e,'contextualSpacing',true);
 expect(e.commands.undo()).toBe(true);expect(attrs(e,'contextualSpacing')).toEqual([null,null,null]);
});
