import {it,expect,vi,afterEach} from 'vitest';
import {Editor} from '@tiptap/core';
import {mountWriter} from '../src/writer/writer';
import {createExtensions} from '../src/writer/extensions';
import {mountRuler} from '../src/writer/everyday';
import {listBookmarks} from '../src/writer/fields';
import {AllSelection} from '@tiptap/pm/state';
afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();localStorage.clear();vi.restoreAllMocks();vi.unstubAllGlobals();});
async function writer(){
 vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
 vi.stubGlobal('ResizeObserver',class {observe(){} disconnect(){}});
 for(const proto of [Text.prototype,Range.prototype] as any[]){
  proto.getClientRects=()=>[new DOMRect()];proto.getBoundingClientRect=()=>new DOMRect();
 }
 const root=document.body.appendChild(document.createElement('main'));await mountWriter(root,null);
 const ed=(root.querySelector('.doc') as HTMLElement & {editor:Editor}).editor;
 ed.commands.setContent('<p>First</p><p>Second</p>');
 const click=(id:string)=>root.querySelector<HTMLButtonElement>('#'+id)!.click();
 const submit=async(value:string)=>{
  const form=root.querySelector<HTMLFormElement>('.modal-bg form')!;
  (form.elements.namedItem('f0') as HTMLInputElement).value=value;
  form.dispatchEvent(new Event('submit',{bubbles:true,cancelable:true}));
  await Promise.resolve();
 };
 const bookmark=()=>{click('bm');root.querySelector<HTMLButtonElement>('.modal-bg [data-v="+"]')!.click();};
 return {root,ed,click,submit,bookmark};
}
it('P06-090 deferred edit cannot mutate a document locked after opening the dialog',async()=>{
 const {ed,click,submit}=await writer();
 ed.commands.setTextSelection({from:1,to:6});click('cmt');ed.setEditable(false);
 const before=JSON.stringify(ed.getJSON());await submit('Comment');expect(JSON.stringify(ed.getJSON())).toBe(before);
 ed.setEditable(true);click('cmt');await submit('Fresh');expect(ed.getHTML()).toContain('Fresh');
});
it('P06-091 comment shortcut ignores modal inputs and composition, but works in the editor',async()=>{
 const {root,ed,click,submit}=await writer();ed.commands.setTextSelection({from:1,to:6});
 click('link');
 const field=root.querySelector<HTMLInputElement>('.modal-bg input')!;
 const send=(node:EventTarget,isComposing=false)=>node.dispatchEvent(new KeyboardEvent('keydown',{key:'m',ctrlKey:true,altKey:true,isComposing,bubbles:true,cancelable:true}));
 expect(send(field)).toBe(true);expect(root.querySelectorAll('.modal-bg')).toHaveLength(1);
 await submit('');ed.commands.setTextSelection({from:1,to:6});
 expect(send(document,true)).toBe(true);expect(root.querySelector('.modal-bg')).toBeNull();
 expect(send(document)).toBe(false);expect(root.querySelector('.modal-bg form')).toBeTruthy();
 await submit('Keyboard comment');expect(ed.getHTML()).toContain('Keyboard comment');
});
it('P06-092 bookmark supports an entire multi-paragraph selection',async()=>{
 const {ed,bookmark,submit}=await writer();
 ed.view.dispatch(ed.state.tr.setSelection(new AllSelection(ed.state.doc)));
 bookmark();await submit('Whole');
 expect(listBookmarks(ed.state.doc).map(b=>[b.name,b.text])).toEqual([['Whole','First Second']]);
 ed.commands.undo();expect(listBookmarks(ed.state.doc)).toHaveLength(0);
});
it('P06-093 duplicate bookmark names do not silently relocate references',async()=>{
 const {ed,bookmark,submit}=await writer();
 ed.commands.setTextSelection({from:1,to:6});bookmark();await submit('Original');
 ed.commands.setTextSelection({from:8,to:14});bookmark();await submit('Original');
 expect(listBookmarks(ed.state.doc).map(b=>[b.name,b.text])).toEqual([['Original','First']]);
 bookmark();await submit('Other');
 expect(listBookmarks(ed.state.doc).map(b=>[b.name,b.text])).toEqual([['Original','First'],['Other','Second']]);
});
it('P06-094 ruler restores requested visibility when valid geometry returns',()=>{
 const ed=new Editor({extensions:createExtensions(),content:'<p>Text</p>'});
 const host=document.body.appendChild(document.createElement('div'));
 let p={width:800,ml:40,mr:40,mt:30,cm:0};
 try{
  const ruler=mountRuler(ed,host,()=>p);ruler.set(true);expect(ruler.shown).toBe(false);
  p={...p,cm:40};ruler.layout();expect(ruler.shown).toBe(true);
  ruler.set(false);ruler.layout();expect(ruler.shown).toBe(false);
 }finally{ed.destroy();host.remove();}
});
it('P06-095 ruler keeps at least one cm of usable line width with opposite and first-line indent',()=>{
 const ed=new Editor({extensions:createExtensions(),content:'<p data-il="2" data-ir="3" data-if="1">Text</p>'});
 const host=document.body.appendChild(document.createElement('div'));
 try{
  ed.commands.setTextSelection(2);
  ed.commands.updateAttributes('paragraph',{indentLeft:2,indentRight:3,indentFirst:1});
  const ruler=mountRuler(ed,host,()=>({width:440,ml:20,mr:20,mt:30,cm:40}));ruler.set(true);
  const el=host.querySelector('.ruler')!;
  const pointer=(type:string,x:number)=>Object.assign(new MouseEvent(type,{bubbles:true,clientX:x,button:0}),{pointerId:1});
  host.querySelector('.r-left')!.dispatchEvent(pointer('pointerdown',100));el.dispatchEvent(pointer('pointermove',400));el.dispatchEvent(pointer('pointerup',400));
  expect(ed.state.doc.firstChild?.attrs.indentLeft).toBe(5);
  host.querySelector('.r-right')!.dispatchEvent(pointer('pointerdown',400));el.dispatchEvent(pointer('pointermove',20));el.dispatchEvent(pointer('pointerup',20));
  expect(ed.state.doc.firstChild?.attrs.indentRight).toBe(3);
  host.querySelector('.r-first')!.dispatchEvent(pointer('pointerdown',260));el.dispatchEvent(pointer('pointermove',400));el.dispatchEvent(pointer('pointerup',400));
  expect(ed.state.doc.firstChild?.attrs.indentFirst).toBe(1);
 }finally{ed.destroy();host.remove();}
});
