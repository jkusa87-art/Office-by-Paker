import {afterEach,expect,it,vi} from 'vitest';
import {Editor} from '@tiptap/core';
import {createExtensions} from '../src/writer/extensions';
import {mountImageResize} from '../src/writer/imgresize';
let editor:Editor|undefined;
afterEach(()=>{editor?.destroy();editor=undefined;document.body.replaceChildren();vi.restoreAllMocks();});
function setup(){
  const root=document.body.appendChild(document.createElement('div'));
  const ed=editor=new Editor({element:root,extensions:createExtensions(),content:{type:'doc',content:[{type:'paragraph',content:[
    {type:'image',attrs:{src:'data:image/png;base64,AA==',width:100,height:70}},
    {type:'image',attrs:{src:'data:image/png;base64,AQ==',width:150,height:90}}
  ]}]}});
  const rect={x:0,y:0,left:0,top:0,right:100,bottom:70,width:100,height:70,toJSON:()=>({})} as DOMRect;
  root.querySelectorAll('img').forEach(im=>vi.spyOn(im,'getBoundingClientRect').mockReturnValue(rect));
  mountImageResize(ed,()=>400);ed.commands.setNodeSelection(1);
  const handle=document.querySelector<HTMLElement>('.imgh[data-d="se"]')!;
  const fire=(target:EventTarget,type:string,x=100,id=1)=>target.dispatchEvent(Object.assign(new MouseEvent(type,{bubbles:true,cancelable:true,button:0,clientX:x}),{pointerId:id}));
  const attrs=()=>{const out:{width:unknown;height:unknown}[]=[];ed.state.doc.firstChild!.forEach(n=>out.push({width:n.attrs.width,height:n.attrs.height}));return out;};
  return {ed,handle,fire,attrs};
}
it('click without resizing keeps explicit width and height',()=>{
  const {handle,fire,attrs}=setup();const initial=attrs();
  fire(handle,'pointerdown');fire(document,'pointerup');expect(attrs()).toEqual(initial);
});
it('pointer cancellation restores the preview and leaves the document intact',()=>{
  const {handle,fire,attrs}=setup();const initial=attrs();
  fire(handle,'pointerdown');fire(document,'pointermove',140);fire(document,'pointercancel',140);
  fire(document,'pointerup',140);expect(attrs()).toEqual(initial);
});
it('a selection change during a drag never resizes the other image',()=>{
  const {ed,handle,fire,attrs}=setup();const initial=attrs();
  fire(handle,'pointerdown');fire(document,'pointermove',140);ed.commands.setNodeSelection(2);
  fire(document,'pointerup',140);expect(attrs()).toEqual(initial);
});
it('commits only the initiating pointer and can undo the completed resize',()=>{
  const {ed,handle,fire,attrs}=setup();const initial=attrs();
  fire(handle,'pointerdown');fire(document,'pointermove',140,2);fire(document,'pointerup',140,2);expect(attrs()).toEqual(initial);
  fire(document,'pointermove',140);fire(document,'pointerup',140);
  expect(attrs()[0]).toEqual({width:140,height:null});expect(attrs()[1]).toEqual(initial[1]);
  ed.commands.undo();expect(attrs()).toEqual(initial);
});
