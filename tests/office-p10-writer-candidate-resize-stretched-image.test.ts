import {it,expect,vi} from 'vitest';
import {Editor} from '@tiptap/core';
import {createExtensions} from '../src/writer/extensions';
import {mountImageResize} from '../src/writer/imgresize';
it('resizing a stretched image preserves its displayed proportions and supports undo',()=>{
 const root=document.body.appendChild(document.createElement('div'));
 const ed=new Editor({element:root,extensions:createExtensions(),content:{type:'doc',content:[{type:'paragraph',content:[{type:'image',attrs:{src:'data:image/png;base64,AA==',width:200,height:100}}]}]}});
 try{
  const img=root.querySelector('img')!;
  Object.defineProperties(img,{naturalWidth:{value:100},naturalHeight:{value:100}});
  vi.spyOn(img,'getBoundingClientRect').mockReturnValue({x:0,y:0,left:0,top:0,right:200,bottom:100,width:200,height:100,toJSON:()=>({})} as DOMRect);
  mountImageResize(ed,()=>400);ed.commands.setNodeSelection(1);
  const handle=document.querySelector<HTMLElement>('.imgh[data-d="se"]')!;
  const fire=(target:EventTarget,type:string,x:number)=>target.dispatchEvent(Object.assign(new MouseEvent(type,{bubbles:true,cancelable:true,button:0,clientX:x}),{pointerId:1}));
  fire(handle,'pointerdown',200);fire(document,'pointermove',300);expect(img.style.height).toBe('150px');fire(document,'pointerup',300);
  expect(ed.state.doc.nodeAt(1)?.attrs).toMatchObject({width:300,height:150});ed.commands.undo();expect(ed.state.doc.nodeAt(1)?.attrs).toMatchObject({width:200,height:100});
 }finally{ed.destroy();root.remove();vi.restoreAllMocks();}
});
