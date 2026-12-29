import {afterEach,expect,it,vi} from 'vitest';
import {Editor} from '@tiptap/core';
import {createExtensions} from '../src/writer/extensions';
import {NodeSelection} from '@tiptap/pm/state';
import {mountImageResize} from '../src/writer/imgresize';
let editor:Editor|undefined;
afterEach(()=>{editor?.destroy();editor=undefined;document.body.replaceChildren();vi.restoreAllMocks();});
function setup(){
  const root=document.body.appendChild(document.createElement('div'));
  const ed=editor=new Editor({element:root,extensions:createExtensions(),content:{type:'doc',content:[{type:'paragraph',content:[
    {type:'image',attrs:{src:'data:image/png;base64,AA==',width:100,height:70}},
    {type:'image',attrs:{src:'data:image/png;base64,AQ==',width:150,height:90}}
  ]}]}});
  vi.spyOn(HTMLImageElement.prototype,'getBoundingClientRect').mockImplementation(function(this:HTMLImageElement){
    const w=parseFloat(this.style.width)||Number(this.getAttribute('width'))||100;
    return {x:0,y:0,left:0,top:0,right:w,bottom:w*.7,width:w,height:w*.7,toJSON:()=>({})} as DOMRect;
  });
  mountImageResize(ed,()=>400);ed.commands.setNodeSelection(1);
  const handle=document.querySelector<HTMLElement>('.imgh[data-d="se"]')!;
  const fire=(target:EventTarget,type:string,x=100,id=1)=>target.dispatchEvent(Object.assign(new MouseEvent(type,{bubbles:true,cancelable:true,button:0,clientX:x}),{pointerId:id}));
  const attrs=()=>{const out:{width:unknown;height:unknown}[]=[];ed.state.doc.firstChild!.forEach(n=>out.push({width:n.attrs.width,height:n.attrs.height}));return out;};
  return {ed,handle,fire,attrs};
}
it('P08-001 retains the selection and separate undo steps over consecutive resizes',()=>{
  const {ed,handle,fire,attrs}=setup();const initial=attrs();
  fire(handle,'pointerdown',100);fire(document,'pointermove',140);fire(document,'pointerup',140);
  expect(attrs()[0]).toEqual({width:140,height:null});
  expect(ed.state.selection).toBeInstanceOf(NodeSelection);expect(ed.state.selection.from).toBe(1);
  fire(handle,'pointerdown',140);fire(document,'pointermove',180);fire(document,'pointerup',180);
  expect(attrs()[0]).toEqual({width:180,height:null});expect(attrs()[1]).toEqual(initial[1]);
  ed.commands.undo();expect(attrs()[0].width).toBe(140);
  ed.commands.undo();expect(attrs()).toEqual(initial);
  ed.commands.redo();expect(attrs()[0].width).toBe(140);
  ed.commands.redo();expect(attrs()[0].width).toBe(180);expect(attrs()[1]).toEqual(initial[1]);
});
