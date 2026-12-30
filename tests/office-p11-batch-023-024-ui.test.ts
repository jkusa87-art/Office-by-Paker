import {afterEach,it,expect,vi} from 'vitest';
import {Editor} from '@tiptap/core';
import {createExtensions} from '../src/writer/extensions';
import {mountImageResize} from '../src/writer/imgresize';
import {openSlideWizard} from '../src/slides/wizard';

afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();vi.restoreAllMocks();vi.unstubAllGlobals();});
it('P11-023 Escape and Tab during IME do not close or trap focus in the presentation wizard',()=>{
 const root=document.body.appendChild(document.createElement('div'));
 const apply=vi.fn();openSlideWizard(root,[],apply);
 const topic=root.querySelector<HTMLInputElement>('#p-topic')!;topic.focus();
 for(const key of ['Escape','Tab']){
  const event=new KeyboardEvent('keydown',{key,isComposing:true,bubbles:true,cancelable:true});
  topic.dispatchEvent(event);expect(event.defaultPrevented).toBe(false);expect(topic.isConnected).toBe(true);
 }
 const legacy=new KeyboardEvent('keydown',{key:'Escape',keyCode:229,bubbles:true,cancelable:true});
 topic.dispatchEvent(legacy);expect(topic.isConnected).toBe(true);
 topic.dispatchEvent(new KeyboardEvent('keydown',{key:'Escape',bubbles:true,cancelable:true}));
 expect(topic.isConnected).toBe(false);expect(apply).not.toHaveBeenCalled();
});
it('P11-024 image handles disappear when the selected image scrolls entirely outside the viewport horizontally and return when visible',()=>{
 const root=document.body.appendChild(document.createElement('div'));
 const ed=new Editor({element:root,extensions:createExtensions(),content:{type:'doc',content:[{type:'paragraph',content:[{type:'image',attrs:{src:'data:image/png;base64,AA==',width:100,height:70}}]}]}});
 try{
  vi.stubGlobal('innerWidth',1024);vi.stubGlobal('innerHeight',768);
  ed.commands.setNodeSelection(1);
  // Selection may recreate the rendered node. Stub the selected node's actual
  // image after selection, before mounting the geometry observer.
  const dom=ed.view.nodeDOM(1);
  const im=dom instanceof HTMLImageElement?dom:(dom as HTMLElement).querySelector('img')!;
  expect(im).toBeInstanceOf(HTMLImageElement);
  const rect=(left:number)=>({x:left,y:0,left,top:0,right:left+100,bottom:70,width:100,height:70,toJSON:()=>({})} as DOMRect);
  const spy=vi.spyOn(im,'getBoundingClientRect').mockReturnValue(rect(10));
  mountImageResize(ed,()=>400);
  const box=document.querySelector<HTMLElement>('.imgbox')!;
  expect(box.hidden).toBe(false);
  for(const left of [-101,1024]){
   spy.mockReturnValue(rect(left));window.dispatchEvent(new Event('scroll'));expect(box.hidden).toBe(true);
  }
  spy.mockReturnValue(rect(10));window.dispatchEvent(new Event('scroll'));expect(box.hidden).toBe(false);
 }finally{ed.destroy();}
});
