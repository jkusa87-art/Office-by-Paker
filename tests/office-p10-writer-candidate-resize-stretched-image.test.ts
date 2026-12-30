import {it,expect,vi} from 'vitest';
import {Editor} from '@tiptap/core';
import {createExtensions} from '../src/writer/extensions';
import {mountImageResize} from '../src/writer/imgresize';
it('resizing a stretched image preserves its displayed proportions and supports undo',()=>{
 const root=document.body.appendChild(document.createElement('div'));
 const ed=new Editor({element:root,extensions:createExtensions(),content:{type:'doc',content:[{type:'paragraph',content:[{type:'image',attrs:{src:'data:image/png;base64,AA==',width:200,height:100}}]}]}});
 try{
  // Select first, then mock the exact live image node used by imgEl().
  // ProseMirror may replace the initial DOM while applying a node selection.
  ed.commands.setNodeSelection(1);
  const dom=ed.view.nodeDOM(ed.state.selection.from);
  const img=dom instanceof HTMLImageElement ? dom : (dom as HTMLElement).querySelector('img')!;
  expect(img).toBeInstanceOf(HTMLImageElement);
  expect(img.isConnected).toBe(true);
  expect(img.getAttribute('style')).toMatch(/aspect-ratio:\s*200\s*\/\s*100/);
  Object.defineProperties(img,{naturalWidth:{value:100},naturalHeight:{value:100}});
  vi.spyOn(img,'getBoundingClientRect').mockReturnValue({x:0,y:0,left:0,top:0,right:200,bottom:100,width:200,height:100,toJSON:()=>({})} as DOMRect);
  mountImageResize(ed,()=>400);
  // Only the newly mounted editor's resize box should receive pointer events.
  const box=document.body.lastElementChild as HTMLElement;
  expect(box.classList.contains('imgbox')).toBe(true);
  expect(box.hidden).toBe(false);
  const handle=box.querySelector<HTMLElement>('.imgh[data-d="se"]')!;
  const fire=(target:EventTarget,type:string,x:number)=>target.dispatchEvent(Object.assign(new MouseEvent(type,{bubbles:true,cancelable:true,button:0,clientX:x}),{pointerId:1}));
  fire(handle,'pointerdown',200);fire(document,'pointermove',300);expect(img.style.height).toBe('150px');fire(document,'pointerup',300);
  expect(ed.state.doc.nodeAt(1)?.attrs).toMatchObject({width:300,height:150});ed.commands.undo();expect(ed.state.doc.nodeAt(1)?.attrs).toMatchObject({width:200,height:100});
 }finally{ed.destroy();root.remove();vi.restoreAllMocks();}
});

it('renders an explicit preferred image ratio without forcing the natural ratio of width-only images',()=>{
 const ed=new Editor({extensions:createExtensions(),content:{type:'doc',content:[{type:'paragraph',content:[
  {type:'image',attrs:{src:'data:image/png;base64,AA==',width:200,height:100,wrap:'left'}},
  {type:'image',attrs:{src:'data:image/png;base64,AQ==',width:200,height:null}},
 ]}]}});
 try{
  const root=document.createElement('div');root.innerHTML=ed.getHTML();
  const [stretched,natural]=Array.from(root.querySelectorAll('img'));
  const style=stretched.getAttribute('style')!;
  expect(stretched.getAttribute('data-wrap')).toBe('left');
  expect(style).toMatch(/float:\s*left/);
  expect(style).toMatch(/aspect-ratio:\s*200\s*\/\s*100/);
  expect(stretched.getAttribute('width')).toBe('200');
  expect(stretched.getAttribute('height')).toBe('100');
  expect(natural.getAttribute('style')??'').not.toContain('aspect-ratio');
 }finally{ed.destroy();}
});
