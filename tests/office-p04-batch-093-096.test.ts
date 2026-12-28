import {afterEach,it,expect,vi} from 'vitest';
import {Editor} from '@tiptap/core';
import {createExtensions} from '../src/writer/extensions';
import {mountImageResize} from '../src/writer/imgresize';
import {mountWriter} from '../src/writer/writer';
import {mergeDocument} from '../src/writer/mailmerge';

let editor:Editor|undefined;
afterEach(()=>{editor?.destroy();editor=undefined;window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();localStorage.clear();vi.restoreAllMocks();vi.unstubAllGlobals();});
for (const proto of [Text.prototype,Range.prototype] as any[]) {
 proto.getClientRects=()=>[new DOMRect()];proto.getBoundingClientRect=()=>new DOMRect();
}
function imageEditor(){
 const root=document.body.appendChild(document.createElement('div'));
 root.id='sheet';
 const ed=editor=new Editor({element:root,extensions:createExtensions(),content:{type:'doc',content:[{type:'paragraph',content:[{type:'image',attrs:{src:'data:image/png;base64,AA==',width:100,height:50}}]}]}});
 const rect={x:0,y:0,left:0,top:0,right:100,bottom:50,width:100,height:50,toJSON:()=>({})} as DOMRect;
 mountImageResize(ed,()=>400);ed.commands.setNodeSelection(1);
 const selected=ed.view.nodeDOM(1)!;
 const img=selected instanceof HTMLImageElement?selected:(selected as HTMLElement).querySelector('img')!;
 expect(img).toBeInstanceOf(HTMLImageElement);
 vi.spyOn(img,'getBoundingClientRect').mockReturnValue(rect);
 const handle=document.querySelector<HTMLElement>('.imgh[data-d="se"]')!;
 const fire=(target:EventTarget,type:string,x=100,y=50)=>target.dispatchEvent(Object.assign(new MouseEvent(type,{bubbles:true,cancelable:true,button:0,clientX:x,clientY:y}),{pointerId:1}));
 const width=()=>ed.state.doc.firstChild!.firstChild!.attrs.width;
 return {root,ed,handle,fire,width,img};
}
it('P04-093 vertical corner drag resizes the image proportionally and supports undo',()=>{
 const {ed,handle,fire,width,img}=imageEditor();
 fire(handle,'pointerdown');fire(document,'pointermove',100,70);
 expect(img.style.width).toBe('140px');
 fire(document,'pointerup',100,70);
 expect(width()).toBe(140);
 ed.commands.undo();expect(width()).toBe(100);
});
it('P04-094 zoom changes during an image resize cancel the preview without modifying the document',()=>{
 const {root,handle,fire,width}=imageEditor();
 fire(handle,'pointerdown');fire(document,'pointermove',140,50);
 root.dispatchEvent(new Event('paperzoom'));fire(document,'pointerup',140,50);
 expect(width()).toBe(100);
});
it('P04-095 a valid large mail merge does not overflow the call argument stack',()=>{
 const doc={type:'doc',content:Array.from({length:150000},()=>({type:'paragraph'}))};
 const merged=mergeDocument(doc,[{}]);
 expect(merged.content).toHaveLength(150000);
 expect(merged.content?.[149999]?.type).toBe('paragraph');
});
it('P04-096 the title-page dialog cannot insert into a newer document',async()=>{
 vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
 vi.stubGlobal('ResizeObserver',class {observe(){} disconnect(){}});
 const root=document.body.appendChild(document.createElement('main'));await mountWriter(root,null);
 const ed=(root.querySelector('.doc') as HTMLElement & {editor:Editor}).editor;
 const click=(q:string)=>root.querySelector<HTMLButtonElement>(q)!.click();
 const submit=async()=>{
  const f=root.querySelector<HTMLFormElement>('form.modal')!;
  (f.elements.namedItem('f0') as HTMLInputElement).value='Cover';
  f.dispatchEvent(new Event('submit',{bubbles:true,cancelable:true}));await Promise.resolve();
 };
 ed.commands.setContent('<p>Old</p>');ed.commands.setTextSelection(2);
 click('#titlepage');click('.modal [data-v="center"]');
 ed.commands.setContent('<p>New</p>');await submit();
 expect(ed.getText()).toBe('New');
 click('#titlepage');click('.modal [data-v="center"]');await submit();
 expect(ed.getText()).toContain('Cover');expect(ed.getText()).toContain('New');
});
