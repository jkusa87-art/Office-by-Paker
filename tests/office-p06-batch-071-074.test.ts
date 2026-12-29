import {afterEach,expect,it,vi} from 'vitest';
import {openSlideWizard} from '../src/slides/wizard';
import {openTableWizard} from '../src/sheets/wizard';
import * as ai from '../src/ai/core';
import {Editor} from '@tiptap/core';
import {createExtensions} from '../src/writer/extensions';
import {mountImageResize} from '../src/writer/imgresize';
afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();vi.restoreAllMocks();});
const root=()=>document.body.appendChild(document.createElement('main'));
const btn=(r:HTMLElement,id:string)=>r.querySelector<HTMLButtonElement>('[data-x='+id+']')!;
const field=(r:HTMLElement,id:string)=>r.querySelector<HTMLInputElement>('#'+id)!;
it('P06-071 slide wizard rejects fractional or missing count for draft and AI, then accepts valid count',async()=>{
 const r=root(),apply=vi.fn(),ask=vi.spyOn(ai,'ask').mockResolvedValue('{"slides":[{"title":"Test","bullets":[]}]}');
 vi.spyOn(ai,'loadAiSettings').mockReturnValue({...ai.defaultSettings(),consent:true,key:'test',provider:'openai'});
 openSlideWizard(r,[],apply);field(r,'p-topic').value='Test';
 field(r,'p-n').value='2.5';btn(r,'draft').click();
 expect(apply).not.toHaveBeenCalled();expect(btn(r,'draft').isConnected).toBe(true);
 field(r,'p-n').value='';btn(r,'ai').click();
 await vi.waitFor(()=>expect(btn(r,'ai').disabled).toBe(false));
 expect(ask).not.toHaveBeenCalled();expect(apply).not.toHaveBeenCalled();
 field(r,'p-n').value='2';btn(r,'draft').click();
 expect(apply).toHaveBeenCalledOnce();expect(apply.mock.calls[0][0].slides).toHaveLength(2);
});
it('P06-072 offline slide wizard does not silently discard excess user points',()=>{
 const r=root(),apply=vi.fn();openSlideWizard(r,[],apply);
 field(r,'p-n').value='1';field(r,'p-det').value='Pierwszy\nDrugi';
 btn(r,'draft').click();expect(apply).not.toHaveBeenCalled();expect(field(r,'p-det').value).toBe('Pierwszy\nDrugi');
 field(r,'p-n').value='2';btn(r,'draft').click();
 expect(apply.mock.calls[0][0].slides.map((x:{title:string})=>x.title)).toEqual(['Pierwszy','Drugi']);
});
it('P06-073 table wizard rejects fractional, missing and out-of-range empty row counts',async()=>{
 const r=root(),apply=vi.fn();openTableWizard(r,apply);
 field(r,'t-cols').value='Nazwa,Kwota';
 for(const value of ['2.5','501','-1','']){
  field(r,'t-rows').value=value;btn(r,'go').click();
  await vi.waitFor(()=>expect(btn(r,'go').disabled).toBe(false));
  expect(apply).not.toHaveBeenCalled();expect(r.textContent).toContain('Podaj całkowitą liczbę pustych wierszy');
 }
 field(r,'t-rows').value='0';btn(r,'go').click();
 await vi.waitFor(()=>expect(apply).toHaveBeenCalledOnce());
 expect(apply.mock.calls[0][0].emptyRows).toBe(0);
});
it('P06-074 image handles disappear and preview is cancelled when editor becomes read-only',()=>{
 const r=root(),ed=new Editor({element:r,extensions:createExtensions(),content:{type:'doc',content:[{type:'paragraph',content:[{type:'image',attrs:{src:'data:image/png;base64,AA==',width:100,height:70}},{type:'image',attrs:{src:'data:image/png;base64,AQ==',width:150,height:90}}]}]}});
 try{
  vi.spyOn(HTMLImageElement.prototype,'getBoundingClientRect').mockReturnValue({x:0,y:0,left:0,top:0,right:100,bottom:70,width:100,height:70,toJSON:()=>({})} as DOMRect);
  mountImageResize(ed,()=>400);ed.commands.setNodeSelection(1);window.dispatchEvent(new Event('resize'));
  const overlay=document.querySelector<HTMLElement>('.imgbox')!;
  expect(overlay.hidden).toBe(false);
  const before=JSON.stringify(ed.getJSON());
  const fire=(target:EventTarget,type:string,x:number)=>target.dispatchEvent(Object.assign(new MouseEvent(type,{bubbles:true,cancelable:true,button:0,clientX:x}),{pointerId:1}));
  fire(overlay.querySelector('.imgh[data-d="se"]')!,'pointerdown',100);
  fire(document,'pointermove',140);ed.setEditable(false);
  expect(overlay.hidden).toBe(true);
  fire(document,'pointerup',140);expect(JSON.stringify(ed.getJSON())).toBe(before);
  ed.setEditable(true);expect(overlay.hidden).toBe(false);
 }finally{ed.destroy();}
});
