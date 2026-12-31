import {it,expect,afterEach,vi} from 'vitest';
import {Editor} from '@tiptap/core';
import {createExtensions} from '../src/writer/extensions';
import {mountFormatPainter} from '../src/writer/everyday';
import {fillFieldsDialog} from '../src/writer/formfields';
import {measureBlocks,paginate} from '../src/writer/pagination';
let editor:Editor|undefined;
afterEach(()=>{editor?.destroy();editor=undefined;document.body.replaceChildren();vi.restoreAllMocks();});
function open(content:string){
 const root=document.body.appendChild(document.createElement('main')),host=root.appendChild(document.createElement('div'));
 editor=new Editor({element:host,extensions:createExtensions(),content});return {e:editor,root};
}
it('P18-053: format painter copies paragraph shading, text direction and page-flow flags, without converting the target heading to a paragraph',async()=>{
 const {e,root}=open('<p dir="rtl" data-p-bg="#112233" data-keep-next="1" data-keep-lines="1" data-widow-control="0" data-contextual-spacing="1"><strong>Source</strong></p><h2 dir="ltr">Target</h2>');
 const b=root.appendChild(document.createElement('button'));const p=mountFormatPainter(e,b,()=>{});
 e.commands.setTextSelection(2);p.toggle();expect(p.active()).toBe(true);
 const start=e.state.doc.firstChild!.nodeSize+1;e.commands.setTextSelection({from:start,to:start+6});
 e.view.dom.dispatchEvent(new MouseEvent('mouseup',{bubbles:true}));
 await vi.waitFor(()=>expect(p.active()).toBe(false));
 const n=e.state.doc.child(1);expect(n.type.name).toBe('heading');
 expect(n.attrs).toMatchObject({level:2,direction:'rtl',pbg:'#112233',keepNext:true,keepLines:true,widowControl:false,contextualSpacing:true});
 expect(n.firstChild!.marks.some(m=>m.type.name==='bold')).toBe(true);
});
it('P18-054: oversized keep-together paragraph does not leave a gratuitous empty gap while still respecting widow control',()=>{
 const b={top:25,bottom:175,keepLines:true,starts:()=>[25,50,75,100,125,150]};
 const result=paginate([b],100);
 expect(result.gaps).toEqual([]);expect(result.cuts).toEqual([100]);
 expect(paginate([{...b,bottom:90,top:55,starts:()=>[55,70,85]}],60).gaps).toEqual([{index:0,size:5}]);
});
it('P18-055: switching applications closes the form modal immediately and does not steal focus or commit its draft',()=>{
 const {e,root}=open('<p>[wpisz: Name]</p>');const toast=vi.fn();fillFieldsDialog(root,e,toast);
 const before=e.getJSON();const input=root.querySelector<HTMLInputElement>('.fillfields input')!;input.value='Draft';
 const external=document.body.appendChild(document.createElement('button'));external.focus();
 window.dispatchEvent(new Event('paker:leave'));
 expect(root.querySelector('.fillfields')).toBeNull();expect(document.activeElement).toBe(external);
 expect(e.getJSON()).toEqual(before);expect(toast).not.toHaveBeenCalled();
});
it('P18-056: IME composition cannot trigger form submit or Escape until composition completes',()=>{
 const {e,root}=open('<p>[wpisz: Name]</p>');const toast=vi.fn();fillFieldsDialog(root,e,toast);
 const before=e.getJSON();const input=root.querySelector<HTMLInputElement>('.fillfields input')!,form=input.closest('form')!;
 input.dispatchEvent(new Event('compositionstart',{bubbles:true}));input.value='途中';
 input.dispatchEvent(new KeyboardEvent('keydown',{key:'Escape',isComposing:true,bubbles:true,cancelable:true}));
 form.dispatchEvent(new Event('submit',{bubbles:true,cancelable:true}));expect(form.isConnected).toBe(true);expect(e.getJSON()).toEqual(before);
 input.dispatchEvent(new Event('compositionend',{bubbles:true}));input.value='完成';
 form.dispatchEvent(new Event('submit',{bubbles:true,cancelable:true}));expect(form.isConnected).toBe(false);expect(e.state.doc.textContent).toBe('完成');
});
function rect(top:number,bottom:number):DOMRect {return {top,bottom,height:bottom-top,width:100,left:0,right:100,x:0,y:top,toJSON:()=>({})} as DOMRect;}
function geometry(el:Element,top:number,bottom:number){vi.spyOn(el,'getBoundingClientRect').mockReturnValue(rect(top,bottom));}
it('P18-057: row-split permission yields only safe horizontal breaks across every cell; default rows remain indivisible',()=>{
 const sheet=document.body.appendChild(document.createElement('div'));sheet.style.paddingTop='0';Object.defineProperty(sheet,'offsetWidth',{value:100});geometry(sheet,0,100);
 const doc=sheet.appendChild(document.createElement('div'));
 doc.innerHTML='<table><tr data-row-split="1"><td><p>A</p></td><td><p>B</p></td></tr></table>';
 const table=doc.querySelector('table')!,row=table.rows[0];geometry(table,30,160);geometry(row,30,160);
 const prior=Object.getOwnPropertyDescriptor(Range.prototype,'getClientRects');
 Object.defineProperty(Range.prototype,'getClientRects',{configurable:true,value:function(this:Range){
  return this.startContainer.nodeValue==='A'?[rect(35,50),rect(70,85),rect(105,120),rect(140,155)]:
   [rect(36,60),rect(72,90),rect(100,115),rect(138,155)];
 }});
 try{
  const b=measureBlocks(doc,sheet)[0];
  expect(b.starts!(115)).toEqual([30,70,100,138]);
  expect(paginate([b],115).gaps).toEqual([]);
  row.removeAttribute('data-row-split');
  const indivisible=measureBlocks(doc,sheet)[0];
  expect(indivisible.starts!(115)).toEqual([30]);
  expect(paginate([indivisible],115).gaps[0]).toEqual({index:0,size:85});
 }finally{if(prior)Object.defineProperty(Range.prototype,'getClientRects',prior);else delete (Range.prototype as Partial<Range>).getClientRects;}
});
