import {it,expect,afterEach,vi} from 'vitest';
import {Editor} from '@tiptap/core';
import {CellSelection} from '@tiptap/pm/tables';
import {createExtensions} from '../src/writer/extensions';
import {insertRef,listBookmarks,refTargets} from '../src/writer/fields';
import {insertPageBreak} from '../src/writer/nodes';
import {mountFormatPainter,mountRuler} from '../src/writer/everyday';
import {parseEq,eqHtml} from '../src/writer/equation';
let editor:Editor|undefined;
afterEach(()=>{editor?.destroy();editor=undefined;document.body.replaceChildren();vi.restoreAllMocks();});
function open(content:string){
 const root=document.body.appendChild(document.createElement('main')),host=root.appendChild(document.createElement('div'));
 editor=new Editor({element:host,extensions:createExtensions(),content});return {e:editor,root};
}
it('P19-021: two hidden reference destinations created in the same time/random slot remain independent',()=>{
 const {e}=open('<h1>First</h1><h1>Second</h1><p>Refs: </p>');
 vi.spyOn(Date,'now').mockReturnValue(123456);vi.spyOn(Math,'random').mockReturnValue(0);
 e.commands.setTextSelection(e.state.doc.content.size-1);insertRef(e,refTargets(e.state.doc).find(x=>x.title==='First')!);
 e.commands.setTextSelection(e.state.doc.content.size-1);insertRef(e,refTargets(e.state.doc).find(x=>x.title==='Second')!);
 const names=listBookmarks(e.state.doc).filter(b=>b.name.startsWith('_Ref'));
 expect(names.map(x=>x.text)).toEqual(['First','Second']);expect(new Set(names.map(x=>x.name)).size).toBe(2);
 const fields:string[]=[];e.state.doc.descendants(n=>{if(n.type.name==='xref')fields.push(String(n.attrs.target));});
 expect(fields).toEqual(names.map(x=>x.name));
});
it('P19-022: inserting a page break after selected structural block preserves that block and places caret in the following paragraph',()=>{
 const {e}=open('<p>Before</p><div data-toc></div><p>After</p>');
 e.commands.setNodeSelection(e.state.doc.firstChild!.nodeSize);expect(insertPageBreak(e)).toBe(true);
 const names=Array.from({length:e.state.doc.childCount},(_,i)=>e.state.doc.child(i).type.name);
 expect(names.slice(0,5)).toEqual(['paragraph','toc','pageBreak','paragraph','paragraph']);
 expect(e.state.doc.textContent).toBe('BeforeAfter');expect(e.state.selection.$from.parent.type.name).toBe('paragraph');
 expect(e.state.selection.$from.parent.content.size).toBe(0);
 expect(e.commands.undo()).toBe(true);expect(e.state.doc.child(1).type.name).toBe('toc');expect(e.state.doc.textContent).toBe('BeforeAfter');
});
it('P19-023: format painter uses first selected cell text format rather than empty structural-row attributes',async()=>{
 const {e,root}=open('<table><tr><td><p dir="rtl" data-p-bg="#336699"><strong>Alpha</strong></p></td><td><p>Beta</p></td></tr></table><p>Target</p>');
 const cells:number[]=[];let target=0;e.state.doc.descendants((node,pos)=>{if(node.type.name==='tableCell')cells.push(pos);if(node.type.name==='paragraph'&&node.textContent==='Target')target=pos+1;});
 e.view.dispatch(e.state.tr.setSelection(CellSelection.create(e.state.doc,cells[0],cells[1])));
 const button=root.appendChild(document.createElement('button')),p=mountFormatPainter(e,button,()=>{});p.toggle();expect(p.active()).toBe(true);
 e.commands.setTextSelection({from:target,to:target+6});e.view.dom.dispatchEvent(new MouseEvent('mouseup',{bubbles:true}));
 await vi.waitFor(()=>expect(p.active()).toBe(false));
 const n=e.state.doc.lastChild!;expect(n.attrs).toMatchObject({direction:'rtl',pbg:'#336699'});expect(n.firstChild!.marks.some(m=>m.type.name==='bold')).toBe(true);
});
const pointer=(type:string,x:number)=>{const event=new MouseEvent(type,{bubbles:true,cancelable:true,button:0,clientX:x});Object.defineProperty(event,'pointerId',{value:1});return event;};
it('P19-024: a completed ruler drag is a single undoable change; cancel leaves the model untouched',()=>{
 // jsdom has no layout engine. Supply only geometry; use actual ProseMirror undo.
 const rect={width:1,height:16,left:0,right:1,top:0,bottom:16,x:0,y:0,toJSON:()=>({})} as DOMRect;
 const oldRects=Object.getOwnPropertyDescriptor(Range.prototype,'getClientRects'),oldRect=Object.getOwnPropertyDescriptor(Range.prototype,'getBoundingClientRect');
 Object.defineProperty(Range.prototype,'getClientRects',{configurable:true,value:()=>[rect]});Object.defineProperty(Range.prototype,'getBoundingClientRect',{configurable:true,value:()=>rect});
 try {
 const {e,root}=open('<p>Text</p>');const sheet=root.appendChild(document.createElement('section'));
 const ruler=mountRuler(e,sheet,()=>({width:400,ml:20,mr:20,mt:20,cm:20})),r=sheet.querySelector<HTMLElement>('.ruler')!;
 Object.defineProperty(r,'offsetParent',{value:sheet});vi.spyOn(r,'getBoundingClientRect').mockReturnValue({width:400,left:0,right:400,height:20,top:0,bottom:20,x:0,y:0,toJSON:()=>({})} as DOMRect);ruler.layout();
 const marker=r.querySelector('.r-left')!;const before=e.getJSON();
 marker.dispatchEvent(pointer('pointerdown',20));r.dispatchEvent(pointer('pointermove',60));r.dispatchEvent(pointer('pointermove',100));
 expect(e.getJSON()).toEqual(before);r.dispatchEvent(pointer('pointercancel',100));expect(e.getJSON()).toEqual(before);
 marker.dispatchEvent(pointer('pointerdown',20));r.dispatchEvent(pointer('pointermove',60));r.dispatchEvent(pointer('pointermove',100));r.dispatchEvent(pointer('pointerup',100));
 expect(e.state.doc.firstChild!.attrs.indentLeft).toBe(4);expect(e.commands.undo()).toBe(true);expect(e.getJSON()).toEqual(before);
 } finally {if(oldRects)Object.defineProperty(Range.prototype,'getClientRects',oldRects);else Reflect.deleteProperty(Range.prototype,'getClientRects');if(oldRect)Object.defineProperty(Range.prototype,'getBoundingClientRect',oldRect);else Reflect.deleteProperty(Range.prototype,'getBoundingClientRect');}
});
it('P19-025: incomplete fractions/scripts remain literal rather than producing invalid empty Office math nodes',()=>{
 for(const src of ['a/','x^','x_', 'a/-','(a/)', 'x^+ ', 'a//b']){expect(parseEq(src)).toEqual({k:'t',s:src});expect(eqHtml(parseEq(src))).toBe(src);}
 expect(parseEq('a/-b')).toMatchObject({k:'seq',c:[{k:'f'}]});expect(parseEq('x^(-2)')).toMatchObject({k:'seq',c:[{k:'sup'}]});
});
