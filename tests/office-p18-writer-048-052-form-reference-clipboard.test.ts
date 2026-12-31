import {it,expect,afterEach,vi} from 'vitest';
import {Editor} from '@tiptap/core';
import {CellSelection} from '@tiptap/pm/tables';
import {createExtensions} from '../src/writer/extensions';
import {findFields,fillFieldsDialog,nextField} from '../src/writer/formfields';
import {COMPLEX_REF,refreshDocumentFields} from '../src/writer/fields';
import {tableClipboardText} from '../src/writer/clipboard';
let editor:Editor|undefined;
afterEach(()=>{editor?.destroy();editor=undefined;document.body.replaceChildren();vi.restoreAllMocks();});
function open(content:any){
 const root=document.body.appendChild(document.createElement('main')),host=root.appendChild(document.createElement('div'));
 editor=new Editor({element:host,extensions:createExtensions(),content});
 // JSDOM cannot measure text ranges; real selection and command handling
 // remain active while scrollIntoView receives deterministic coordinates.
 vi.spyOn(editor.view,'coordsAtPos').mockReturnValue({left:0,right:0,top:0,bottom:0});
 return {e:editor,root};
}
function submit(root:HTMLElement,values:string[]){
 const form=root.querySelector<HTMLFormElement>('form.fillfields')!;
 values.forEach((v,i)=>form.querySelectorAll('input')[i].value=v);
 form.dispatchEvent(new Event('submit',{bubbles:true,cancelable:true}));
}
it('P18-048: form replacements retain a whole placeholder bookmark/comment and refuse partial annotation atomically',()=>{
 const {e,root}=open('<p><span data-bm="Name"><span data-comment-id="comment1" data-comment="Check name"><strong>[wpisz: imię]</strong></span></span> / [wpisz: miasto]</p>');
 const toast=vi.fn();fillFieldsDialog(root,e,toast);submit(root,['Ala','Kraków']);
 expect(e.state.doc.textContent).toBe('Ala / Kraków');
 const marked=e.state.doc.firstChild!.firstChild!;
 expect(marked.marks.map(m=>m.type.name)).toEqual(expect.arrayContaining(['bookmark','comment','bold']));
 expect(marked.marks.find(m=>m.type.name==='bookmark')?.attrs.name).toBe('Name');
 expect(marked.marks.find(m=>m.type.name==='comment')?.attrs.id).toBe('comment1');
 e.commands.setContent('<p>[wpisz: a] / [wpisz: <span data-comment-id="partial" data-comment="fragment">b</span>]</p>');
 const before=e.getJSON();fillFieldsDialog(root,e,toast);submit(root,['Alpha','Beta']);
 expect(e.getJSON()).toEqual(before);expect(root.querySelector('.fillfields')).toBeTruthy();expect(toast.mock.calls.at(-1)?.[1]).toContain('Nie wstawiono żadnego pola');
});
it('P18-049: Shift-F4 navigates to the previous placeholder and wraps back from the first to the last',()=>{
 const {e}=open('<p>[wpisz: A] / [wpisz: B] / [wpisz: C]</p>');
 const hits=findFields(e.state.doc);e.commands.setTextSelection(hits[1]);
 const previous=()=>e.view.dom.dispatchEvent(new KeyboardEvent('keydown',{key:'F4',code:'F4',shiftKey:true,bubbles:true,cancelable:true}));
 expect(previous()).toBe(false); // actual key event is handled/prevented by the keymap
 expect([e.state.selection.from,e.state.selection.to]).toEqual([hits[0].from,hits[0].to]);
 previous();
 expect([e.state.selection.from,e.state.selection.to]).toEqual([hits[2].from,hits[2].to]);
});
it('P18-050: F4 and backward navigation select a placeholder containing the caret before moving to adjacent fields',()=>{
 const {e}=open('<p>[wpisz: A] / [wpisz: B] / [wpisz: C]</p>');const hits=findFields(e.state.doc);
 e.commands.setTextSelection(hits[1].from+3);expect(nextField(e)).toBe(3);
 expect([e.state.selection.from,e.state.selection.to]).toEqual([hits[1].from,hits[1].to]);
 nextField(e);expect(e.state.selection.from).toBe(hits[2].from);
 e.commands.setTextSelection(hits[1].from+3);nextField(e,true);expect(e.state.selection.from).toBe(hits[1].from);
 nextField(e,true);expect(e.state.selection.from).toBe(hits[0].from);
});
it('P18-051: a too-deep reference cannot poison independently short trailing references, even after warming the cache from the tail',()=>{
 const {e}=open('<p>Initial</p>');
 const bm=(name:string)=>({type:'bookmark',attrs:{name}});
 const ref=(target:string,marks?:any[])=>({type:'xref',attrs:{target,text:''},marks});
 const sources=Array.from({length:66},(_,i)=>({type:'paragraph',content:i===65?[{type:'text',text:'leaf',marks:[bm('S65')]}]:[ref('S'+(i+1),[bm('S'+i)])]}));
 for(const refs of [[ref('S0'),ref('S64'),ref('S50')],[ref('S50'),ref('S64'),ref('S0')]]){
  const doc=e.schema.nodeFromJSON({type:'doc',content:[{type:'paragraph',content:refs},...sources]});
  const refreshed=refreshDocumentFields(doc);
  const values:Record<string,string>={};refreshed.firstChild!.forEach(n=>values[n.attrs.target]=n.attrs.text);
  expect(values).toEqual({S0:COMPLEX_REF,S64:'leaf',S50:'leaf'});
  expect(refreshDocumentFields(refreshed).eq(refreshed)).toBe(true);
 }
});
it('P18-052: plain TSV copies only live cells, including inserted text and quoted line breaks, without modifying tracked revisions in the source',()=>{
 const {e}=open({type:'doc',content:[{type:'table',content:[{type:'tableRow',content:[
  {type:'tableCell',content:[{type:'paragraph',content:[{type:'text',text:'Live '},{type:'text',text:'deleted ',marks:[{type:'deletion'}]},{type:'text',text:'new',marks:[{type:'insertion'}]},{type:'hardBreak'},{type:'text',text:'"line"'}]}]},
  {type:'tableCell',content:[{type:'paragraph',content:[{type:'text',text:'gone',marks:[{type:'deletion'}]}]}]}
 ]}]}]});
 const positions:number[]=[];e.state.doc.descendants((n,pos)=>{if(n.type.name==='tableCell')positions.push(pos);});
 const sel=CellSelection.create(e.state.doc,positions[0],positions[1]),slice=sel.content(),original=e.getJSON();
 expect(tableClipboardText(slice)).toBe('"Live new\n""line"""\t');expect(e.getJSON()).toEqual(original);expect(e.state.doc.textContent).toContain('deleted');
});
