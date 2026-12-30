import {afterEach,it,expect} from 'vitest';
import {Editor} from '@tiptap/core';
import {createExtensions} from '../src/writer/extensions';
import {editCellPadding,editCellBorders,editCellDirection,editTableRowHeight,editTableRowSplit} from '../src/writer/tableCommands';
import {exportDocx} from '../src/io/docx-export';
import {importDocx} from '../src/io/docx-import';
import {exportOdt} from '../src/io/odt-export';
import {importOdt} from '../src/io/odt-import';
import type {PMNode} from '../src/io/util';
let ed:Editor|undefined;
afterEach(()=>{ed?.destroy();ed=undefined;document.body.replaceChildren();});
function setup(){
 const root=document.body.appendChild(document.createElement('main'));
 const host=root.appendChild(document.createElement('div'));
 ed=new Editor({element:host,extensions:createExtensions(),content:'<table><tbody><tr><td><p>A</p></td><td><p>B</p></td></tr><tr><td><p>C</p></td><td><p>D</p></td></tr></tbody></table>'});
 let pos=-1;ed.state.doc.descendants((node,p)=>{if(pos<0&&node.type.name==='tableCell')pos=p;});
 ed.commands.setTextSelection(pos+2);
 return {root,e:ed};
}
function answer(root:HTMLElement,values:string[]){
 const form=root.querySelector<HTMLFormElement>('form[role=dialog]')!;
 expect(form).toBeTruthy();
 values.forEach((v,i)=>(form.elements.namedItem('f'+i) as HTMLInputElement).value=v);
 form.dispatchEvent(new Event('submit',{bubbles:true,cancelable:true}));
}
function attrs(e:Editor,kind:string){
 const a:Record<string,unknown>[]=[];e.state.doc.descendants(n=>{if(n.type.name===kind)a.push(n.attrs);});return a;
}
async function reopens(e:Editor,kind:string,expected:Record<string,unknown>){
 const doc=e.getJSON() as PMNode;
 for(const html of [(await importDocx(await exportDocx(doc))).html,(await importOdt(await exportOdt(doc))).html]){
  const copy=new Editor({extensions:createExtensions(),content:html});
  try{expect(attrs(copy,kind)[0]).toMatchObject(expected);}finally{copy.destroy();}
 }
}
it('P15-060: user edits all four cell margins, including zero, with undo and both native formats',async()=>{
 const {root,e}=setup();const pending=editCellPadding(e,root);
 answer(root,['6','8','0','12']);expect(await pending).toBe(true);
 const expected={cellPadding:{top:120,right:160,bottom:0,left:240}};
 expect(attrs(e,'tableCell')[0]).toMatchObject(expected);expect(attrs(e,'tableCell')[1].cellPadding).toBeNull();
 await reopens(e,'tableCell',expected);
 expect(e.commands.undo()).toBe(true);expect(attrs(e,'tableCell')[0].cellPadding).toBeNull();
 expect(e.commands.redo()).toBe(true);expect(attrs(e,'tableCell')[0]).toMatchObject(expected);
});
it('P15-061: edge editor preserves other edges and uses a native per-side border',async()=>{
 const {root,e}=setup();
 e.commands.setCellAttribute('cellBorders',{left:{style:'double',size:8,color:'112233'}});
 const p=editCellBorders(e,root);answer(root,['Góra','Przerywany','1.5','#445566']);expect(await p).toBe(true);
 const expected={cellBorders:{left:{style:'double',size:8,color:'112233'},top:{style:'dashed',size:12,color:'445566'}}};
 expect(attrs(e,'tableCell')[0]).toMatchObject(expected);
 await reopens(e,'tableCell',expected);
 expect(e.commands.undo()).toBe(true);expect((attrs(e,'tableCell')[0].cellBorders as Record<string,unknown>).top).toBeUndefined();
});
it('P15-062: cell direction is explicitly editable and a stale dialog cannot change a different cell',async()=>{
 const {root,e}=setup();const p=editCellDirection(e,root);answer(root,['Pionowy']);expect(await p).toBe(true);
 await reopens(e,'tableCell',{cellDirection:'vertical-rl'});
 const stale=editCellDirection(e,root);let second=-1,n=0;e.state.doc.descendants((node,pos)=>{if(node.type.name==='tableCell'&&++n===2)second=pos;});
 e.commands.setTextSelection(second+2);answer(root,['Poziomy']);expect(await stale).toBe(false);
 expect(attrs(e,'tableCell')[0].cellDirection).toBe('vertical-rl');expect(attrs(e,'tableCell')[1].cellDirection).toBeNull();
});
it('P15-063: row height can be exact, minimum, or automatic without changing the next row',async()=>{
 const {root,e}=setup();const p=editTableRowHeight(e,root);answer(root,['30','Dokładna']);expect(await p).toBe(true);
 await reopens(e,'tableRow',{rowHeight:600,rowHeightMode:'exact'});
 expect(attrs(e,'tableRow')[1].rowHeight).toBeNull();
 const q=editTableRowHeight(e,root);answer(root,['24','Minimalna']);expect(await q).toBe(true);
 expect(attrs(e,'tableRow')[0]).toMatchObject({rowHeight:480,rowHeightMode:'minimum'});
 const a=editTableRowHeight(e,root);answer(root,['','Minimalna']);expect(await a).toBe(true);
 expect(attrs(e,'tableRow')[0].rowHeight).toBeNull();
});
it('P15-064: row pagination control is editable and persists in native files, with undo',async()=>{
 const {root,e}=setup();const p=editTableRowSplit(e,root);answer(root,['Zezwalaj']);expect(await p).toBe(true);
 expect(attrs(e,'tableRow')[0].rowSplit).toBe(true);expect(attrs(e,'tableRow')[1].rowSplit).not.toBe(true);
 await reopens(e,'tableRow',{rowSplit:true});
 expect(e.commands.undo()).toBe(true);expect(attrs(e,'tableRow')[0].rowSplit).not.toBe(true);
});
