import {afterEach,it,expect} from 'vitest';
import {Editor} from '@tiptap/core';
import {CellSelection} from '@tiptap/pm/tables';
import {createExtensions} from '../src/writer/extensions';
import {editCellPadding,editCellBorders,editCellDirection,editTableRowHeight,editTableRowSplit} from '../src/writer/tableCommands';
let editor:Editor|undefined;
afterEach(()=>{editor?.destroy();editor=undefined;document.body.replaceChildren();});
function setup(cells:Record<string,unknown>[]=[],rows:Record<string,unknown>[]=[]){
 const root=document.body.appendChild(document.createElement('main')),host=root.appendChild(document.createElement('div'));
 const ed=editor=new Editor({element:host,extensions:createExtensions(),content:'<table><tbody><tr><td><p>A</p></td><td><p>B</p></td></tr><tr><td><p>C</p></td><td><p>D</p></td></tr></tbody></table>'});
 const tr=ed.state.tr, positions:number[]=[];let c=0,r=0;
 ed.state.doc.descendants((node,pos)=>{
  const patch=node.type.name==='tableCell'?(positions.push(pos),cells[c++]):node.type.name==='tableRow'?rows[r++]:undefined;
  if(patch)tr.setNodeMarkup(pos,undefined,{...node.attrs,...patch});
 });
 tr.setSelection(CellSelection.create(tr.doc,positions[0],positions[3]));
 ed.view.dispatch(tr.setMeta('addToHistory',false));
 return {root,ed};
}
function values(root:HTMLElement){
 const form=root.querySelector<HTMLFormElement>('form[role=dialog]')!;expect(form).toBeTruthy();
 return [...form.elements].filter(x=>/^f\d+$/.test((x as HTMLInputElement).name)).map(x=>(x as HTMLInputElement).value);
}
function answer(root:HTMLElement,patch:Record<number,string>={}){
 const form=root.querySelector<HTMLFormElement>('form[role=dialog]')!;
 for(const [i,v] of Object.entries(patch))(form.elements.namedItem('f'+i) as HTMLInputElement).value=v;
 form.dispatchEvent(new Event('submit',{bubbles:true,cancelable:true}));
}
function attrs(ed:Editor,kind:string,key:string){const out:unknown[]=[];ed.state.doc.descendants(n=>{if(n.type.name===kind)out.push(n.attrs[key]);});return out;}
const border=(style:string,size:number,color:string)=>({style,size,color});
it('P18-038: mixed cell padding changes only the edited side, honors zero and explicit reset, and undoes together',async()=>{
 const {root,ed}=setup([{cellPadding:{top:80,left:60}},{cellPadding:{top:120,left:70}},{cellPadding:{top:0,left:80}},{cellPadding:{left:90}}]);
 const before=attrs(ed,'tableCell','cellPadding');
 const q=editCellPadding(ed,root);expect(values(root)).toEqual(['Bez zmian','','','Bez zmian']);answer(root,{1:'0'});expect(await q).toBe(true);
 expect(attrs(ed,'tableCell','cellPadding')).toEqual([{top:80,left:60,right:0},{top:120,left:70,right:0},{top:0,left:80,right:0},{left:90,right:0}]);
 expect(ed.commands.undo()).toBe(true);expect(attrs(ed,'tableCell','cellPadding')).toEqual(before);
 const reset=editCellPadding(ed,root);answer(root,{3:''});expect(await reset).toBe(true);expect(attrs(ed,'tableCell','cellPadding')).toEqual([{top:80},{top:120},{top:0},null]);
});
it('P18-039: changing one border component on a different edge preserves mixed style and size, disabled edges stay disabled',async()=>{
 const disabled=border('none',0,'auto');
 const {root,ed}=setup([{cellBorders:{top:border('single',4,'112233'),left:border('double',8,'223344')}},{cellBorders:{left:border('dotted',12,'334455')}},{cellBorders:{left:disabled}},{bd:'none'}]);
 const before=ed.getJSON();const unchanged=editCellBorders(ed,root);expect(values(root)).toEqual(['Góra','Bez zmian','Bez zmian','Bez zmian']);answer(root,{0:'Lewa'});expect(await unchanged).toBe(true);expect(ed.getJSON()).toEqual(before);
 const change=editCellBorders(ed,root);answer(root,{0:'Lewa',3:'#AABBCC'});expect(await change).toBe(true);
 expect(attrs(ed,'tableCell','cellBorders')).toEqual([{top:border('single',4,'112233'),left:border('double',8,'AABBCC')},{left:border('dotted',12,'AABBCC')},{left:disabled},null]);
 expect(attrs(ed,'tableCell','bd')[3]).toBe('none');
 const invalid=editCellBorders(ed,root);const stable=ed.getJSON();answer(root,{0:'Lewa',2:'NaN'});expect(await invalid).toBe(false);expect(ed.getJSON()).toEqual(stable);
});
it('P18-040: mixed cell writing directions allow an unchanged selection and an explicit default reset',async()=>{
 const {root,ed}=setup([{cellDirection:'vertical-rl'},{cellDirection:'horizontal-tb'},{},{}]);
 const original=ed.getJSON();const p=editCellDirection(ed,root);expect(values(root)).toEqual(['Bez zmian']);answer(root);expect(await p).toBe(true);expect(ed.getJSON()).toEqual(original);
 const reset=editCellDirection(ed,root);answer(root,{0:'Domyślny'});expect(await reset).toBe(true);expect(attrs(ed,'tableCell','cellDirection')).toEqual([null,null,null,null]);
});
it('P18-041: mixed row heights and modes can be edited independently without losing the other property',async()=>{
 const {root,ed}=setup([],[{rowHeight:600,rowHeightMode:'exact'},{rowHeight:480,rowHeightMode:'minimum'}]);
 const original=ed.getJSON();const p=editTableRowHeight(ed,root);expect(values(root)).toEqual(['Bez zmian','Bez zmian']);answer(root);expect(await p).toBe(true);expect(ed.getJSON()).toEqual(original);
 const q=editTableRowHeight(ed,root);answer(root,{1:'Dokładna'});expect(await q).toBe(true);expect(attrs(ed,'tableRow','rowHeight')).toEqual([600,480]);expect(attrs(ed,'tableRow','rowHeightMode')).toEqual(['exact','exact']);
 expect(ed.commands.undo()).toBe(true);const h=editTableRowHeight(ed,root);answer(root,{0:'36'});expect(await h).toBe(true);expect(attrs(ed,'tableRow','rowHeight')).toEqual([720,720]);expect(attrs(ed,'tableRow','rowHeightMode')).toEqual(['exact','minimum']);
});
it('P18-042: opening a mixed row split dialog does not silently forbid splitting existing rows',async()=>{
 const {root,ed}=setup([],[{rowSplit:true},{rowSplit:null}]);const before=ed.getJSON();
 const p=editTableRowSplit(ed,root);expect(values(root)).toEqual(['Bez zmian']);answer(root);expect(await p).toBe(true);expect(ed.getJSON()).toEqual(before);
 const q=editTableRowSplit(ed,root);answer(root,{0:'Zezwalaj'});expect(await q).toBe(true);expect(attrs(ed,'tableRow','rowSplit')).toEqual([true,true]);
 expect(ed.commands.undo()).toBe(true);expect(attrs(ed,'tableRow','rowSplit')).toEqual([true,null]);
});
