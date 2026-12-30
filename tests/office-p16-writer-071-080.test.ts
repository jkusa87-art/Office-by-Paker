import {it,expect} from 'vitest';
import {Editor} from '@tiptap/core';
import StarterKit from '@tiptap/starter-kit';
import {TableKit} from '@tiptap/extension-table';
import {CellSelection} from '@tiptap/pm/tables';
import JSZip from 'jszip';
import {CellFormat} from '../src/writer/nodes';
import {selectTablePart,operateTable,convertTableToText,convertTextToTable} from '../src/writer/tableOperations';
import {transformTable,tableToParagraphs,paragraphsToTable,simpleGrid} from '../src/writer/tableOperationsModel';
import {exportDocx} from '../src/io/docx-export';
import {exportOdt} from '../src/io/odt-export';
import type {PMNode} from '../src/io/util';

const paragraph=(text:string):PMNode=>({type:'paragraph',content:text?[{type:'text',text}]:[]});
const cell=(text:string,header=false):PMNode=>({type:header?'tableHeader':'tableCell',content:[paragraph(text)]});
const table=(rows:string[][]):PMNode=>({type:'table',content:rows.map((r,i)=>({type:'tableRow',content:r.map(v=>cell(v,i===0))}))});
const values=(t:PMNode)=>simpleGrid(t)!.map(r=>r.map(c=>c.content![0].content?.map(n=>n.text??'').join('')??''));
const sample=()=>table([['Nazwa','Liczba'],['B','10'],['A','2'],['C','2'],['D','']]);
const edit=(t:PMNode)=>new Editor({extensions:[StarterKit,TableKit,CellFormat],content:{type:'doc',content:[t]}});
const at=(editor:Editor,r:number,c:number)=>{
 let row=-1,col=-1,p=-1;
 editor.state.doc.descendants((node,pos)=>{if(node.type.name==='tableRow'){row++;col=-1;}if(['tableCell','tableHeader'].includes(node.type.name)){col++;if(row===r&&col===c)p=pos+2;}});
 expect(p).toBeGreaterThan(0);editor.commands.setTextSelection(p);
};
const root=()=>document.createElement('div');
const native=async(bytes:Uint8Array,name:string)=>new DOMParser().parseFromString(await (await JSZip.loadAsync(bytes)).file(name)!.async('string'),'application/xml');
const W='http://schemas.openxmlformats.org/wordprocessingml/2006/main',S='urn:oasis:names:tc:opendocument:xmlns:style:1.0';

it('P16-071 select row, column and whole table using CellSelection',()=>{
 const ed=edit(sample());try{
  at(ed,1,1);expect(selectTablePart(ed,'row')).toBe(true);
  expect(ed.state.selection instanceof CellSelection).toBe(true);
  expect((ed.state.selection as CellSelection).isRowSelection()).toBe(true);
  at(ed,1,1);expect(selectTablePart(ed,'column')).toBe(true);expect((ed.state.selection as CellSelection).isColSelection()).toBe(true);
  at(ed,1,1);expect(selectTablePart(ed,'all')).toBe(true);expect((ed.state.selection as CellSelection).isRowSelection()).toBe(true);expect((ed.state.selection as CellSelection).isColSelection()).toBe(true);
 }finally{ed.destroy();}
});
it('P16-072 sort data records numerically, stable ties, keep headings and blanks',()=>{
 const t=sample();const asc=transformTable(t,{row:2,column:1},'sort-asc')!;
 expect(values(asc.table).map(r=>r[0])).toEqual(['Nazwa','A','C','B','D']);
 expect(asc.row).toBe(1);expect(values(t).map(r=>r[0])).toEqual(['Nazwa','B','A','C','D']);
 const desc=transformTable(t,{row:2,column:1},'sort-desc')!;
 expect(values(desc.table).map(r=>r[0])).toEqual(['Nazwa','B','A','C','D']);
 const ed=edit(t);try{at(ed,2,1);expect(operateTable(ed,root(),'sort-asc')).toBe(true);expect(values(ed.getJSON().content![0] as PMNode)).toEqual(values(asc.table));ed.commands.undo();expect(values(ed.getJSON().content![0] as PMNode)).toEqual(values(t));}finally{ed.destroy();}
});
it('P16-073 distribute widths and export matching native DOCX/ODT grid widths',async()=>{
 const t=transformTable(sample(),{row:1,column:1},'equal-width',400)!.table;
 expect(simpleGrid(t)!.every(r=>r.every(c=>c.attrs?.colwidth[0]===200))).toBe(true);
 const doc={type:'doc',content:[t]};const w=await native(await exportDocx(doc),'word/document.xml'),o=await native(await exportOdt(doc),'content.xml');
 expect(Array.from(w.getElementsByTagNameNS(W,'gridCol'),e=>e.getAttributeNS(W,'w'))).toEqual(['3000','3000']);
 expect(Array.from(o.getElementsByTagNameNS(S,'table-column-properties'),e=>e.getAttributeNS(S,'column-width'))).toEqual(['5.2917cm','5.2917cm']);
});
it('P16-074 distribute row minimum heights and export native row rules',async()=>{
 const t=transformTable(sample(),{row:1,column:0},'equal-height',600)!.table;
 expect(t.content!.every(r=>r.attrs?.rowHeight===600&&r.attrs?.rowHeightMode==='minimum')).toBe(true);
 const doc={type:'doc',content:[t]};const w=await native(await exportDocx(doc),'word/document.xml'),o=await native(await exportOdt(doc),'content.xml');
 expect(Array.from(w.getElementsByTagNameNS(W,'trHeight'),e=>e.getAttributeNS(W,'val'))).toEqual(Array(5).fill('600'));
 expect(Array.from(w.getElementsByTagNameNS(W,'trHeight'),e=>e.getAttributeNS(W,'hRule')).every(v=>v==='atLeast')).toBe(true);
 expect(Array.from(o.getElementsByTagNameNS(S,'table-row-properties')).some(e=>e.getAttributeNS(S,'min-row-height')==='30pt')).toBe(true);
});
it('P16-075 duplicate row with cell formatting, reject bookmark ID duplication',()=>{
 const t=sample();t.content![1].content![0].attrs={bg:'#aabbcc'};
 const res=transformTable(t,{row:1,column:0},'duplicate-row')!;
 expect(values(res.table).map(r=>r[0])).toEqual(['Nazwa','B','B','A','C','D']);
 expect(res.table.content![2].content![0].attrs?.bg).toBe('#aabbcc');expect(res.row).toBe(2);
 t.content![1].content![0].content![0].content![0].marks=[{type:'bookmark',attrs:{name:'one'}}];expect(transformTable(t,{row:1,column:0},'duplicate-row')).toBeNull();
});
it('P16-076 duplicate column including heading cells and preserve text formatting',()=>{
 const t=sample();const marked=t.content![1].content![1].content![0].content![0];marked.marks=[{type:'bold'}];
 const res=transformTable(t,{row:1,column:1},'duplicate-column')!;
 expect(values(res.table)[1]).toEqual(['B','10','10']);
 expect(res.table.content![0].content![2].type).toBe('tableHeader');expect(res.table.content![1].content![2].content![0].content![0].marks).toEqual([{type:'bold'}]);
});
it('P16-077 move whole rows without crossing heading/body boundary',()=>{
 const t=sample();expect(transformTable(t,{row:1,column:0},'row-up')).toBeNull();
 const moved=transformTable(t,{row:2,column:1},'row-up')!;
 expect(values(moved.table).map(r=>r[0])).toEqual(['Nazwa','A','B','C','D']);
 expect(values(transformTable(moved.table,{row:1,column:1},'row-down')!.table)).toEqual(values(t));
});
it('P16-078 move complete columns, protect merged geometry',()=>{
 const t=sample();const moved=transformTable(t,{row:1,column:0},'column-right')!;
 expect(values(moved.table)[0]).toEqual(['Liczba','Nazwa']);expect(values(moved.table)[1]).toEqual(['10','B']);
 expect(values(transformTable(moved.table,{row:1,column:1},'column-left')!.table)).toEqual(values(t));
 t.content![1].content![0].attrs={colspan:2};expect(transformTable(t,{row:1,column:0},'column-right')).toBeNull();
});
it('P16-079 table to tabular text preserves inline marks, refuses ambiguous content',()=>{
 const t=table([['a','b'],['c','']]);t.content![0].content![0].content![0].content![0].marks=[{type:'bold'}];
 const out=tableToParagraphs(t)!;expect(out[0].content).toEqual([{type:'text',text:'a',marks:[{type:'bold'}]},{type:'text',text:'\t'},{type:'text',text:'b'}]);
 expect(out[1].content?.map(n=>n.text).join('')).toBe('c\t');
 const ed=edit(t);try{at(ed,1,0);expect(convertTableToText(ed,root())).toBe(true);expect(ed.state.doc.firstChild?.type.name).toBe('paragraph');expect(ed.state.doc.firstChild?.textContent).toBe('a\tb');}finally{ed.destroy();}
 t.content![0].content![0].content!.push(paragraph('second'));expect(tableToParagraphs(t)).toBeNull();
});
it('P16-080 tab-delimited full paragraphs to table retain empty cells and marks',()=>{
 const source=[{type:'paragraph',content:[{type:'text',text:'a\tb',marks:[{type:'bold'}]}]},paragraph('c\t')];
 const t=paragraphsToTable(source)!;expect(values(t)).toEqual([['a','b'],['c','']]);expect(t.content![0].content![1].content![0].content![0].marks).toEqual([{type:'bold'}]);
 expect(paragraphsToTable([paragraph('a\tb'),paragraph('row')])).toBeNull();
 const ed=new Editor({extensions:[StarterKit,TableKit,CellFormat],content:{type:'doc',content:source}});try{ed.commands.selectAll();expect(convertTextToTable(ed,root())).toBe(true);expect(values(ed.getJSON().content![0] as PMNode)).toEqual([['a','b'],['c','']]);}finally{ed.destroy();}
});
