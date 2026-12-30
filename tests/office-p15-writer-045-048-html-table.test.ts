import {it,expect} from 'vitest';
import {Editor} from '@tiptap/core';
import StarterKit from '@tiptap/starter-kit';
import {TableKit} from '@tiptap/extension-table';
import {CellFormat} from '../src/writer/nodes';
import {exportDocx} from '../src/io/docx-export';
import {importDocx} from '../src/io/docx-import';
import {exportOdt} from '../src/io/odt-export';
import {importOdt} from '../src/io/odt-import';
import type {PMNode} from '../src/io/util';
const ed=(content:string)=>new Editor({extensions:[StarterKit,TableKit,CellFormat],content});
const table=(td:string,tr='')=>'<table><tbody><tr '+tr+'><td '+td+'><p>Cell</p></td></tr></tbody></table>';
function attrs(editor:Editor,type:string){
 let found:Record<string,unknown>|undefined;
 editor.state.doc.descendants(n=>{if(!found&&n.type.name===type)found={...n.attrs};});
 expect(found).toBeDefined();return found!;
}
async function check(source:string,type:string,expected:Record<string,unknown>){
 const editor=ed(source);
 try{
  expect(attrs(editor,type)).toMatchObject(expected);
  const doc=editor.getJSON() as PMNode;
  const outputs=[(await importDocx(await exportDocx(doc))).html,(await importOdt(await exportOdt(doc))).html];
  for(const html of outputs){
   const restored=ed(html);try{expect(attrs(restored,type)).toMatchObject(expected);}finally{restored.destroy();}
  }
 }finally{editor.destroy();}
}
it('P15-045 external HTML retains independent absolute cell padding including zero in DOCX and ODT',async()=>{
 await check(table('style="padding-top:8pt;padding-right:10pt;padding-bottom:0px;padding-left:12pt"'),'tableCell',{cellPadding:{top:160,right:200,bottom:0,left:240}});
 const editor=ed(table('style="padding-left:10%;padding-top:3em"'));
 try{expect(attrs(editor,'tableCell').cellPadding).toBeNull();}finally{editor.destroy();}
});
it('P15-046 external HTML retains independent native border styles and explicit none',async()=>{
 const source=table('style="border-top:1pt dashed #112233;border-left:none;border-bottom:1.5pt double #445566"');
 const editor=ed(source);
 try{
  const b=attrs(editor,'tableCell').cellBorders as Record<string,unknown>;
  expect(b).toMatchObject({top:{style:'dashed',size:8,color:'112233'},left:{style:'none',size:0,color:'auto'},bottom:{style:'double',size:12,color:'445566'}});
  const doc=editor.getJSON() as PMNode;
  for(const html of [(await importDocx(await exportDocx(doc))).html,(await importOdt(await exportOdt(doc))).html]){
   const restored=ed(html);try{expect(attrs(restored,'tableCell').cellBorders).toMatchObject(b);}finally{restored.destroy();}
  }
 }finally{editor.destroy();}
});
it('P15-047 HTML row height is a minimum, including legacy pixel height, not a forced exact height',async()=>{
 await check(table('','style="height:40px"'),'tableRow',{rowHeight:600,rowHeightMode:'minimum'});
 const editor=ed(table('','height="40"'));try{expect(attrs(editor,'tableRow')).toMatchObject({rowHeight:600,rowHeightMode:'minimum'});}finally{editor.destroy();}
});
it('P15-048 explicit HTML row split permission survives native export and avoids inventing it on avoid',async()=>{
 await check(table('','style="page-break-inside:auto"'),'tableRow',{rowSplit:true});
 const editor=ed(table('','style="page-break-inside:avoid"'));try{expect(attrs(editor,'tableRow').rowSplit).toBeNull();}finally{editor.destroy();}
});
