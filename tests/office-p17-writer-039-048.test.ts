import {it,expect,afterEach} from 'vitest';
import {Editor} from '@tiptap/core';
import JSZip from 'jszip';
import {createExtensions} from '../src/writer/extensions';
import {editTableLayout} from '../src/writer/tableCommands';
import {exportDocx} from '../src/io/docx-export';
import {importDocx} from '../src/io/docx-import';
import {exportOdt} from '../src/io/odt-export';
import {importOdt} from '../src/io/odt-import';
import {tableLayout,tablePreferredPercent,tableWidthValue,type TableLayout} from '../src/io/table-layout';
import type {PMNode} from '../src/io/util';
let editor:Editor|undefined;
afterEach(()=>{editor?.destroy();editor=undefined;document.body.replaceChildren();});
const doc=(attrs:TableLayout):PMNode=>({type:'doc',content:[{type:'table',attrs,content:[{type:'tableRow',content:[
 {type:'tableCell',attrs:{colwidth:[120]},content:[{type:'paragraph',content:[{type:'text',text:'Alpha'}]}]},
 {type:'tableCell',attrs:{colwidth:[80]},content:[{type:'paragraph',content:[{type:'text',text:'Beta'}]}]},
]}]}]});
async function rt(attrs:TableLayout){
 const a=await exportDocx(doc(attrs)),b=await exportOdt(doc(attrs));
 const az=await JSZip.loadAsync(a),bz=await JSZip.loadAsync(b);
 return {w:(await importDocx(a)).html,o:(await importOdt(b)).html,
  wx:await az.file('word/document.xml')!.async('string'),ox:await bz.file('content.xml')!.async('string')};
}
function both(q:{w:string;o:string},name:string,v:string){
 expect(q.w).toContain(name+'="'+v+'"');expect(q.o).toContain(name+'="'+v+'"');
}
it('P17-039 preserves table-level alignment in both native formats and edits with one Undo',async()=>{
 const q=await rt({tableAlign:'center'});both(q,'data-table-align','center');
 expect(q.wx).toMatch(/<w:jc w:val="center"/);expect(q.ox).toContain('table:align="center"');
 const root=document.body.appendChild(document.createElement('main')),host=root.appendChild(document.createElement('div'));
 editor=new Editor({element:host,extensions:createExtensions(),content:'<table><tbody><tr><td><p>A</p></td></tr></tbody></table>'});
 let pos=-1;editor.state.doc.descendants((node,p)=>{if(pos<0&&node.type.name==='tableCell')pos=p;});
 editor.commands.setTextSelection(pos+2);
 const pending=editTableLayout(editor,root);
 const form=root.querySelector<HTMLFormElement>('form[role=dialog]')!;
 expect(form).toBeTruthy();
 ['Prawo','Stała (pt)','220','10','Tak','Nie','','Nie','Nie','',''].forEach((v,i)=>(form.elements.namedItem('f'+i) as HTMLInputElement).value=v);
 form.dispatchEvent(new Event('submit',{bubbles:true,cancelable:true}));
 expect(await pending).toBe(true);
 expect(editor.state.doc.firstChild?.attrs).toMatchObject({tableAlign:'right',tableWidthMode:'fixed',tableWidth:4400,tableIndent:200,tableAutoFit:true});
 expect(editor.getHTML()).toContain('data-table-align="right"');
 expect(host.querySelector('table')?.getAttribute('data-table-align')).toBe('right');
 expect(editor.commands.undo()).toBe(true);expect(editor.state.doc.firstChild?.attrs.tableAlign).toBeNull();
 expect(editor.commands.redo()).toBe(true);expect(editor.state.doc.firstChild?.attrs.tableAlign).toBe('right');
});
it('P17-040 preserves preferred absolute width and proportional grid sizes',async()=>{
 const q=await rt({tableWidthMode:'fixed',tableWidth:4500});both(q,'data-table-width','4500');both(q,'data-table-width-mode','fixed');
 expect(q.wx).toContain('w:w="4500"');
 expect(q.w).toContain('colwidth="180"');expect(q.w).toContain('colwidth="120"');
});
it('P17-041 preserves native percentage widths and rejects malformed percentages',async()=>{
 const q=await rt({tableWidthMode:'percent',tableWidth:3500});both(q,'data-table-width','3500');both(q,'data-table-width-mode','percent');
 expect(q.wx).toContain('w:type="pct"');expect(q.ox).toContain('style:rel-width="70%"');
 expect(tablePreferredPercent('70%')).toBe(3500);expect(tablePreferredPercent('105%')).toBeNull();
 expect(tableWidthValue('Infinity','percent')).toBeNull();
});
it('P17-042 retains independent non-negative table indentation',async()=>{
 const q=await rt({tableIndent:600});both(q,'data-table-indent','600');
 expect(q.wx).toContain('<w:tblInd');expect(q.ox).toContain('fo:margin-left="30pt"');
 expect(tableLayout({tableIndent:-20})).toEqual({});
});
it('P17-043 retains explicit Word table autofit rather than forcing fixed layout',async()=>{
 const q=await rt({tableAutoFit:true});expect(q.w).toContain('data-table-autofit="1"');expect(q.wx).toContain('<w:tblLayout w:type="autofit"');
});
it('P17-044 retains native visual right-to-left table direction without reversing model data',async()=>{
 const q=await rt({tableRTL:true});both(q,'data-table-rtl','1');
 expect(q.wx).toContain('<w:bidiVisual');expect(q.ox).toContain('style:writing-mode="rl-tb"');
 expect(q.o.indexOf('Alpha')).toBeLessThan(q.o.indexOf('Beta'));
});
it('P17-045 retains native Word spacing between cells independently of their padding',async()=>{
 const q=await rt({tableSpacing:80});expect(q.w).toContain('data-table-spacing="80"');expect(q.wx).toMatch(/<w:tblCellSpacing[^>]*w:w="80"/);
 expect(tableLayout({tableSpacing:9000})).toEqual({});
});
it('P17-046 retains ODT table-specific keep-with-next',async()=>{
 const q=await rt({tableKeepNext:true});expect(q.o).toContain('data-table-keep-next="1"');expect(q.ox).toContain('fo:keep-with-next="always"');
});
it('P17-047 retains ODT prevent-breaking-between-table-rows property',async()=>{
 const q=await rt({tableKeepTogether:true});expect(q.o).toContain('data-table-keep-together="1"');expect(q.ox).toContain('style:may-break-between-rows="false"');
});
it('P17-048 retains distinct ODT spacing before and after the table without changing cell content',async()=>{
 const q=await rt({tableBefore:100,tableAfter:220});expect(q.o).toContain('data-table-before="100"');expect(q.o).toContain('data-table-after="220"');
 expect(q.ox).toContain('fo:margin-top="5pt"');expect(q.ox).toContain('fo:margin-bottom="11pt"');expect(q.o).toContain('Alpha');expect(q.o).toContain('Beta');
});
