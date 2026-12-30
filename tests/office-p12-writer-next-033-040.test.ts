import {it,expect} from 'vitest';
import JSZip from 'jszip';
import {importDocx} from '../src/io/docx-import';
import {exportDocx} from '../src/io/docx-export';
import {importOdt} from '../src/io/odt-import';
import {exportOdt} from '../src/io/odt-export';

const W='http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const office='urn:oasis:names:tc:opendocument:xmlns:office:1.0', text='urn:oasis:names:tc:opendocument:xmlns:text:1.0',
 style='urn:oasis:names:tc:opendocument:xmlns:style:1.0', fo='urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0',
 table='urn:oasis:names:tc:opendocument:xmlns:table:1.0';
const div=(html:string)=>{const el=document.createElement('div');el.innerHTML=html;return el;};
const run=(text:string)=>'<w:r><w:t>'+text+'</w:t></w:r>';
async function docx(body:string){
 const z=new JSZip();z.file('word/document.xml',`<w:document xmlns:w="${W}" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><w:body>${body}</w:body></w:document>`);
 return div((await importDocx(await z.generateAsync({type:'uint8array'}))).html);
}
async function odt(body:string,styles=''){
 const z=new JSZip();
 z.file('content.xml',`<office:document-content xmlns:office="${office}" xmlns:text="${text}" xmlns:style="${style}" xmlns:fo="${fo}" xmlns:table="${table}"><office:automatic-styles>${styles}</office:automatic-styles><office:body><office:text>${body}</office:text></office:body></office:document-content>`);
 return div((await importOdt(await z.generateAsync({type:'uint8array'}))).html);
}
const code='  if (a < b) {\n\treturn  a;\n\n}\n';
const codeDoc={type:'doc',content:[{type:'codeBlock',content:[{type:'text',text:code}]},{type:'codeBlock',content:[{type:'text',text:'next'}]}]};

it('P12-033 DOCX native styled code paragraph preserves block boundaries, spaces, tabs, and empty lines',async()=>{
 const bytes=await exportDocx(codeDoc);
 const z=await JSZip.loadAsync(bytes);
 const x=new DOMParser().parseFromString(await z.file('word/document.xml')!.async('string'),'application/xml');
 expect(x.getElementsByTagNameNS(W,'tab')).toHaveLength(1);
 expect(x.getElementsByTagNameNS(W,'br')).toHaveLength(4);
 expect(Array.from(div((await importDocx(bytes)).html).querySelectorAll('pre code'),n=>n.textContent)).toEqual([code,'next']);
});
it('P12-034 ODT native preformatted paragraph preserves code block boundaries and meaningful whitespace',async()=>{
 const bytes=await exportOdt(codeDoc);
 expect(Array.from(div((await importOdt(bytes)).html).querySelectorAll('pre code'),n=>n.textContent)).toEqual([code,'next']);
 const foreign=await odt('<text:p text:style-name="Derived"><text:s text:c="2"/>a<text:tab/>b<text:line-break/>c</text:p>',
 '<style:style style:name="Derived" style:family="paragraph" style:parent-style-name="Preformatted_20_Text"/>');
 expect(foreign.querySelector('pre code')?.textContent).toBe('  a\tb\nc');
});
it('P12-035 recovers editable linear text inside native DOCX VML and DrawingML text boxes',async()=>{
 const textbox='<w:txbxContent><w:p>'+run('First')+'</w:p><w:p>'+run('Second')+'</w:p></w:txbxContent>';
 const result=await docx('<w:p>'+run('A')+'<w:r><w:pict><v:shape><v:textbox>'+textbox+'</v:textbox></v:shape></w:pict></w:r>'+run('B')+'</w:p>'+
 '<w:p><w:r><w:drawing><wp:inline><wps:txbx>'+textbox+'</wps:txbx></wp:inline></w:drawing></w:r></w:p>');
 expect(Array.from(result.querySelectorAll('p'),n=>n.textContent)).toEqual(['AFirstSecondB','FirstSecond']);
 expect(result.querySelectorAll('br')).toHaveLength(2);
});
it('P12-036 resolves all four native ODT cell border sides with inherited overrides',async()=>{
 const styles='<style:style style:name="Base" style:family="table-cell"><style:table-cell-properties fo:border-top="none" fo:border-right="none"/></style:style>'+
 '<style:style style:name="Child" style:family="table-cell" style:parent-style-name="Base"><style:table-cell-properties fo:border-bottom="none" fo:border-left="none"/></style:style>'+
 '<style:style style:name="Visible" style:family="table-cell" style:parent-style-name="Child"><style:table-cell-properties fo:border-top="1pt solid #000000"/></style:style>';
 const result=await odt('<table:table><table:table-row>'+
 ['Child','Visible','Base'].map(sn=>`<table:table-cell table:style-name="${sn}"><text:p>X</text:p></table:table-cell>`).join('')+
 '</table:table-row></table:table>',styles);
 expect(Array.from(result.querySelectorAll('td'),n=>n.getAttribute('data-bd'))).toEqual(['none',null,null]);
});
it('P12-037 DOCX table-wide shading survives import with cell-specific override and explicit reset',async()=>{
 const cell=(props='')=>'<w:tc><w:tcPr>'+props+'</w:tcPr><w:p>'+run('X')+'</w:p></w:tc>';
 const result=await docx('<w:tbl><w:tblPr><w:shd w:val="clear" w:fill="112233"/></w:tblPr><w:tr>'+
 cell()+cell('<w:shd w:val="clear" w:fill="ABCDEF"/>')+cell('<w:shd w:val="nil" w:fill="FFFFFF"/>')+
 '</w:tr></w:tbl>');
 expect(Array.from(result.querySelectorAll('td'),n=>n.getAttribute('data-bg'))).toEqual(['#112233','#abcdef',null]);
});
it('P12-038 DOCX sequence restart, repeat and Roman numeral format retain correct cached result',async()=>{
 const field=(command:string,value:string)=>'<w:fldSimple w:instr="'+command+'">'+run(value)+'</w:fldSimple>';
 const result=await docx('<w:p>'+field('SEQ Figure \\r 8','8')+field('SEQ Figure \\c','8')+
 field('SEQ Figure \\* ROMAN','IX')+field('SEQ Figure \\* ARABIC','10')+'</w:p>');
 expect(result.querySelectorAll('[data-seq]')).toHaveLength(1);
 expect(result.textContent).toBe('88IX10');
});
it('P12-039 ODT sequences with restart or Roman format keep their cached values instead of falsely renumbering',async()=>{
 const result=await odt('<text:p><text:sequence text:name="Figure" text:formula="ooow:8" style:num-format="1">8</text:sequence>'+
 '<text:sequence text:name="Figure" text:formula="ooow:Figure+1" style:num-format="I">IX</text:sequence>'+
 '<text:sequence text:name="Figure" text:formula="ooow:Figure+1" style:num-format="1">10</text:sequence></text:p>');
 expect(result.querySelectorAll('[data-seq]')).toHaveLength(1);
 expect(result.textContent).toBe('8IX10');
});
it('P12-040 resolves inherited ODT relative column widths from the native absolute table width',async()=>{
 const styles='<style:style style:name="T" style:family="table"><style:table-properties style:width="4in"/></style:style>'+
 '<style:style style:name="Small" style:family="table-column"><style:table-column-properties style:rel-column-width="1*"/></style:style>'+
 '<style:style style:name="Derived" style:family="table-column" style:parent-style-name="Small"/>'+
 '<style:style style:name="Large" style:family="table-column"><style:table-column-properties style:rel-column-width="3*"/></style:style>';
 const result=await odt('<table:table table:style-name="T"><table:table-column table:style-name="Derived"/><table:table-column table:style-name="Large"/>'+
 '<table:table-row><table:table-cell><text:p>A</text:p></table:table-cell><table:table-cell><text:p>B</text:p></table:table-cell></table:table-row></table:table>',styles);
 expect(Array.from(result.querySelectorAll('td'),n=>n.getAttribute('colwidth'))).toEqual(['96','288']);
});
