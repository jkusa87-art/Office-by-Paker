import {it,expect} from 'vitest';
import JSZip from 'jszip';
import {importDocx} from '../src/io/docx-import';
import {exportDocx} from '../src/io/docx-export';
import {importOdt} from '../src/io/odt-import';
import {exportOdt} from '../src/io/odt-export';
import {parseEq,eqHtml,eqPlain} from '../src/writer/equation';

const W='http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const M='http://schemas.openxmlformats.org/officeDocument/2006/math';
const div=(html:string)=>{const el=document.createElement('div');el.innerHTML=html;return el;};
const run=(text:string)=>'<w:r><w:t>'+text+'</w:t></w:r>';
async function docx(body:string,rels=''){
 const z=new JSZip(); z.file('word/document.xml',`<w:document xmlns:w="${W}" xmlns:r="${R}" xmlns:m="${M}"><w:body>${body}</w:body></w:document>`);
 if(rels) z.file('word/_rels/document.xml.rels',rels);
 return div((await importDocx(await z.generateAsync({type:'uint8array'}))).html);
}
const cell=(props='')=>'<w:tc><w:tcPr>'+props+'</w:tcPr><w:p>'+run('X')+'</w:p></w:tc>';
const tr=(s:string)=>'<w:tr>'+s+'</w:tr>';
const width=(w:number)=>'<w:tcW w:type="dxa" w:w="'+w+'"/>';
const widths=(el:HTMLElement)=>Array.from(el.querySelectorAll('td'),n=>n.getAttribute('colwidth'));

it('P12-060 infers missing DOCX grid columns from native merged cell widths without overwriting explicit widths',async()=>{
 const el=await docx('<w:tbl><w:tblGrid><w:gridCol w:w="900"/></w:tblGrid>'+
 tr(cell('<w:gridSpan w:val="2"/>'+width(3000)))+tr(cell(width(600))+cell())+'</w:tbl>');
 expect(widths(el)).toEqual(['60,140','60','140']);
});
it('P12-061 resolves missing DOCX widths from absolute native table width, not percentage or conflicting totals',async()=>{
 const el=await docx('<w:tbl><w:tblPr><w:tblW w:type="dxa" w:w="6000"/></w:tblPr>'+
 tr(cell(width(1500))+cell()+cell())+'</w:tbl>'+
 '<w:tbl><w:tblPr><w:tblW w:type="pct" w:w="5000"/></w:tblPr>'+tr(cell()+cell())+'</w:tbl>'+
 '<w:tbl><w:tblPr><w:tblW w:type="dxa" w:w="500"/></w:tblPr>'+tr(cell(width(900))+cell())+'</w:tbl>');
 expect(widths(el)).toEqual(['100','150','150',null,null,'60',null]);
});
it('P12-062 preserves native external DOCX hyperlink fragments and unchanged explicit target fragments',async()=>{
 const rels=`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="r1" Type="${R}/hyperlink" Target="https://example.test/guide" TargetMode="External"/><Relationship Id="r2" Type="${R}/hyperlink" Target="https://example.test/guide#existing" TargetMode="External"/></Relationships>`;
 const el=await docx('<w:p><w:hyperlink r:id="r1" w:anchor="rozdział 1">'+run('A')+'</w:hyperlink>'+
 '<w:hyperlink r:id="r2" w:anchor="ignored">'+run('B')+'</w:hyperlink>'+
 '<w:hyperlink w:anchor="lokalny">'+run('C')+'</w:hyperlink></w:p>',rels);
 expect(Array.from(el.querySelectorAll('a'),n=>n.getAttribute('href'))).toEqual(['https://example.test/guide#rozdzia%C5%82%201','https://example.test/guide#existing','#lokalny']);
});
it('P12-063 applies explicitly borderless native DOCX tables with cell-level exceptions',async()=>{
 const none=['top','bottom','start','end','insideH','insideV'].map(k=>'<w:'+k+' w:val="nil"/>').join('');
 const el=await docx('<w:tbl><w:tblPr><w:tblBorders>'+none+'</w:tblBorders></w:tblPr>'+
 tr(cell()+cell('<w:tcBorders><w:top w:val="single"/></w:tcBorders>')+cell('<w:tcBorders><w:start w:val="none"/></w:tcBorders>'))+'</w:tbl>'+
 '<w:tbl>'+tr(cell())+'</w:tbl>');
 expect(Array.from(el.querySelectorAll('td'),n=>n.getAttribute('data-bd'))).toEqual(['none',null,'none','none']); // bez linii w pliku = bez linii w Wordzie
});
it('P12-064 roundtrips quoted font families with comma and apostrophe in ODT, and exports the exact family in DOCX',async()=>{
 const json={type:'doc',content:[{type:'paragraph',content:[{type:'text',text:'Font',marks:[{type:'textStyle',attrs:{fontFamily:'"O\'Font, Serif", sans-serif'}}]}]}]};
 const odt=await exportOdt(json);
 const el=div((await importOdt(odt)).html);
 expect(el.querySelector('span')?.getAttribute('style')).toContain('font-family:"O\'Font, Serif"');
 const z=await JSZip.loadAsync(await exportDocx(json));
 const x=new DOMParser().parseFromString(await z.file('word/document.xml')!.async('string'),'application/xml');
 expect(x.getElementsByTagNameNS(W,'rFonts')[0]?.getAttributeNS(W,'ascii')).toBe("O'Font, Serif");
});
it('P12-065 preserves editable DOCX OMML matrix cell and row separators, not concatenated numbers',async()=>{
 const e=(s:string)=>'<m:e><m:r><m:t>'+s+'</m:t></m:r></m:e>';
 const el=await docx('<w:p><m:oMath><m:m><m:mr>'+e('1')+e('2')+'</m:mr><m:mr>'+e('3.5')+e('4')+'</m:mr></m:m></m:oMath></w:p>');
 expect(el.querySelector('[data-eq]')?.getAttribute('data-eq')).toBe('[1 | 2; 3.5 | 4]');
 expect(eqPlain(el.querySelector('[data-eq]')!.getAttribute('data-eq')!)).toBe('[1|2;3.5|4]');
});
it('P12-066 preserves separate lines of native DOCX OMML equation arrays as editable expressions',async()=>{
 const e=(s:string)=>'<m:e><m:r><m:t>'+s+'</m:t></m:r></m:e>';
 const el=await docx('<w:p><m:oMath><m:eqArr>'+e('x=1')+e('y=2')+'</m:eqArr></m:oMath></w:p>');
 expect(el.querySelector('[data-eq]')?.getAttribute('data-eq')).toBe('x=1; y=2');
});
it('P12-067 pasted Unicode square-root spelling and plain-text roundtrip retain structural radicals',()=>{
 const src='sqrt(x+1)';
 expect(eqHtml(parseEq(eqPlain(src)))).toBe(eqHtml(parseEq(src)));
 expect(eqHtml(parseEq('√ (x)'))).toContain('class="eq-r"');
 expect(eqPlain('√(x')).toBe('√(x');
 expect(eqPlain('√x')).toBe('√x');
});
