import {it,expect} from 'vitest';
import JSZip from 'jszip';
import {importDocx} from '../src/io/docx-import';
import {exportDocx} from '../src/io/docx-export';

const p=(text:string,prop='')=>`<w:p><w:pPr>${prop}</w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`;
const cell=(text:string,prop='')=>`<w:tc><w:tcPr>${prop}</w:tcPr>${p(text)}</w:tc>`;
const row=(body:string,prop='')=>`<w:tr><w:trPr>${prop}</w:trPr>${body}</w:tr>`;
const wrap=(body:string)=>'<w:sdt><w:sdtContent>'+body+'</w:sdtContent></w:sdt>';
async function load(body:string){
  const zip=await JSZip.loadAsync(await exportDocx({type:'doc',content:[]},'Test'));
  const xml=await zip.file('word/document.xml')!.async('string');
  zip.file('word/document.xml',xml.replace(/<w:body>[\s\S]*?<\/w:body>/,'<w:body>'+body+'</w:body>'));
  const styles=await zip.file('word/styles.xml')!.async('string');
  zip.file('word/styles.xml',styles.replace('</w:styles>','<w:style w:type="paragraph" w:styleId="SectionStart"><w:name w:val="Sekcja"/><w:pPr><w:pageBreakBefore/></w:pPr></w:style></w:styles>'));
  const root=document.createElement('div');
  root.innerHTML=(await importDocx(await zip.generateAsync({type:'uint8array'}))).html;
  return root;
}
it('imports structured tables with omissions, revisions and fallback widths',async()=>{
  const borders='<w:tcBorders>'+['top','start','bottom','end'].map(tag=>'<w:'+tag+' w:val="nil"/>').join('')+'</w:tcBorders>';
  const root=await load('<w:tbl>'+wrap(row(wrap(cell('A','<w:tcW w:type="dxa" w:w="1440"/>'+borders)),'<w:gridBefore w:val="1"/><w:gridAfter w:val="2"/>'))+
    row(cell('deleted'),'<w:del/>')+row(cell('old','<w:cellDel/>')+cell('B'))+'</w:tbl>');
  const rows=root.querySelector('table')!.rows;
  expect(rows.length).toBe(2);
  expect(Array.from(rows[0].cells,c=>c.textContent)).toEqual(['','A','']);
  expect(rows[0].cells[2].colSpan).toBe(2);
  expect(rows[0].cells[1].getAttribute('colwidth')).toBe('96');
  expect(rows[0].cells[1].dataset.bd).toBe('none');
  expect(rows[1].textContent).toBe('B');
});
it('does not swallow orphaned or incompatible vertical merges',async()=>{
  const root=await load('<w:tbl>'+row(cell('A','<w:vMerge w:val="restart"/>'))+
    row(cell('B'),'<w:gridBefore w:val="1"/>')+row(cell('C','<w:vMerge/>'))+
    row(cell('D','<w:vMerge/><w:gridSpan w:val="2"/>'))+'</w:tbl>');
  expect(root.textContent).toBe('ABCD');
  expect(root.querySelector('td')!.rowSpan).toBe(1);
});
it('inherits page starts with explicit overrides and keeps moved text and list breaks',async()=>{
  const style='<w:pStyle w:val="SectionStart"/>';
  const root=await load(p('A')+p('B',style)+p('C',style+'<w:pageBreakBefore w:val="0"/>')+
    '<w:moveFrom>'+p('old')+'</w:moveFrom><w:moveTo>'+p('D')+'</w:moveTo>'+
    p('E','<w:pageBreakBefore/><w:numPr><w:numId w:val="5"/></w:numPr>'));
  expect(root.textContent).toBe('ABCDE');
  expect(Array.from(root.querySelectorAll('[data-page-break]'),e=>e.nextElementSibling?.textContent)).toEqual(['B','E']);
});
