import {it,expect} from 'vitest';
import JSZip from 'jszip';
import {importDocx} from '../src/io/docx-import';
import {exportDocx} from '../src/io/docx-export';
import {importOdt} from '../src/io/odt-import';
import {exportOdt} from '../src/io/odt-export';
import {tableWidths,type PMNode} from '../src/io/util';
import {defaultPage} from '../src/io/page';

const W='http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const T='urn:oasis:names:tc:opendocument:xmlns:table:1.0',S='urn:oasis:names:tc:opendocument:xmlns:style:1.0',FO='urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0',SVG='urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0';
const ns='xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:style="'+S+'" xmlns:table="'+T+'" xmlns:fo="'+FO+'" xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:svg="'+SVG+'"';
const run=(s:string)=>'<w:r><w:t>'+s+'</w:t></w:r>';
const p=(t:string,pr='')=>'<w:p>'+pr+run(t)+'</w:p>';
const body=(...content:PMNode[]):PMNode=>({type:'doc',content});
const para=(text:string):PMNode=>({type:'paragraph',content:[{type:'text',text}]});
const row=(...content:PMNode[]):PMNode=>({type:'tableRow',content});
const cell=(attrs:Record<string,unknown>,...content:PMNode[]):PMNode=>({type:'tableCell',attrs,content:content.length?content:[para('x')]});
const table=(...content:PMNode[]):PMNode=>({type:'table',content});
const xml=(s:string)=>new DOMParser().parseFromString(s,'application/xml');
async function native(bytes:Uint8Array,name:string){const z=await JSZip.loadAsync(bytes);return xml(await z.file(name)!.async('string'));}
async function word(content:string,parts:Record<string,string>={}){
 const z=new JSZip();z.file('word/document.xml','<w:document xmlns:w="'+W+'" xmlns:r="'+R+'"><w:body>'+content+'</w:body></w:document>');
 for(const [k,v] of Object.entries(parts))z.file(k,v);return importDocx(await z.generateAsync({type:'uint8array'}));
}
async function odf(content:string,styles='',shared=''){
 const z=new JSZip();z.file('content.xml','<office:document-content '+ns+'><office:automatic-styles>'+styles+'</office:automatic-styles><office:body><office:text>'+content+'</office:text></office:body></office:document-content>');
 if(shared)z.file('styles.xml','<office:document-styles '+ns+'>'+shared+'</office:document-styles>');
 return importOdt(await z.generateAsync({type:'uint8array'}));
}
const html=(s:string)=>new DOMParser().parseFromString(s,'text/html');
const OTable='<table:table><table:table-row><table:table-cell><text:p>X</text:p></table:table-cell></table:table-row></table:table>';
const oCellStyle=(name:string,color:string)=>'<style:style style:name="'+name+'" style:family="table-cell"><style:table-cell-properties fo:background-color="'+color+'" fo:border="none"/></style:style>';
const pageLayout=(name:string,width:string,height:string,extra='')=>'<style:page-layout style:name="'+name+'"><style:page-layout-properties fo:page-width="'+width+'" fo:page-height="'+height+'" fo:margin="2cm"/>'+extra+'</style:page-layout>';
const master=(name:string,layout:string,extra='')=>'<style:master-page style:name="'+name+'" style:page-layout-name="'+layout+'">'+extra+'</style:master-page>';
const rels=(target:string)=>'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="r1" Type="'+R+'/footer" Target="'+target+'"/></Relationships>';
const pgSz='<w:pgSz w:w="11906" w:h="16838"/>';

it('P14-071 DOCX and ODT recover exact column widths from later rows, respecting row spans',async()=>{
 const rows=[row(cell({rowspan:2,colwidth:[80]}),cell({colspan:2})),row(cell({colwidth:[120]}),cell({colwidth:[180]}))];
 expect(tableWidths(rows[0].content!,600,rows)).toEqual([80,120,180]);
 const source=body(table(...rows));
 const w=await native(await exportDocx(source),'word/document.xml');
 expect(Array.from(w.getElementsByTagNameNS(W,'gridCol'),e=>Number(e.getAttributeNS(W,'w')))).toEqual([1200,1800,2700]);
 const o=await native(await exportOdt(source),'content.xml');
 const col=Array.from(o.getElementsByTagNameNS(S,'table-column-properties'),e=>parseFloat(e.getAttributeNS(S,'column-width')!));
 expect(col).toHaveLength(3);expect(col[1]/col[0]).toBeCloseTo(1.5,3);expect(col[2]/col[0]).toBeCloseTo(2.25,3);
});
it('P14-072 images and nested tables fit their cell while subsequent body images retain full width',async()=>{
 const png='data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAIAAAABCAYAAAD0In+KAAAABHNCSVQICAgIfAhkiAAAAAFzUkdCAK7OHOkAAAARSURBVAiZY/zPwPCfgYGBAQANBQIA/up4ZwAAAABJRU5ErkJggg==';
 const picture:PMNode={type:'paragraph',content:[{type:'image',attrs:{src:png,width:300,height:150}}]};
 const source=body(table(row(cell({colwidth:[100]},picture,table(row(cell({colwidth:[250]})))))),picture);
 const w=await native(await exportDocx(source),'word/document.xml');
 const wp='http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
 const ext=Array.from(w.getElementsByTagNameNS(wp,'extent'),e=>Number(e.getAttribute('cx'))/9525);
 expect(ext).toHaveLength(2);expect(ext[0]).toBeLessThan(100);expect(ext[1]).toBe(300);
 const grid=Array.from(w.getElementsByTagNameNS(W,'gridCol'),e=>Number(e.getAttributeNS(W,'w'))/15);
 expect(grid[0]).toBe(100);expect(grid[1]).toBeLessThan(100);
 const o=await native(await exportOdt(source),'content.xml');
 const frame=Array.from(o.getElementsByTagNameNS('urn:oasis:names:tc:opendocument:xmlns:drawing:1.0','frame'),e=>parseFloat(e.getAttributeNS(SVG,'width')!)*96/2.54);
 expect(frame).toHaveLength(2);expect(frame[0]).toBeLessThan(100);expect(frame[1]).toBeCloseTo(300,0);
});
it('P14-073 global ODF table-cell default color and border inherited by unstyled and named cells',async()=>{
 const global='<style:default-style style:family="table-cell"><style:table-cell-properties fo:background-color="#112233" fo:border="none"/></style:default-style>';
 const named='<style:style style:name="Different" style:family="table-cell"><style:table-cell-properties fo:background-color="#445566"/></style:style>';
 const content=OTable.replace('</table:table-row>','<table:table-cell table:style-name="Different"><text:p>Y</text:p></table:table-cell></table:table-row>');
 const result=html((await odf(content,named,'<office:styles>'+global+'</office:styles>')).html);
 const cells=Array.from(result.querySelectorAll('td'));
 expect(cells.map(e=>e.getAttribute('data-bg'))).toEqual(['#112233','#445566']);
 expect(cells.map(e=>e.getAttribute('data-bd'))).toEqual(['none','none']);
});
it('P14-074 imported foreign CellD and CellH style names do not suppress actual formatting',async()=>{
 const named=oCellStyle('CellD','#123456')+oCellStyle('CellH','#654321');
 const c=OTable.replace('<table:table-cell>','<table:table-cell table:style-name="CellD">').replace('</table:table-row>','<table:table-cell table:style-name="CellH"><text:p>Y</text:p></table:table-cell></table:table-row>');
 const result=html((await odf(c,named)).html);
 expect(Array.from(result.querySelectorAll('td'),e=>[e.getAttribute('data-bg'),e.getAttribute('data-bd')])).toEqual([['#123456','none'],['#654321','none']]);
});
it('P14-075 a leading table selects its inherited master page instead of Standard',async()=>{
 const tableStyle='<style:style style:name="TableBase" style:family="table" style:master-page-name="Wide"/><style:style style:name="TableAuto" style:family="table" style:parent-style-name="TableBase"/>';
 const shared='<office:automatic-styles>'+pageLayout('A','21cm','29.7cm')+pageLayout('B','29.7cm','21cm')+'</office:automatic-styles><office:master-styles>'+master('Standard','A')+master('Wide','B')+'</office:master-styles>';
 const result=await odf(OTable.replace('<table:table>','<table:table table:style-name="TableAuto">'),tableStyle,shared);
 expect(result.page?.landscape).toBe(true);expect(result.page?.w).toBeCloseTo(21);expect(result.page?.h).toBeCloseTo(29.7);
});
it('P14-076 ODF band height includes its separation from main text on import and export',async()=>{
 const bands='<style:header-style><style:header-footer-properties fo:min-height="1cm" fo:margin-bottom="0.5cm"/></style:header-style><style:footer-style><style:header-footer-properties fo:min-height="0.8cm" fo:margin-top="0.4cm"/></style:footer-style>';
 const shared='<office:automatic-styles>'+pageLayout('P','21cm','29.7cm',bands)+'</office:automatic-styles><office:master-styles>'+master('Standard','P','<style:header><text:p>Header</text:p></style:header><style:footer><text:p>Footer</text:p></style:footer>')+'</office:master-styles>';
 const result=await odf('<text:p>Text</text:p>','',shared);
 expect(result.page?.mt).toBeCloseTo(3);expect(result.page?.mb).toBeCloseTo(2.8); // wysokość pasma zawiera odstęp
 const round=await importOdt(await exportOdt(body(para('Text')),'Document',{...defaultPage(),mt:3.5,mb:3.2,header:'Header',footer:'Footer'}));
 expect(round.page?.mt).toBeCloseTo(3.5);expect(round.page?.mb).toBeCloseTo(3.2);
});
it('P14-077 Word section missing pgSz retains margins and previous known media',async()=>{
 const result=await word(p('Text')+'<w:sectPr><w:pgMar w:top="720" w:left="1440"/></w:sectPr>');
 expect(result.page?.w).toBeCloseTo(21);expect(result.page?.mt).toBeCloseTo(1.27);expect(result.page?.ml).toBeCloseTo(2.54);
 const previous='<w:pPr><w:sectPr><w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/></w:sectPr></w:pPr>';
 const r=await word(p('Previous',previous)+p('Final')+'<w:sectPr><w:pgMar w:top="720"/></w:sectPr>');
 expect(r.page?.landscape).toBe(true);expect(r.page?.mt).toBeCloseTo(1.27);
});
it('P14-078 Word explicit column descriptions recover count and first gap without num',async()=>{
 const result=await word(p('Text')+'<w:sectPr>'+pgSz+'<w:cols w:equalWidth="0"><w:col w:w="3000" w:space="300"/><w:col w:w="4000"/></w:cols></w:sectPr>');
 expect(result.page?.cols).toBe(2);expect(result.page?.colGap).toBeCloseTo(300/1440*2.54,8);
});
it('P14-079 unrelated right-aligned footer paragraph does not make centered page number right-aligned',async()=>{
 const base=p('Text')+'<w:sectPr>'+pgSz+'<w:footerReference w:type="default" r:id="r1"/></w:sectPr>';
 const field='<w:fldSimple w:instr="PAGE">'+run('1')+'</w:fldSimple>';
 const footer=(align:string,before='')=>'<w:ftr xmlns:w="'+W+'">'+p('Right label','<w:pPr><w:jc w:val="right"/></w:pPr>')+'<w:p><w:pPr><w:jc w:val="'+align+'"/></w:pPr>'+before+field+'</w:p></w:ftr>';
 const r=await word(base,{'word/_rels/document.xml.rels':rels('footer1.xml'),'word/footer1.xml':footer('center')});
 expect(r.page?.num).toBe('footer-center');expect(r.page?.footer).toBe('Right label');
 const right=await word(base,{'word/_rels/document.xml.rels':rels('footer1.xml'),'word/footer1.xml':footer('center','<w:r><w:tab/></w:r>')});
 expect(right.page?.num).toBe('footer-right');
});
it('P14-080 Word physical body margins include left, right or top binding gutter',async()=>{
 const sect=(side='')=>p('Text')+'<w:sectPr>'+pgSz+'<w:pgMar w:left="1440" w:right="1440" w:top="1440" w:gutter="720"/>'+side+'</w:sectPr>';
 expect((await word(sect())).page?.ml).toBeCloseTo(3.81);
 expect((await word(sect('<w:rtlGutter/>'))).page?.mr).toBeCloseTo(3.81);
 const top=await word(sect(),{'word/settings.xml':'<w:settings xmlns:w="'+W+'"><w:gutterAtTop/></w:settings>'});
 expect(top.page?.mt).toBeCloseTo(3.81);expect(top.page?.ml).toBeCloseTo(2.54);
});
