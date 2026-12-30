import {it,expect} from 'vitest';
import JSZip from 'jszip';
import {Editor} from '@tiptap/core';
import StarterKit from '@tiptap/starter-kit';
import {TableKit} from '@tiptap/extension-table';
import {CellFormat} from '../src/writer/nodes';
import {ParaFormat} from '../src/writer/paragraph';
import {exportDocx} from '../src/io/docx-export';
import {importDocx} from '../src/io/docx-import';
import {exportOdt} from '../src/io/odt-export';
import {importOdt} from '../src/io/odt-import';
import type {PMNode} from '../src/io/util';
import {parsePadding,parseBorders} from '../src/io/table-format';

const W='http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const S='urn:oasis:names:tc:opendocument:xmlns:style:1.0',FO='urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0',LO='urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0';
const documentOf=(...content:PMNode[]):PMNode=>({type:'doc',content});
const para=(text:string,attrs:Record<string,unknown>={}):PMNode=>({type:'paragraph',attrs,content:[{type:'text',text}]});
const tab=(attrs:Record<string,unknown>,rowAttrs:Record<string,unknown>={}):PMNode=>documentOf({type:'table',content:[{type:'tableRow',attrs:rowAttrs,content:[{type:'tableCell',attrs,content:[para('Cell')]}]}]});
const xml=(s:string)=>new DOMParser().parseFromString(s,'application/xml');
const html=(s:string)=>new DOMParser().parseFromString(s,'text/html');
const read=async(bytes:Uint8Array,name:string)=>xml(await (await JSZip.loadAsync(bytes)).file(name)!.async('string'));
const editor=(content:string)=>new Editor({extensions:[StarterKit,TableKit,CellFormat,ParaFormat],content});
async function roundtrip(source:PMNode){
 const a=await exportDocx(source),b=await exportOdt(source);
 return {w:await read(a,'word/document.xml'),o:await read(b,'content.xml'),wh:(await importDocx(a)).html,oh:(await importOdt(b)).html};
}
function nodeAttrs(content:string,type:string):Record<string,unknown>{
 const ed=editor(content);
 try {
  let attrs:Record<string,unknown>|undefined;
  ed.state.doc.descendants(n=>{if(!attrs&&n.type.name===type)attrs={...n.attrs};});
  expect(attrs).toBeDefined();return attrs!;
 }finally{ed.destroy();}
}
const odfHas=(doc:Document,el:string,ns:string,key:string,value:string)=>Array.from(doc.getElementsByTagNameNS(S,el)).some(e=>e.getAttributeNS(ns,key)===value);

it('P15-001 native vertical cell alignment roundtrips and can be changed through the editor',async()=>{
 const x=await roundtrip(tab({valign:'center'}));
 expect(x.w.getElementsByTagNameNS(W,'vAlign')[0].getAttributeNS(W,'val')).toBe('center');
 expect(odfHas(x.o,'table-cell-properties',S,'vertical-align','middle')).toBe(true);
 for(const h of [x.wh,x.oh]){
  const ed=editor(h);
  try{
   let pos=-1;ed.state.doc.descendants((node,p)=>{if(node.type.name==='tableCell'&&pos<0)pos=p;});
   expect(pos).toBeGreaterThanOrEqual(0);
   ed.commands.setTextSelection(pos+2);
   expect(ed.getAttributes('tableCell').valign).toBe('center');
   expect(ed.commands.setCellAttribute('valign','bottom')).toBe(true);
   expect(ed.getAttributes('tableCell').valign).toBe('bottom');
   expect(html(ed.getHTML()).querySelector('td')?.style.verticalAlign).toBe('bottom');
   const generated=await read(await exportDocx(ed.getJSON() as PMNode),'word/document.xml');
   expect(generated.getElementsByTagNameNS(W,'vAlign')[0].getAttributeNS(W,'val')).toBe('bottom');
  }finally{ed.destroy();}
 }
});

it('P15-002 cell padding preserves four independent sides including explicit zero',async()=>{
 const padding={top:180,right:200,bottom:0,left:240};
 const x=await roundtrip(tab({cellPadding:padding}));
 const p=x.w.getElementsByTagNameNS(W,'tcMar')[0];
 expect(Object.fromEntries(Array.from(p.children,e=>[e.localName,Number(e.getAttributeNS(W,'w'))]))).toEqual(padding);
 expect(odfHas(x.o,'table-cell-properties',FO,'padding-left','12pt')).toBe(true);
 expect(odfHas(x.o,'table-cell-properties',FO,'padding-bottom','0pt')).toBe(true);
 for(const h of [x.wh,x.oh]){
  expect(parsePadding(html(h).querySelector('td')?.getAttribute('data-cpad'))).toEqual(padding);
  expect(nodeAttrs(h,'tableCell').cellPadding).toEqual(padding);
 }
 expect(parsePadding('180,200,-10,240')).toBeNull();
});

it('P15-003 per-cell mixed native border style, width, color and absent edge remain independent',async()=>{
 const borders={top:{style:'dashed',size:8,color:'112233'},left:{style:'none',size:0,color:'auto'},bottom:{style:'double',size:12,color:'445566'}};
 const x=await roundtrip(tab({cellBorders:borders}));
 const b=x.w.getElementsByTagNameNS(W,'tcBorders')[0],edge=(name:string)=>Array.from(b.children).find(e=>e.localName===name);
 expect(edge('top')?.getAttributeNS(W,'val')).toBe('dashed');expect(edge('top')?.getAttributeNS(W,'sz')).toBe('8');
 expect(edge('bottom')?.getAttributeNS(W,'val')).toBe('double');expect(['none','nil']).toContain(edge('left')?.getAttributeNS(W,'val'));
 expect(odfHas(x.o,'table-cell-properties',FO,'border-top','1pt dashed #112233')).toBe(true);
 for(const h of [x.wh,x.oh]){
  expect(parseBorders(html(h).querySelector('td')?.getAttribute('data-cborder'))).toEqual(borders);
  expect(nodeAttrs(h,'tableCell').cellBorders).toEqual(borders);
 }
 expect(parseBorders('single:4:bad,-,-,-')).toBeNull();
});

it('P15-004 native vertical top-to-bottom cell writing mode is preserved in editor',async()=>{
 const x=await roundtrip(tab({cellDirection:'vertical-rl'}));
 expect(x.w.getElementsByTagNameNS(W,'textDirection')[0].getAttributeNS(W,'val')).toBe('tbRl');
 expect(odfHas(x.o,'table-cell-properties',S,'writing-mode','tb-rl')).toBe(true);
 for(const h of [x.wh,x.oh]){
  expect(nodeAttrs(h,'tableCell').cellDirection).toBe('vertical-rl');
  const ed=editor(h);try{expect(html(ed.getHTML()).querySelector('td')?.style.writingMode).toBe('vertical-rl');}finally{ed.destroy();}
 }
});

it('P15-005 distinct exact and minimum row heights survive both native formats',async()=>{
 for(const [mode,rule,prop] of [['exact','exact','row-height'],['minimum','atLeast','min-row-height']] as const){
  const x=await roundtrip(tab({},{rowHeight:600,rowHeightMode:mode}));
  const h=x.w.getElementsByTagNameNS(W,'trHeight')[0];
  expect(h.getAttributeNS(W,'val')).toBe('600');expect(h.getAttributeNS(W,'hRule')).toBe(rule);
  expect(odfHas(x.o,'table-row-properties',S,prop,'30pt')).toBe(true);
  for(const s of [x.wh,x.oh])expect(nodeAttrs(s,'tableRow')).toMatchObject({rowHeight:600,rowHeightMode:mode});
 }
});

it('P15-006 native explicit permission to split a table row across pages survives editing',async()=>{
 const x=await roundtrip(tab({},{rowSplit:true}));
 expect(['false','0','off']).toContain(x.w.getElementsByTagNameNS(W,'cantSplit')[0].getAttributeNS(W,'val'));
 expect(odfHas(x.o,'table-row-properties',FO,'keep-together','auto')).toBe(true);
 for(const h of [x.wh,x.oh])expect(nodeAttrs(h,'tableRow').rowSplit).toBe(true);
 const locked=await roundtrip(tab({},{}));
 expect([null,'true','1','on']).toContain(locked.w.getElementsByTagNameNS(W,'cantSplit')[0].getAttributeNS(W,'val'));
 expect(odfHas(locked.o,'table-row-properties',FO,'keep-together','always')).toBe(true);
 for(const h of [locked.wh,locked.oh])expect(nodeAttrs(h,'tableRow').rowSplit).not.toBe(true);
});

it('P15-007 explicit RTL and LTR paragraph direction survives native import and editor JSON',async()=>{
 const x=await roundtrip(documentOf(para('שלום',{direction:'rtl'}),para('ABC',{direction:'ltr'})));
 expect(x.w.getElementsByTagNameNS(W,'bidi')).toHaveLength(2);
 expect(odfHas(x.o,'paragraph-properties',S,'writing-mode','rl-tb')).toBe(true);
 expect(odfHas(x.o,'paragraph-properties',S,'writing-mode','lr-tb')).toBe(true);
 for(const h of [x.wh,x.oh]){
  const ed=editor(h);
  try{const directions:string[]=[];ed.state.doc.descendants(n=>{if(n.type.name==='paragraph')directions.push(n.attrs.direction);});expect(directions).toEqual(['rtl','ltr']);}
  finally{ed.destroy();}
 }
});

it('P15-008 disabling native widow/orphan paragraph control is preserved',async()=>{
 const x=await roundtrip(documentOf(para('Text',{widowControl:false})));
 expect(['false','0']).toContain(x.w.getElementsByTagNameNS(W,'widowControl')[0].getAttributeNS(W,'val'));
 expect(odfHas(x.o,'paragraph-properties',FO,'widows','1')).toBe(true);
 expect(odfHas(x.o,'paragraph-properties',FO,'orphans','1')).toBe(true);
 for(const h of [x.wh,x.oh])expect(nodeAttrs(h,'paragraph').widowControl).toBe(false);
});

it('P15-009 block shading remains paragraph background rather than text highlight',async()=>{
 const x=await roundtrip(documentOf(para('Text',{pbg:'#123456'})));
 expect(x.w.getElementsByTagNameNS(W,'pPr')[0].getElementsByTagNameNS(W,'shd')[0].getAttributeNS(W,'fill')).toBe('123456');
 expect(x.w.getElementsByTagNameNS(W,'highlight')).toHaveLength(0);
 expect(odfHas(x.o,'paragraph-properties',FO,'background-color','#123456')).toBe(true);
 for(const h of [x.wh,x.oh])expect(nodeAttrs(h,'paragraph').pbg?.toString().toLowerCase()).toBe('#123456');
});

it('P15-010 native contextual paragraph spacing survives DOCX and the LibreOffice ODF extension',async()=>{
 const x=await roundtrip(documentOf(para('Text',{contextualSpacing:true})));
 expect(x.w.getElementsByTagNameNS(W,'contextualSpacing')).toHaveLength(1);
 expect(odfHas(x.o,'paragraph-properties',LO,'contextual-spacing','true')).toBe(true);
 for(const h of [x.wh,x.oh])expect(nodeAttrs(h,'paragraph').contextualSpacing).toBe(true);
});
