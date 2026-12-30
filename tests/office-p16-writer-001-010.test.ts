import {it,expect} from 'vitest';
import {Editor} from '@tiptap/core';
import StarterKit from '@tiptap/starter-kit';
import {TextStyleKit} from '@tiptap/extension-text-style';
import JSZip from 'jszip';
import {CharacterFormat,DecorationVariants} from '../src/writer/characterFormat';
import {exportDocx} from '../src/io/docx-export';
import {importDocx} from '../src/io/docx-import';
import {exportOdt} from '../src/io/odt-export';
import {importOdt} from '../src/io/odt-import';
import type {PMNode,PMMark} from '../src/io/util';
import {characterProps} from '../src/io/writer-run';

const W='http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const S='urn:oasis:names:tc:opendocument:xmlns:style:1.0',FO='urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0';
const documentOf=(...marks:PMMark[]):PMNode=>({type:'doc',content:[{type:'paragraph',content:[{type:'text',text:'Original xyz',marks}]}]});
const mark=(type:string,attrs:Record<string,unknown>={}):PMMark=>({type,attrs});
const fmt=(attrs:Record<string,unknown>)=>mark('characterFormat',attrs);
const editor=(content:string)=>new Editor({extensions:[StarterKit,TextStyleKit,CharacterFormat,DecorationVariants],content});
const read=async(bytes:Uint8Array,name:string)=>new DOMParser().parseFromString(await (await JSZip.loadAsync(bytes)).file(name)!.async('string'),'application/xml');
async function roundtrip(source:PMNode){
 const a=await exportDocx(source),b=await exportOdt(source);
 return {w:await read(a,'word/document.xml'),o:await read(b,'content.xml'),wh:(await importDocx(a)).html,oh:(await importOdt(b)).html};
}
type Roundtrip=Awaited<ReturnType<typeof roundtrip>>;
const w=(rt:Roundtrip,name:string,key='val')=>rt.w.getElementsByTagNameNS(W,name)[0]?.getAttributeNS(W,key);
const o=(rt:Roundtrip,key:string,value:string,ns=S)=>Array.from(rt.o.getElementsByTagNameNS(S,'text-properties')).some(e=>e.getAttributeNS(ns,key)===value);
function getMark(ed:Editor,type:string){let attrs:Record<string,unknown>|undefined;ed.state.doc.descendants(n=>{const m=n.marks.find(m=>m.type.name===type);if(m&&!attrs)attrs={...m.attrs};});return attrs;}
function bothMarks(rt:Roundtrip,type:string,key:string,value:unknown){
 for(const h of [rt.wh,rt.oh]){
  const ed=editor(h);
  try{expect(ed.state.doc.textContent).toBe('Original xyz');expect(getMark(ed,type)?.[key]).toBe(value);}
  finally{ed.destroy();}
 }
}
it('P16-001 native underline variants and removal',async()=>{
 for(const [kind,odtKind] of [['double','solid'],['dotted','dotted'],['dash','dash'],['wave','wave']]){
  const rt=await roundtrip(documentOf(mark('underline',{kind})));expect(w(rt,'u')).toBe(kind);expect(o(rt,'text-underline-style',odtKind)).toBe(true);
  if(kind==='double')expect(o(rt,'text-underline-type','double')).toBe(true);
  bothMarks(rt,'underline','kind',kind);
  const ed=editor(rt.wh);
  try{ed.commands.selectAll();expect(ed.commands.unsetMark('underline')).toBe(true);expect(ed.getHTML()).not.toContain('data-paker-underline');}finally{ed.destroy();}
 }
});
it('P16-002 underline color differs from foreground and survives both formats',async()=>{
 const rt=await roundtrip(documentOf(mark('underline',{ink:'#dd2200'}),mark('textStyle',{color:'#112233'})));
 expect(w(rt,'u','color')?.toUpperCase()).toBe('DD2200');expect(o(rt,'text-underline-color','#dd2200')).toBe(true);
 expect(w(rt,'color')).toBe('112233');expect(o(rt,'color','#112233',FO)).toBe(true);bothMarks(rt,'underline','ink','#dd2200');
});
it('P16-003 native double strike, editor mark and reset to single',async()=>{
 const rt=await roundtrip(documentOf(mark('strike',{double:true})));expect(rt.w.getElementsByTagNameNS(W,'dstrike').length).toBe(1);expect(o(rt,'text-line-through-type','double')).toBe(true);bothMarks(rt,'strike','double',true);
 const ed=editor(rt.oh);try{ed.commands.selectAll();ed.commands.setMark('strike',{double:null});expect(getMark(ed,'strike')?.double).toBeNull();expect(ed.getHTML()).not.toContain('data-paker-double-strike');}finally{ed.destroy();}
});
it('P16-004 all caps are display formatting, not changes to literal text',async()=>{
 const rt=await roundtrip(documentOf(fmt({caps:'all'})));expect(rt.w.getElementsByTagNameNS(W,'caps').length).toBe(1);expect(o(rt,'text-transform','uppercase',FO)).toBe(true);bothMarks(rt,'characterFormat','caps','all');
 const ed=editor(rt.wh);try{ed.commands.selectAll();ed.commands.setMark('characterFormat',{caps:null});expect(ed.state.doc.textContent).toBe('Original xyz');expect(ed.getHTML()).not.toContain('text-transform: uppercase');}finally{ed.destroy();}
});
it('P16-005 small caps independent from ordinary caps',async()=>{
 const rt=await roundtrip(documentOf(fmt({caps:'small'})));expect(rt.w.getElementsByTagNameNS(W,'smallCaps').length).toBe(1);expect(rt.w.getElementsByTagNameNS(W,'caps').length).toBe(0);expect(o(rt,'font-variant','small-caps',FO)).toBe(true);bothMarks(rt,'characterFormat','caps','small');
});
it('P16-006 signed character spacing in native twips and ODF lengths',async()=>{
 for(const n of [-1.25,2.5]){const rt=await roundtrip(documentOf(fmt({spacing:n})));expect(w(rt,'spacing')).toBe(String(n*20));expect(o(rt,'letter-spacing',n+'pt',FO)).toBe(true);bothMarks(rt,'characterFormat','spacing',n);}
});
it('P16-007 canonical run language and safe invalid tag handling',async()=>{
 const rt=await roundtrip(documentOf(fmt({language:'pl-pl'})));expect(w(rt,'lang')).toBe('pl-PL');expect(o(rt,'rfc-language-tag','pl-PL')).toBe(true);expect(o(rt,'language','pl',FO)).toBe(true);bothMarks(rt,'characterFormat','language','pl-PL');
 expect(characterProps({language:'pl"><script'}).language).toBeUndefined();
});
it('P16-008 native emphasis mark types and positions',async()=>{
 for(const [value,odf] of [['dot','dot above'],['circle','circle above'],['comma','accent above'],['underDot','dot below']]){
  const rt=await roundtrip(documentOf(fmt({emphasis:value})));expect(w(rt,'em')).toBe(value);expect(o(rt,'text-emphasize',odf)).toBe(true);bothMarks(rt,'characterFormat','emphasis',value);}
});
it('P16-009 native character scale and editable mark',async()=>{
 const rt=await roundtrip(documentOf(fmt({scale:115})));expect(w(rt,'w')).toBe('115');expect(o(rt,'text-scale','115%')).toBe(true);bothMarks(rt,'characterFormat','scale',115);
 const ed=editor(rt.wh);try{ed.commands.selectAll();ed.commands.setMark('characterFormat',{scale:80});expect(getMark(ed,'characterFormat')?.scale).toBe(80);}finally{ed.destroy();}
});
it('P16-010 threshold kerning mapped to effective ODF on/off',async()=>{
 const rt=await roundtrip(documentOf(fmt({kerning:14})));expect(w(rt,'kern')).toBe('28');expect(o(rt,'letter-kerning','false')).toBe(true);
 const word=editor(rt.wh),odf=editor(rt.oh);try{expect(getMark(word,'characterFormat')?.kerning).toBe(14);expect(getMark(odf,'characterFormat')?.kerning).toBe('off');}finally{word.destroy();odf.destroy();}
 const active=await roundtrip(documentOf(fmt({kerning:0})));expect(['0','0pt']).toContain(w(active,'kern'));expect(o(active,'letter-kerning','true')).toBe(true);bothMarks(active,'characterFormat','kerning',0);
});
