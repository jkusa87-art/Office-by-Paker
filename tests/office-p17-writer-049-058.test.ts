import {it,expect} from 'vitest';
import JSZip from 'jszip';
import {exportDocx} from '../src/io/docx-export';
import {importDocx} from '../src/io/docx-import';
import {exportOdt} from '../src/io/odt-export';
import {importOdt} from '../src/io/odt-import';
import {defaultPage,normalizePage,noteLabel} from '../src/io/page';
import {normalizeNoteSettings,wordNoteXml,type NoteSettings} from '../src/io/note-format';
import type {PMNode} from '../src/io/util';
const doc:PMNode={type:'doc',content:[{type:'paragraph',content:[
 {type:'text',text:'Hi'},{type:'footnote',attrs:{text:'Foot'}},{type:'footnote',attrs:{text:'End',kind:'end'}},
]}]};
async function rt(footnoteSettings?:NoteSettings,endnoteSettings?:NoteSettings){
 const page=normalizePage({...defaultPage(),footnoteSettings,endnoteSettings});
 const a=await exportDocx(doc,'Test',page),b=await exportOdt(doc,'Test',page);
 const az=await JSZip.loadAsync(a),bz=await JSZip.loadAsync(b);
 return {w:(await importDocx(a)).page,o:(await importOdt(b)).page,
  wx:await az.file('word/settings.xml')!.async('string'),
  ox:await bz.file('styles.xml')!.async('string'),oc:await bz.file('content.xml')!.async('string')};
}
it('P17-049 imports and exports Roman footnote numbering natively, with matching labels',async()=>{
 const r=await rt({format:'upperRoman'});
 expect(r.w?.footnoteSettings?.format).toBe('upperRoman');expect(r.o?.footnoteSettings?.format).toBe('upperRoman');
 expect(r.wx).toContain('<w:numFmt w:val="upperRoman"');expect(r.ox).toContain('style:num-format="I"');
 expect(r.oc).toContain('<text:note-citation>I</text:note-citation>');
 expect(noteLabel(r.o?.footnoteSettings,3)).toBe('IV');
});
it('P17-050 preserves alphabetic endnote format separately from footnotes',async()=>{
 const r=await rt({format:'upperRoman'},{format:'lowerLetter'});
 expect(r.w?.endnoteSettings?.format).toBe('lowerLetter');expect(r.o?.endnoteSettings?.format).toBe('lowerLetter');
 expect(r.w?.footnoteSettings?.format).toBe('upperRoman');
 expect(r.ox).toContain('style:num-format="a"');expect(r.oc).toContain('<text:note-citation>a</text:note-citation>');
});
it('P17-051 retains an independent initial footnote number',async()=>{
 const r=await rt({start:8});
 expect(r.w?.footnoteSettings?.start).toBe(8);expect(r.o?.footnoteSettings?.start).toBe(8);
 expect(r.oc).toContain('<text:note-citation>8</text:note-citation>');
 expect(noteLabel(r.o?.footnoteSettings,1)).toBe('9');
});
it('P17-052 retains an independent initial endnote number, rejects invalid values',async()=>{
 const r=await rt({start:8},{start:13});
 expect(r.w?.endnoteSettings?.start).toBe(13);expect(r.o?.endnoteSettings?.start).toBe(13);
 expect(r.oc).toContain('<text:note-citation>13</text:note-citation>');
 expect(normalizeNoteSettings({start:-1},'end')).toBeUndefined();
 expect(normalizeNoteSettings({start:1.5},'end')).toBeUndefined();
});
it('P17-053 preserves native footnote restart modes and initial section property overrides',async()=>{
 const r=await rt({restart:'page'});
 expect(r.w?.footnoteSettings?.restart).toBe('page');expect(r.o?.footnoteSettings?.restart).toBe('page');
 expect(r.wx).toContain('<w:numRestart w:val="eachPage"');expect(r.ox).toContain('text:start-numbering-at="page"');
 const z=new JSZip(),ns='http://schemas.openxmlformats.org/wordprocessingml/2006/main';
 z.file('word/document.xml',`<w:document xmlns:w="${ns}"><w:body><w:p><w:r><w:t>Start</w:t></w:r></w:p><w:sectPr><w:footnotePr><w:numStart w:val="9"/></w:footnotePr></w:sectPr></w:body></w:document>`);
 z.file('word/settings.xml',`<w:settings xmlns:w="${ns}"><w:footnotePr><w:numFmt w:val="upperRoman"/><w:numStart w:val="2"/></w:footnotePr></w:settings>`);
 expect((await importDocx(await z.generateAsync({type:'uint8array'}))).page?.footnoteSettings).toMatchObject({start:9,format:'upperRoman'});
});
it('P17-054 retains independent endnote restart policy and avoids unsupported format values',async()=>{
 const w=await rt(undefined,{restart:'section'}),o=await rt(undefined,{restart:'chapter'});
 expect(w.w?.endnoteSettings?.restart).toBe('section');expect(w.wx).toContain('<w:numRestart w:val="eachSect"');
 expect(o.o?.endnoteSettings?.restart).toBe('chapter');expect(o.ox).toContain('text:start-numbering-at="chapter"');
 expect(normalizeNoteSettings({restart:'page'},'end')).toBeUndefined();
});
it('P17-055 preserves true native below-text footnote placement rather than always putting it at page bottom',async()=>{
 const r=await rt({position:'beneathText'});
 expect(r.w?.footnoteSettings?.position).toBe('beneathText');expect(r.o?.footnoteSettings?.position).toBe('beneathText');
 expect(r.wx).toContain('<w:pos w:val="beneathText"');expect(r.ox).toContain('text:footnotes-position="text"');
 expect(wordNoteXml({position:'docEnd'},'foot')).toBe('');
});
it('P17-056 preserves native Word placement at the end of a section for endnotes',async()=>{
 const r=await rt(undefined,{position:'sectEnd'});
 expect(r.w?.endnoteSettings?.position).toBe('sectEnd');expect(r.wx).toContain('<w:pos w:val="sectEnd"');
 expect(normalizeNoteSettings({position:'pageBottom'},'end')).toBeUndefined();
});
it('P17-057 preserves ODT footnote affixes safely, with matching cached citation',async()=>{
 const r=await rt({prefix:'<',suffix:'&'});
 expect(r.o?.footnoteSettings).toEqual({prefix:'<',suffix:'&'});
 expect(r.ox).toContain('style:num-prefix="&lt;" style:num-suffix="&amp;"');
 expect(r.oc).toContain('<text:note-citation>&lt;1&amp;</text:note-citation>');
 expect(wordNoteXml({prefix:'x',suffix:'y'},'foot')).toBe('');
 expect(normalizeNoteSettings({prefix:'\uD800\u0000\uFFFF😀'},'foot')?.prefix).toBe('�😀');
});
it('P17-058 preserves ODT endnote affixes independently and does not inject defaults into old documents',async()=>{
 const r=await rt({prefix:'(',suffix:')'},{prefix:'[',suffix:']'});
 expect(r.o?.endnoteSettings).toEqual({prefix:'[',suffix:']'});
 expect(r.oc).toContain('<text:note-citation>[1]</text:note-citation>');
 expect(r.oc).toContain('<text:note-citation>(1)</text:note-citation>');
 const clean=await rt();expect(clean.w?.footnoteSettings).toBeUndefined();expect(clean.o?.footnoteSettings).toBeUndefined();
});
