import {afterEach,it,expect} from 'vitest';
import {Editor} from '@tiptap/core';
import {createExtensions} from '../src/writer/extensions';
import {calcHtml} from '../src/writer/clipboard';
import {exportDocx} from '../src/io/docx-export';
import {importDocx} from '../src/io/docx-import';
import {exportOdt} from '../src/io/odt-export';
import {importOdt} from '../src/io/odt-import';
import {newDeck} from '../src/slides/model';
import {exportOdp,importOdp} from '../src/slides/odp';
import JSZip from 'jszip';

const editors:Editor[]=[];
afterEach(()=>{editors.splice(0).forEach(ed=>ed.destroy());document.body.replaceChildren();});
function editor(content:string){const ed=new Editor({extensions:createExtensions(),content});editors.push(ed);return ed;}
async function roundtrip(html:string,check:(ed:Editor)=>void){
 const ed=editor('<p>Before</p>');
 ed.commands.setContent(calcHtml(html));check(ed);
 const docx=await importDocx(await exportDocx(ed.getJSON() as any));
 check(editor(docx.html));
 const odt=await importOdt(await exportOdt(ed.getJSON() as any));
 check(editor(odt.html));
}
function style(ed:Editor){
 let attrs:Record<string,unknown>={};
 ed.state.doc.descendants(n=>{if(n.isText&&n.text==='Sample')attrs=n.marks.find(m=>m.type.name==='textStyle')?.attrs??{};});
 return attrs;
}
it('P05-021 legacy table font face is imported as editable family and survives DOCX/ODT',async()=>{
 await roundtrip('<table><tr><td><font face="Arial">Sample</font></td></tr></table>',ed=>{
  expect(String(style(ed).fontFamily).replace(/["']/g,'')).toBe('Arial');
 });
});
it('P05-022 legacy absolute font size in clipboard tables becomes editable size and survives DOCX/ODT',async()=>{
 await roundtrip('<table><tr><td><font size="5">Sample</font></td></tr></table>',ed=>{
  const size=String(style(ed).fontSize);
  expect(size==='24px'||size==='18pt').toBe(true);
 });
 // P09-042 supports valid relative sizes as editable formatting, not arbitrary CSS.
 await roundtrip('<table><tr><td><font size="+2">Sample</font></td></tr></table>',ed=>{
  const size=String(style(ed).fontSize);expect(size==='24px'||size==='18pt').toBe(true);
 });
 for(const invalid of ['+2px','+1.5','garbage','0','8']) {
  expect(calcHtml('<table><tr><td><font size="'+invalid+'">Sample</font></td></tr></table>')).not.toContain('font-size');
 }
});
it('P05-023 cell alignment is inherited by direct headings without overriding explicit alignment',()=>{
 const html=calcHtml('<table><tr><td align="right"><h2>Sample</h2><h3 style="text-align:center">Other</h3></td></tr></table>');
 const ed=editor(html);
 const aligns:string[]=[];
 ed.state.doc.descendants(n=>{if(n.type.name==='heading')aligns.push(n.attrs.textAlign);});
 expect(aligns).toEqual(['right','center']);
});
it('P05-024 unsupported affine ODP shape transformation is not silently discarded',async()=>{
 const deck=newDeck();
 deck.slides[0].els=[{id:'shape',type:'rect',x:10,y:20,w:100,h:50}];
 const zip=await JSZip.loadAsync(await exportOdp(deck));
 const xml=await zip.file('content.xml')!.async('string');
 const re=/<draw:custom-shape\b/;
 expect(re.test(xml)).toBe(true);
 zip.file('content.xml',xml.replace(re,'<draw:custom-shape draw:transform="rotate (0.5)"'));
 await expect(importOdp(await zip.generateAsync({type:'uint8array'}))).rejects.toThrow(/transformacja obiektu ODP/);
 zip.file('content.xml',xml.replace(re,'<draw:custom-shape draw:transform="translate (1cm 0)"'));
 const back=await importOdp(await zip.generateAsync({type:'uint8array'}));
 expect(back.slides[0].els[0].x).toBeCloseTo(10+72/2.54,1);
});
