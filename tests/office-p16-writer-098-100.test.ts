import {it,expect} from 'vitest';
import JSZip from 'jszip';
import {parseEq,eqHtml,eqPlain,ommlToLinear} from '../src/writer/equation';
import {mathmlToLinear,MATHML} from '../src/io/mathml';
import {exportDocx} from '../src/io/docx-export';
import {importDocx} from '../src/io/docx-import';
import {exportOdt} from '../src/io/odt-export';
import {importOdt} from '../src/io/odt-import';

const M='http://schemas.openxmlformats.org/officeDocument/2006/math';
const dom=(x:string)=>new DOMParser().parseFromString(x,'application/xml').documentElement;
const m=(s:string)=>dom('<m:oMath xmlns:m="'+M+'">'+s+'</m:oMath>');
const math=(s:string)=>dom('<math xmlns="'+MATHML+'">'+s+'</math>');
const run=(s:string)=>'<m:r><m:t>'+s+'</m:t></m:r>';
const eq=(src:string)=>({type:'doc',content:[{type:'paragraph',content:[{type:'equation',attrs:{src}}]}]});
const read=async(bytes:Uint8Array,name:string)=>dom(await (await JSZip.loadAsync(bytes)).file(name)!.async('string'));
async function roundtrip(src:string){
 const a=await exportDocx(eq(src)),b=await exportOdt(eq(src));
 return {w:await read(a,'word/document.xml'),o:await read(b,'Object 1/content.xml'),wh:(await importDocx(a)).html,oh:(await importOdt(b)).html};
}
const source=(html:string)=>new DOMParser().parseFromString(html,'text/html').querySelector('[data-eq]')?.getAttribute('data-eq');
const shown=(src:string)=>new DOMParser().parseFromString(eqHtml(parseEq(src)),'text/html');

it('P16-098 combined limits retain three distinct parts and native above/below placement',async()=>{
 const src='limpair(∑;i=1;n)';
 const foreign=math('<munderover><mo>∑</mo><mrow><mi>i</mi><mo>=</mo><mn>1</mn></mrow><mi>n</mi></munderover>');
 expect(eqPlain(mathmlToLinear(foreign)!)).toBe(src);
 const upper='<m:limUpp><m:e><m:limLow><m:e>'+run('∑')+'</m:e><m:lim>'+run('i=1')+'</m:lim></m:limLow></m:e><m:lim>'+run('n')+'</m:lim></m:limUpp>';
 const lower='<m:limLow><m:e><m:limUpp><m:e>'+run('∑')+'</m:e><m:lim>'+run('n')+'</m:lim></m:limUpp></m:e><m:lim>'+run('i=1')+'</m:lim></m:limLow>';
 expect(ommlToLinear(m(upper))).toBe(src);expect(ommlToLinear(m(lower))).toBe(src);
 const rendered=shown(src);
 expect(Array.from(rendered.querySelectorAll('.eq-limpair > span'),el=>el.textContent)).toEqual(['n','∑','i=1']);
 const x=await roundtrip(src);
 expect(x.w.getElementsByTagNameNS(M,'limLow')).toHaveLength(1);
 expect(x.w.getElementsByTagNameNS(M,'limUpp')).toHaveLength(1);
 const native=x.o.getElementsByTagNameNS(MATHML,'munderover')[0];
 expect(Array.from(native.children,el=>el.textContent)).toEqual(['∑','i=1','n']);
 expect(source(x.wh)).toBe(src);expect(source(x.oh)).toBe(src);
});

it('P16-099 native simple mathematical border-box stays an editable structure',async()=>{
 const src='box(x+1)';
 expect(ommlToLinear(m('<m:borderBox><m:e>'+run('x+1')+'</m:e></m:borderBox>'))).toBe(src);
 expect(eqPlain(mathmlToLinear(math('<menclose notation="box"><mi>x</mi><mo>+</mo><mn>1</mn></menclose>'))!)).toBe(src);
 // An unsupported partially hidden box must not be falsely restored as a full box.
 expect(ommlToLinear(m('<m:borderBox><m:borderBoxPr><m:hideTop/></m:borderBoxPr><m:e>'+run('x+1')+'</m:e></m:borderBox>'))).toBe('x+1');
 expect(shown(src).querySelector('.eq-box')?.textContent).toBe('x+1');
 const x=await roundtrip(src);
 expect(x.w.getElementsByTagNameNS(M,'borderBox')[0]?.textContent).toBe('x+1');
 expect(x.o.getElementsByTagNameNS(MATHML,'menclose')[0]?.getAttribute('notation')).toBe('box');
 expect(source(x.wh)).toBe(src);expect(source(x.oh)).toBe(src);
});

it('P16-100 native overbrace and underbrace preserve the mathematical group and its placement',async()=>{
 for(const [name,character,position,tag] of [['overbrace','⏞','top','mover'],['underbrace','⏟','bot','munder']] as const){
  const src=name+'(x+y)';
  const native='<m:groupChr><m:groupChrPr><m:chr m:val="'+character+'"/><m:pos m:val="'+position+'"/></m:groupChrPr><m:e>'+run('x+y')+'</m:e></m:groupChr>';
  expect(ommlToLinear(m(native))).toBe(src);
  expect(eqPlain(mathmlToLinear(math('<'+tag+'><mrow><mi>x</mi><mo>+</mo><mi>y</mi></mrow><mo>'+character+'</mo></'+tag+'>'))!)).toBe(src);
  const rendered=shown(src);
  expect(Array.from(rendered.querySelectorAll('.eq-brace > span'),el=>el.textContent)).toEqual(position==='top'?[character,'x+y']:['x+y',character]);
  const x=await roundtrip(src);
  expect(x.w.getElementsByTagNameNS(M,'groupChr')).toHaveLength(1);
  expect(x.w.getElementsByTagNameNS(M,'chr')[0].getAttributeNS(M,'val')).toBe(character);
  expect(x.w.getElementsByTagNameNS(M,'pos')[0].getAttributeNS(M,'val')).toBe(position);
  expect(x.o.getElementsByTagNameNS(MATHML,tag)[0].children[1].textContent).toBe(character);
  expect(source(x.wh)).toBe(src);expect(source(x.oh)).toBe(src);
 }
});
