import {it,expect,vi} from 'vitest';
import JSZip from 'jszip';
import {importDocx} from '../src/io/docx-import';
import {exportDocx} from '../src/io/docx-export';
import {importOdt} from '../src/io/odt-import';
import {exportOdt} from '../src/io/odt-export';
import {mathmlToLinear,mathmlDocument,MATHML} from '../src/io/mathml';
import {parseEq,eqHtml,eqPlain,ommlToLinear} from '../src/writer/equation';
import {dataUriToBytes,type PMNode} from '../src/io/util';
import {rasterFallback} from '../src/io/raster-image';

const PNG='data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAIAAAABCAYAAAD0In+KAAAABHNCSVQICAgIfAhkiAAAAAFzUkdCAK7OHOkAAAARSURBVAiZY/zPwPCfgYGBAQANBQIA/up4ZwAAAABJRU5ErkJggg==';
const SVG='data:image/svg+xml;base64,'+btoa('<svg xmlns="http://www.w3.org/2000/svg" width="2" height="1" viewBox="0 0 2 1"><rect width="2" height="1" fill="red"/></svg>');
const WEBP='data:image/webp;base64,UklGRjwAAABXRUJQVlA4IDAAAADQAQCdASoCAAEAAUAmJaACdLoB+AADsAD+8ut//NgVzXPv9//S4P0uD9Lg/9KQAAA=';
const body=(...content:PMNode[]):PMNode=>({type:'doc',content:[{type:'paragraph',content}]});
const image=(src:string,fallback?:string):PMNode=>({type:'image',attrs:{src,width:20,height:10,...(fallback?{svgFallback:fallback}:{})}});
const eq=(src:string):PMNode=>({type:'equation',attrs:{src}});
const doc=(xml:string)=>new DOMParser().parseFromString(xml,'application/xml').documentElement;
const linear=(xml:string)=>mathmlToLinear(doc('<math xmlns="'+MATHML+'">'+xml+'</math>'));
const attr=(html:string,name:string)=>new DOMParser().parseFromString(html,'text/html').querySelector('img')?.getAttribute(name);
const M='http://schemas.openxmlformats.org/officeDocument/2006/math';
const run=(s:string)=>'<m:r><m:t>'+s+'</m:t></m:r>';
const frac=(style:string)=>doc('<m:oMath xmlns:m="'+M+'"><m:f><m:fPr><m:type m:val="'+style+'"/></m:fPr><m:num>'+run('n')+'</m:num><m:den>'+run('k')+'</m:den></m:f></m:oMath>');

it('P14-001 Word keeps vector data and native raster alternative through import/export',async()=>{
  expect(rasterFallback(SVG.replace('image/svg+xml','image/png'))).toBeNull();
  const bytes=await exportDocx(body(image(SVG,PNG)));
  const z=await JSZip.loadAsync(bytes);
  expect(await z.file('word/document.xml')!.async('string')).toContain('svgBlip');
  const media=Object.keys(z.files).filter(p=>p.startsWith('word/media/')&&!z.files[p].dir);
  expect(media.filter(p=>p.endsWith('.svg'))).toHaveLength(1);
  expect(media.filter(p=>p.endsWith('.png'))).toHaveLength(1);
  expect(await z.file(media.find(p=>p.endsWith('.svg'))!)!.async('uint8array')).toEqual(dataUriToBytes(SVG)!.bytes);
  expect(await z.file(media.find(p=>p.endsWith('.png'))!)!.async('uint8array')).toEqual(dataUriToBytes(PNG)!.bytes);
  const {html}=await importDocx(bytes);
  expect(attr(html,'src')).toBe(SVG);
  expect(attr(html,'data-svg-fallback')).toBe(PNG);
});

// jsdom does not expose a native image transcoder. Verify the browser API
// integration and real DOCX package with a known valid PNG encoder result.
async function withCanvas(mime:string,run:()=>Promise<void>){
  const decoded={width:2,height:1,close:vi.fn()};
  const draw=vi.fn();
  const data=dataUriToBytes(PNG)!.bytes;
  const decode=vi.fn(async (blob:Blob)=>{expect(blob.type).toBe(mime);return decoded;});
  vi.stubGlobal('createImageBitmap',decode);
  vi.stubGlobal('OffscreenCanvas',class {
    constructor(w:number,h:number){expect([w,h]).toEqual([2,1]);}
    getContext(kind:string){expect(kind).toBe('2d');return {drawImage:draw};}
    async convertToBlob(){return {size:data.byteLength,arrayBuffer:async()=>Uint8Array.from(data).buffer};}
  });
  try{await run();expect(decode).toHaveBeenCalledTimes(1);expect(draw).toHaveBeenCalledWith(decoded,0,0,2,1);expect(decoded.close).toHaveBeenCalledTimes(1);}
  finally{vi.unstubAllGlobals();}
}
it('P14-002 new SVG receives generated raster fallback without rewriting the editor document',async()=>{
  await withCanvas('image/svg+xml',async()=>{
    const source=body(image(SVG),image(SVG)),original=JSON.stringify(source);
    const bytes=await exportDocx(source),html=(await importDocx(bytes)).html;
    expect(attr(html,'src')).toBe(SVG);
    expect(attr(html,'data-svg-fallback')).toBe(PNG);
    expect((html.match(/data-svg-fallback=/g)??[])).toHaveLength(2);
    expect(JSON.stringify(source)).toBe(original);
  });
});
it('P14-003 WebP is converted into native PNG in DOCX without modifying source document',async()=>{
  await withCanvas('image/webp',async()=>{
    const source=body(image(WEBP)),original=JSON.stringify(source);
    const bytes=await exportDocx(source),z=await JSZip.loadAsync(bytes);
    expect(Object.keys(z.files).some(p=>p.endsWith('.png'))).toBe(true);
    expect(Object.keys(z.files).some(p=>p.endsWith('.webp'))).toBe(false);
    expect(attr((await importDocx(bytes)).html,'src')).toBe(PNG);
    expect(JSON.stringify(source)).toBe(original);
  });
});

it('P14-004 ODF preserves SVG and raster alternatives irrespective of their order',async()=>{
  const z=await JSZip.loadAsync(await exportOdt(body(image(SVG,PNG))));
  const xml=await z.file('content.xml')!.async('string');
  const entries=xml.match(/<draw:image [^>]+\/>/g)!;
  expect(entries).toHaveLength(2);expect(entries[0]).toContain('.svg');expect(entries[1]).toContain('.png');
  const manifest=await z.file('META-INF/manifest.xml')!.async('string');
  expect(manifest).toContain('image/svg+xml');expect(manifest).toContain('image/png');
  // Simulate a document in which the preview precedes the source SVG.
  z.file('content.xml',xml.replace(entries.join(''),entries[1]+entries[0]));
  const {html}=await importOdt(await z.generateAsync({type:'uint8array'}));
  expect(attr(html,'src')).toBe(SVG);expect(attr(html,'data-svg-fallback')).toBe(PNG);
});

it('P14-005 foreign MathML honors repeated separators and explicit empty delimiters',()=>{
  expect(linear('<mfenced open="[" close="]" separators="; |"><mi>a</mi><mi>b</mi><mi>c</mi><mi>d</mi></mfenced>')).toBe('[a;b|c|d]');
  expect(linear('<mfenced open="" close="" separators=""><mi>a</mi><mi>b</mi></mfenced>')).toBe('ab');
});
it('P14-006 foreign MathML math operands do not get spurious visible parentheses',()=>{
  expect(linear('<msup><mi>x</mi><mn>2</mn></msup>')).toBe('x^2');
  expect(eqHtml(parseEq('x^2'))).toBe('<i>x</i><sup>2</sup>');
  expect(linear('<msup><mrow><mi>x</mi><mo>+</mo><mi>y</mi></mrow><mn>2</mn></msup>')).toBe('(x + y)^2');
  expect(linear('<mfrac><mi>x</mi><mn>2</mn></mfrac>')).toBe('x/2');
});
it('P14-007 foreign MathML pre- and postscripts remain attached to their base',()=>{
  const src=linear('<mmultiscripts><mi>C</mi><mi>i</mi><mn>2</mn><mprescripts/><mn>6</mn><mn>14</mn></mmultiscripts>')!;
  expect(src).toBe('pre(6;14;C)_i^2');
  const html=eqHtml(parseEq(src));
  expect(html).toContain('eq-prescripts');expect(html).toContain('<sub><i>i</i></sub>');expect(html).toContain('<sup>2</sup>');
  expect(linear('<mmultiscripts><mi>x</mi><none/><mn>2</mn><mprescripts/><none/><mn>3</mn></mmultiscripts>')).toBe('pre(;3;x)^2');
});
it('P14-008 no-bar fractions keep the native DOCX and ODF construction',async()=>{
  expect(ommlToLinear(frac('noBar'))).toBe('binom(n;k)');
  expect(eqPlain('binom(n;k)')).toBe('binom(n;k)');
  expect(eqHtml(parseEq('binom(n;k)'))).toContain('border-bottom:none');
  const z=await JSZip.loadAsync(await exportDocx(body(eq('binom(n;k)'))));
  expect(await z.file('word/document.xml')!.async('string')).toContain('<m:type m:val="noBar"/>');
  const odt=await JSZip.loadAsync(await exportOdt(body(eq('binom(n;k)'))));
  expect(await odt.file('Object 1/content.xml')!.async('string')).toContain('linethickness="0"');
  expect(linear('<mfrac linethickness="0.0pt"><mi>n</mi><mi>k</mi></mfrac>')).toBe('binom(n;k)');
  expect(mathmlToLinear(doc(mathmlDocument('binom(n;k)')))).toBe('binom(n;k)');
});
it('P14-009 skewed fractions keep the native DOCX and ODF construction',async()=>{
  expect(ommlToLinear(frac('skw'))).toBe('slash(n;k)');
  expect(eqHtml(parseEq('slash(n;k)'))).toContain('<sup><i>n</i></sup>/<sub><i>k</i></sub>');
  const z=await JSZip.loadAsync(await exportDocx(body(eq('slash(n;k)'))));
  expect(await z.file('word/document.xml')!.async('string')).toContain('<m:type m:val="skw"/>');
  const odt=await JSZip.loadAsync(await exportOdt(body(eq('slash(n;k)'))));
  expect(await odt.file('Object 1/content.xml')!.async('string')).toContain('bevelled="true"');
  expect(linear('<mfrac bevelled="true"><mi>n</mi><mi>k</mi></mfrac>')).toBe('slash(n;k)');
  expect(mathmlToLinear(doc(mathmlDocument('slash(n;k)')))).toBe('slash(n;k)');
});
it('P14-010 externally edited native ODF expression takes precedence over stale source annotation',async()=>{
  const original=mathmlDocument('x^2');
  expect(mathmlToLinear(doc(original))).toBe('x^2');
  expect(mathmlToLinear(doc(original.replace('<math:mn>2</math:mn>','<math:mn>3</math:mn>')))).toBe('x^3');
  const z=await JSZip.loadAsync(await exportOdt(body(eq('x^2'))));
  const xml=await z.file('Object 1/content.xml')!.async('string');
  z.file('Object 1/content.xml',xml.replace('<math:mn>2</math:mn>','<math:mn>3</math:mn>'));
  const r=await importOdt(await z.generateAsync({type:'uint8array'}));
  expect(r.html).toContain('data-eq="x^3"');
});
