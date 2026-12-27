import { it, expect } from 'vitest';
import JSZip from 'jszip';
import { newDeck, blankSlide } from '../src/slides/model';
import { exportPptx, importPptx } from '../src/slides/pptx';
import { exportOdp, importOdp } from '../src/slides/odp';
import { importDocx } from '../src/io/docx-import';
import { importOdt } from '../src/io/odt-import';
import { parseOfficeXml, officeRelationships, internalPartPath } from '../src/io/office-xml';
import { imageSize, colorToHex } from '../src/io/util';
const bytes = (z: JSZip) => z.generateAsync({type:'uint8array'});
async function edit(z: JSZip, p: string, change: (s: string)=>string) {
  z.file(p, change(await z.file(p)!.async('string')));
}
const presentationZip = async () => JSZip.loadAsync(await exportPptx(newDeck()));
const odpZip = async () => JSZip.loadAsync(await exportOdp(newDeck()));
it('P02-093 rejects corrupt XML rather than opening a blank document or silently ignoring corrupt styles',async()=>{
  for (const [path,open] of [
    ['word/document.xml',importDocx],['content.xml',importOdt],
    ['ppt/presentation.xml',importPptx],['content.xml',importOdp],
  ] as const) {
    const z=new JSZip();z.file(path,'<bad>');await expect(open(await bytes(z))).rejects.toThrow('XML');
  }
  const z=await presentationZip();z.file('ppt/theme/theme1.xml','<bad>');
  await expect(importPptx(await bytes(z))).rejects.toThrow('XML');
  expect(()=>parseOfficeXml('<!DOCTYPE root><root/>')).toThrow('XML');
  expect(parseOfficeXml('<root/>').documentElement.localName).toBe('root');
});
it('P02-094 requires the ODP presentation body and does not import nested drawing pages as slides',async()=>{
  const z=await odpZip();
  await edit(z,'content.xml',s=>s.replace('<office:presentation>','<office:drawing>').replace('</office:presentation>','</office:drawing>'));
  await expect(importOdp(await bytes(z))).rejects.toThrow('brak prezentacji');
  const nested=await odpZip();
  await edit(nested,'content.xml',s=>s.replace('</draw:page>','<draw:g><draw:page/></draw:g></draw:page>'));
  expect((await importOdp(await bytes(nested))).slides).toHaveLength(1);
});
it('P02-095 rejects missing or invalid referenced slide parts instead of silently dropping them',async()=>{
  const d=newDeck();d.slides.push(blankSlide());
  const z=await JSZip.loadAsync(await exportPptx(d));z.remove('ppt/slides/slide2.xml');
  await expect(importPptx(await bytes(z))).rejects.toThrow('brak pliku slajdu');
  const wrong=await presentationZip();wrong.file('ppt/slides/slide1.xml','<root/>');
  await expect(importPptx(await bytes(wrong))).rejects.toThrow('niepoprawny slajd');
  const rel=await presentationZip();rel.remove('ppt/_rels/presentation.xml.rels');
  await expect(importPptx(await bytes(rel))).rejects.toThrow('brak relacji slajdu');
});
it('P02-096 recognizes prefixed OPC relationships while ignoring foreign elements',async()=>{
  const ns='http://schemas.openxmlformats.org/package/2006/relationships';
  expect(officeRelationships(parseOfficeXml('<r:Relationships xmlns:r="'+ns+'" xmlns:x="urn:other"><r:Relationship Id="yes"/><x:Relationship Id="no"/></r:Relationships>')).map(x=>x.getAttribute('Id'))).toEqual(['yes']);
  const legacy=parseOfficeXml('<Relationships xmlns:x="urn:other"><Relationship Id="legacy"/><x:Relationship Id="foreign"/><Nested><Relationship Id="nested"/></Nested></Relationships>');
  expect(()=>officeRelationships(legacy)).toThrow('relacji Office');
  expect(officeRelationships(legacy,true).map(x=>x.getAttribute('Id'))).toEqual(['legacy']);
  expect(()=>officeRelationships(parseOfficeXml('<Relationships xmlns="urn:other"><Relationship/></Relationships>'),true)).toThrow('relacji Office');
  const z=await presentationZip();
  await edit(z,'ppt/_rels/presentation.xml.rels',s=>s.replace('<Relationships xmlns=','<r:Relationships xmlns:r=').replace('</Relationships>','</r:Relationships>').replace(/<Relationship /g,'<r:Relationship '));
  expect((await importPptx(await bytes(z))).slides[0].els.length).toBeGreaterThan(0);
});
it('P02-097 does not interpret external or escaping targets as package parts',async()=>{
  expect(internalPartPath('ppt/slides/slide1.xml','../media/a%20b.png')).toBe('ppt/media/a%20b.png');
  expect(internalPartPath('ppt/slides/slide1.xml','/ppt/media/a.png')).toBe('ppt/media/a.png');
  for(const target of ['../../../secret.png','../%2e%2e/a.png','../media/a%2fb.png','https://example.com/a.png','//host/a.png','..\\a.png']) expect(internalPartPath('ppt/slides/slide1.xml',target)).toBeNull();
  const z=await presentationZip();
  await edit(z,'ppt/_rels/presentation.xml.rels',s=>s.replace('Target="slides/slide1.xml"','Target="ppt/slides/slide1.xml" TargetMode="External"'));
  await expect(importPptx(await bytes(z))).rejects.toThrow('brak relacji slajdu');
});
it('P02-098 rejects unusable slide dimensions and preserves valid sizes',async()=>{
  const original=await presentationZip(); expect((await importPptx(await bytes(original))).w).toBe(960);
  for(const v of ['0','-1','abc','12345px','999999999999999999999']){
    const z=await presentationZip();await edit(z,'ppt/presentation.xml',s=>s.replace(/(<p:sldSz cx=")[^"]+/, (_,prefix:string)=>prefix+v));
    await expect(importPptx(await bytes(z))).rejects.toThrow('rozmiar slajdu');
  }
  const custom=await presentationZip();await edit(custom,'ppt/presentation.xml',s=>s.replace('cx="12192000"','cx="7620000"'));
  expect((await importPptx(await bytes(custom))).w).toBe(600);
});
function webp(kind:string, data:number[]) {
 const b=new Uint8Array(20+data.length+(data.length%2)), d=new DataView(b.buffer);
 b.set(Array.from('RIFF',c=>c.charCodeAt(0)));b.set(Array.from('WEBP'+kind,c=>c.charCodeAt(0)),8);
 d.setUint32(4,b.length-8,true);d.setUint32(16,data.length,true);b.set(data,20);return b;
}
it('P02-099 reads intrinsic WebP sizes for VP8X, VP8L and VP8 frames',()=>{
 const x=webp('VP8X',[0,0,0,0,0x3f,1,0,0xef,0,0]);
 expect(imageSize(x)).toEqual({w:320,h:240});
 const bits=(319|(239<<14))>>>0;
 const lossless=webp('VP8L',[0x2f,bits&255,(bits>>>8)&255,(bits>>>16)&255,bits>>>24]);
 expect(imageSize(lossless)).toEqual({w:320,h:240});
 const lossy=webp('VP8 ',[0,0,0,0x9d,1,0x2a,0x40,1,0xf0,0]);
 expect(imageSize(lossy)).toEqual({w:320,h:240});
 expect(imageSize(x.slice(0,-1))).toBeNull();lossless[24]|=0x80;expect(imageSize(lossless)).toBeNull();
});
it('P02-100 exports valid decimal and percentage CSS colors, not malformed prefixes',()=>{
 expect(colorToHex('rgb(100%, 50%, 0%)')).toBe('FF8000');
 expect(colorToHex('rgb(10.5 20.25 30.75 / 50%)')).toBe('0B141F');
 expect(colorToHex('rgba(999, -5, 2, 0.5)')).toBe('FF0002');
 for(const bad of ['rgb(1,2,3foo)','rgb(1,2,3) garbage','rgb(1 2 3 /)','rgb(1,2,3,garbage)']) expect(colorToHex(bad)).toBeNull();
});
