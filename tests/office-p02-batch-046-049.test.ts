import {expect,it} from 'vitest';
import {escapeXml,mimeFromName,imageSize,expandToc,type PMNode} from '../src/io/util';
import {exportPptx,importPptx} from '../src/slides/pptx';
import {exportOdp,importOdp} from '../src/slides/odp';
import {newDeck} from '../src/slides/model';

it('P02-046 invalid UTF-16 is replaced in XML exports without corrupting valid supplementary characters',async()=>{
 const input='A\uD800B\uDC00C😀 &';
 expect(escapeXml(input)).toBe('A\uFFFDB\uFFFDC😀 &amp;');
 expect(escapeXml('\uD800\u0000\uDC00')).toBe('\uFFFD\uFFFD');
 const deck=newDeck();
 deck.slides[0].els[0].paras=[{runs:[{t:input}]}];
 for(const [save,open] of [[exportPptx,importPptx],[exportOdp,importOdp]] as const){
  const result=await open(await save(deck));
  expect(result.slides[0].els[0].paras![0].runs.map(r=>r.t).join('')).toBe('A\uFFFDB\uFFFDC😀 &');
 }
});
it('P02-047 unsupported file extensions never resolve to inherited JS properties',()=>{
 expect(mimeFromName('picture.constructor')).toBeNull();
 expect(mimeFromName('picture.__proto__')).toBeNull();
 expect(mimeFromName('picture.PNG')).toBe('image/png');
});
it('P02-048 image dimensions require real supported headers and accept legacy BMP core dimensions',()=>{
 const fake=new Uint8Array(33);fake.set([137,80]);expect(imageSize(fake)).toBeNull();
 const png=new Uint8Array(33);png.set([137,80,78,71,13,10,26,10,0,0,0,13,73,72,68,82]);
 const view=new DataView(png.buffer);view.setUint32(16,123);view.setUint32(20,45);
 expect(imageSize(png)).toEqual({w:123,h:45});expect(imageSize(png.slice(0,24))).toBeNull();
 view.setUint32(20,0);expect(imageSize(png)).toBeNull();
 const gif=Uint8Array.from([71,73,70,56,57,97,5,0,8,0,0,0,0]);
 expect(imageSize(gif)).toEqual({w:5,h:8});gif[5]=0;expect(imageSize(gif)).toBeNull();
 const core=new Uint8Array(26);core.set([66,77]);const d=new DataView(core.buffer);
 d.setUint32(14,12,true);d.setUint16(18,640,true);d.setUint16(20,480,true);
 expect(imageSize(core)).toEqual({w:640,h:480});expect(imageSize(core.slice(0,24))).toBeNull();
 const bmp=new Uint8Array(54);bmp.set([66,77]);const b=new DataView(bmp.buffer);
 b.setUint32(14,40,true);b.setInt32(18,640,true);b.setInt32(22,-480,true);
 expect(imageSize(bmp)).toEqual({w:640,h:480});
});
it('P02-049 invalid heading levels cannot crash or exhaust memory when exporting the table of contents',()=>{
 const levels=[-2,1.5,Infinity,1e9,3];
 const doc:PMNode={type:'doc',content:[...levels.map((level,i)=>({type:'heading',attrs:{level},content:[{type:'text',text:'H'+i}]})),{type:'toc'}]};
 const expanded=expandToc(doc);
 const lines=expanded.content!.slice(levels.length+1).map(n=>n.content![0].text);
 expect(lines).toEqual(['H0','H1','H2','\u00a0'.repeat(15)+'H3','\u00a0'.repeat(6)+'H4']);
});
