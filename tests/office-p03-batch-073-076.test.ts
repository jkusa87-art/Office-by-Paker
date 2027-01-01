import { expectKept } from './keptObject';
import { it, expect } from 'vitest';
import JSZip from 'jszip';
import { importPptx, exportPptx } from '../src/slides/pptx';
import { newDeck, makeTable } from '../src/slides/model';

const slidePath = 'ppt/slides/slide1.xml';
async function edited(source: Uint8Array, changes: Record<string,(xml:string)=>string>) {
  const zip = await JSZip.loadAsync(source);
  for (const [path,change] of Object.entries(changes)) {
    const old = await zip.file(path)!.async('string');
    const next = change(old);
    expect(next).not.toBe(old);
    zip.file(path,next);
  }
  return zip.generateAsync({type:'uint8array'});
}
it('P03-073: separate slide relationships cannot alias the same slide part', async()=>{
  const source = await exportPptx(newDeck());
  const modified = await edited(source,{
    'ppt/presentation.xml': s=>s.replace('</p:sldIdLst>','<p:sldId id="257" r:id="rId900"/></p:sldIdLst>'),
    'ppt/_rels/presentation.xml.rels': s=>s.replace('</Relationships>','<Relationship Id="rId900" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/./slide1.xml"/></Relationships>')
  });
  await expect(importPptx(modified)).rejects.toThrow(/powielony plik slajdu/);
  expect((await importPptx(source)).slides).toHaveLength(1);
});
it('P03-074: malformed shape coordinates are kept and reported, signed offsets and zero extents remain readable',async()=>{
  const deck = newDeck();
  deck.slides[0].els = [{id:'line',type:'line',x:-10,y:20,w:0,h:30}];
  const source = await exportPptx(deck);
  expect((await importPptx(source)).slides[0].els[0]).toMatchObject({type:'line',x:-10,y:20,w:0,h:30});
  for (const bad of ['-1','1x','NaN','1.5','99999999999999999999999']) {
    const malformed=await edited(source,{[slidePath]:s=>s.replace('<a:ext cx="0" cy="381000"/>','<a:ext cx="'+bad+'" cy="381000"/>')});
    await expectKept(malformed);
  }
});
it('P03-075: foreign shapes in a slide tree do not create phantom editable objects',async()=>{
  const source = await exportPptx(newDeck());
  const before = await importPptx(source);
  const modified=await edited(source,{[slidePath]:s=>{
    const real=s.match(/<p:sp>.*?<\/p:sp>/s)![0];
    const foreign=real.replace('<p:sp>','<x:sp xmlns:x="urn:foreign">').replace('</p:sp>','</x:sp>');
    return s.replace('</p:spTree>',foreign+'</p:spTree>');
  }});
  expect((await importPptx(modified)).slides[0].els.map(e=>e.paras)).toEqual(before.slides[0].els.map(e=>e.paras));
});
it('P03-076: invalid PPTX table measurements are treated as unspecified rather than poisoning row and column shares',async()=>{
  const deck=newDeck();
  const t=makeTable(2,2,10,20,100);
  t.h=100;t.colW=[0.4,0.6];t.rowH=[0.4,0.6];t.cells=[['A','B'],['C','D']];
  deck.slides[0].els=[t];
  const source=await exportPptx(deck);
  const baseline=(await importPptx(source)).slides[0].els[0];
  expect(baseline.cells).toEqual(t.cells);
  const modified=await edited(source,{[slidePath]:s=>{
    expect(s).toContain('<a:gridCol w="762000"/>');
    expect(s).toContain('<a:tr h="762000">');
    return s.replace('<a:gridCol w="762000"/>','<a:gridCol w="12x"/>').replace('<a:tr h="762000">','<a:tr h="-100">');
  }});
  const result=(await importPptx(modified)).slides[0].els[0];
  expect(result.cells).toEqual(t.cells);
  expect(result.h).toBe(100);
  for(const shares of [result.colW,result.rowH]){
    expect(shares).toHaveLength(2);
    expect(shares![0]).toBeCloseTo(0.4);
    expect(shares![1]).toBeCloseTo(0.6);
  }
});
