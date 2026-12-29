import { expect, it } from 'vitest';
import JSZip from 'jszip';
import { newDeck, newId } from '../src/slides/model';
import { exportOdp, importOdp } from '../src/slides/odp';
import { exportPptx, importPptx } from '../src/slides/pptx';

it('preserves explicit invisible line and visible arrow in ODP and PPTX', async () => {
  const d = newDeck();
  d.slides[0].els = [
    {id:newId(),type:'line',x:10,y:15,w:100,h:50,line:'#123456',lineW:0},
    {id:newId(),type:'arrow',x:15,y:25,w:70,h:20,line:'#234567',lineW:2},
  ];
  const odp = await exportOdp(d);
  const odpxml = await (await JSZip.loadAsync(odp)).file('content.xml')!.async('string');
  expect(odpxml).toContain('draw:stroke="none"');
  const pptx = await exportPptx(d);
  const pptxxml = await (await JSZip.loadAsync(pptx)).file('ppt/slides/slide1.xml')!.async('string');
  expect(pptxxml).toContain('<a:ln w="0"><a:noFill/>');
  for (const back of [await importOdp(odp),await importPptx(pptx)]) {
    expect(back.slides[0].els[0]).toMatchObject({type:'line',lineW:0});
    expect(back.slides[0].els[1]).toMatchObject({type:'arrow',line:'#234567'});
    expect(back.slides[0].els[1].lineW).toBeCloseTo(2,1);
  }
  // Foreign PPTX can omit the line width when explicitly using noFill.
  const zip = await JSZip.loadAsync(pptx);
  const path = 'ppt/slides/slide1.xml';
  zip.file(path,pptxxml.replace('<a:ln w="0"><a:noFill/>','<a:ln><a:noFill/>'));
  const back=await importPptx(await zip.generateAsync({type:'uint8array'}));
  expect(back.slides[0].els[0].lineW).toBe(0);
});

