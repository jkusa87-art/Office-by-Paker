import { expect,it } from 'vitest';
import JSZip from 'jszip';
import { newDeck } from '../src/slides/model';
import { exportPptx,importPptx } from '../src/slides/pptx';
import { exportOdp,importOdp } from '../src/slides/odp';

it('writes invisible outlines on shapes and text boxes to PPTX and ODP without affecting visible outlines',async()=>{
  const deck=newDeck();
  deck.slides[0].els=[
    {id:'a',type:'rect',x:10,y:15,w:100,h:50,fill:'#ffffff',line:'#112233',lineW:0},
    {id:'b',type:'text',x:130,y:15,w:100,h:50,paras:[{runs:[{t:'Tekst'}]}],line:'#445566',lineW:0},
    {id:'c',type:'ellipse',x:250,y:15,w:100,h:50,fill:'#ffffff',line:'#778899',lineW:2}
  ];
  const pptx=await exportPptx(deck),z=await JSZip.loadAsync(pptx);
  const xml=await z.file('ppt/slides/slide1.xml')!.async('string');
  expect(xml.match(/<a:ln><a:noFill\/><\/a:ln>/g)).toHaveLength(2);
  const pp=(await importPptx(pptx)).slides[0].els;
  expect(pp.map(e=>e.line)).toEqual([undefined,undefined,'#778899']);
  expect(pp[2].lineW).toBe(2);

  const odp=await exportOdp(deck);
  const od=(await importOdp(odp)).slides[0].els;
  expect(od.map(e=>e.line)).toEqual([undefined,undefined,'#778899']);
  expect(od[2].lineW).toBeCloseTo(2,1);
  expect(od[1].paras?.[0].runs[0].t).toBe('Tekst');
});
