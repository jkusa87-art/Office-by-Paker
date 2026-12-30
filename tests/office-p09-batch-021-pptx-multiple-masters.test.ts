import { expect,it } from 'vitest';
import JSZip from 'jszip';
import { newDeck,blankSlide,slideBg } from '../src/slides/model';
import { exportPptx,importPptx } from '../src/slides/pptx';

it('retains the correct decorations and background of a distinct master instead of using the first master on every slide',async()=>{
  const d=newDeck();
  d.slides=[blankSlide(),{els:[{id:'t',type:'text',x:150,y:50,w:300,h:100,paras:[{runs:[{t:'Second slide'}]}]}]},{els:[],hideMaster:true}];
  d.master={bg:'#102030',els:[{id:'m',type:'rect',alt:'First logo',x:10,y:15,w:100,h:50,fill:'#223344'}]};
  const z=await JSZip.loadAsync(await exportPptx(d)),read=(path:string)=>z.file(path)!.async('string');
  z.file('ppt/slideMasters/slideMaster2.xml',(await read('ppt/slideMasters/slideMaster1.xml')).replace('First logo','Second logo').replace(/val="102030"/i,'val="FFFFFF"'));
  z.file('ppt/slideMasters/_rels/slideMaster2.xml.rels',(await read('ppt/slideMasters/_rels/slideMaster1.xml.rels')).replace('slideLayout1.xml','slideLayout2.xml'));
  z.file('ppt/slideLayouts/slideLayout2.xml',await read('ppt/slideLayouts/slideLayout1.xml'));
  z.file('ppt/slideLayouts/_rels/slideLayout2.xml.rels',(await read('ppt/slideLayouts/_rels/slideLayout1.xml.rels')).replace('slideMaster1.xml','slideMaster2.xml'));
  for(const n of [2,3]){
    const path='ppt/slides/_rels/slide'+n+'.xml.rels';
    z.file(path,(await read(path)).replace('slideLayout1.xml','slideLayout2.xml'));
  }
  z.file('ppt/presentation.xml',(await read('ppt/presentation.xml')).replace('</p:sldMasterIdLst>','<p:sldMasterId id="2147483650" r:id="rIdMASTER2"/></p:sldMasterIdLst>'));
  z.file('ppt/_rels/presentation.xml.rels',(await read('ppt/_rels/presentation.xml.rels')).replace('</Relationships>','<Relationship Id="rIdMASTER2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster2.xml"/></Relationships>'));
  const ct='[Content_Types].xml';
  z.file(ct,(await read(ct)).replace('</Types>','<Override PartName="/ppt/slideMasters/slideMaster2.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/><Override PartName="/ppt/slideLayouts/slideLayout2.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/></Types>'));
  const back=await importPptx(await z.generateAsync({type:'uint8array'}));
  expect(back.master?.els[0].alt).toBe('First logo');
  expect(slideBg(back,back.slides[0])).toBe('#102030');
  expect(back.slides[0].hideMaster).toBeFalsy();
  expect(back.slides[1].hideMaster).toBe(true);
  expect(slideBg(back,back.slides[1])).toBe('#ffffff');
  expect(back.slides[1].els[0]).toMatchObject({type:'rect',alt:'Second logo',x:10,y:15});
  expect(back.slides[1].els[1].paras?.[0].runs[0].t).toBe('Second slide');
  expect(back.slides[2].hideMaster).toBe(true);
  expect(back.slides[2].els).toHaveLength(0);
  expect(slideBg(back,back.slides[2])).toBe('#ffffff');
  const roundtrip=await importPptx(await exportPptx(back));
  expect(slideBg(roundtrip,roundtrip.slides[1])).toBe('#ffffff');
  expect(roundtrip.slides[1].hideMaster).toBe(true);
  expect(roundtrip.slides[1].els.map(e=>e.alt??'')).toEqual(['Second logo','']);
});
