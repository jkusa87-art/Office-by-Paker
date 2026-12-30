import { expect,it } from 'vitest';
import JSZip from 'jszip';
import { blankSlide,newDeck } from '../src/slides/model';
import { importPptx,exportPptx } from '../src/slides/pptx';
it('retains nonplaceholder PPTX layout decorations only where inherited', async()=>{
  const d=newDeck();d.slides=[{els:[{id:'a',type:'rect',x:10,y:15,w:100,h:50,alt:'Slide object',fill:'#123456'}]},{...blankSlide(),hideMaster:true}];
  const z=await JSZip.loadAsync(await exportPptx(d));
  const path='ppt/slideLayouts/slideLayout1.xml',layout=await z.file(path)!.async('string');
  const slide=await z.file('ppt/slides/slide1.xml')!.async('string');
  const shape=slide.match(/<p:sp>[\s\S]*?<\/p:sp>/)![0];
  const decoration=shape.replace('Slide object','Layout decoration');
  const ph=shape.replace('Slide object','Placeholder').replace('<p:nvPr/>','<p:nvPr><p:ph type="title"/></p:nvPr>');
  z.file(path,layout.replace('</p:spTree>',decoration+ph+'</p:spTree>'));
  const back=await importPptx(await z.generateAsync({type:'uint8array'}));
  expect(back.slides[0].els.map(e=>e.alt)).toEqual(['Layout decoration','Slide object']);
  expect(back.slides[1].els).toHaveLength(0);
  expect((await importPptx(await exportPptx(back))).slides[0].els.map(e=>e.alt)).toEqual(['Layout decoration','Slide object']);
});
it('joins multilevel chart category caches without replacing quarter labels with years',async()=>{
  const d=newDeck();
  d.slides=[{els:[{id:'c',type:'chart',x:10,y:10,w:400,h:250,ch:{
    type:'column',title:'Sales',cats:['Q1','Q2','Q1','Q2'],series:[{name:'Revenue',vals:[1,2,3,4]}]}}]}];
  const z=await JSZip.loadAsync(await exportPptx(d));
  const path='ppt/charts/chart1.xml',xml=await z.file(path)!.async('string');
  const cache='<c:cat><c:multiLvlStrRef><c:f>Sheet1!$A$2:$B$5</c:f><c:multiLvlStrCache><c:ptCount val="4"/><c:lvl><c:pt idx="0"><c:v>Q1</c:v></c:pt><c:pt idx="1"><c:v>Q2</c:v></c:pt><c:pt idx="2"><c:v>Q1</c:v></c:pt><c:pt idx="3"><c:v>Q2</c:v></c:pt></c:lvl><c:lvl><c:pt idx="0"><c:v>2025</c:v></c:pt><c:pt idx="2"><c:v>2026</c:v></c:pt></c:lvl></c:multiLvlStrCache></c:multiLvlStrRef></c:cat>';
  const updated=xml.replace(/<c:cat>[\s\S]*?<\/c:cat>/,cache);
  expect(updated).not.toBe(xml);
  z.file(path,updated);
  const back=await importPptx(await z.generateAsync({type:'uint8array'}));
  expect(back.slides[0].els[0].ch).toMatchObject({cats:['2025 / Q1','2025 / Q2','2026 / Q1','2026 / Q2'],series:[{name:'Revenue',vals:[1,2,3,4]}]});
});
