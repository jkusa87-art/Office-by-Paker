import { expect,it } from 'vitest';
import JSZip from 'jszip';
import { newDeck } from '../src/slides/model';
import { exportPptx,importPptx } from '../src/slides/pptx';

it('imports non-connector DrawingML line shapes as editable line or arrow objects',async()=>{
  const deck=newDeck();
  deck.slides[0].els=[
    {id:'a',type:'arrow',x:10,y:15,w:100,h:50,line:'#123456',lineW:2,fv:true,alt:'Arrow'},
    {id:'b',type:'line',x:50,y:80,w:70,h:0,line:'#234567',lineW:3,alt:'Line'}
  ];
  const z=await JSZip.loadAsync(await exportPptx(deck)), path='ppt/slides/slide1.xml';
  z.file(path,(await z.file(path)!.async('string')).replace(/p:cxnSp/g,'p:sp').replace(/p:nvCxnSpPr/g,'p:nvSpPr').replace(/p:cNvCxnSpPr/g,'p:cNvSpPr'));
  const d=await importPptx(await z.generateAsync({type:'uint8array'}));
  expect(d.slides[0].els[0]).toMatchObject({type:'arrow',x:10,y:15,w:100,h:50,line:'#123456',lineW:2,fv:true,alt:'Arrow'});
  expect(d.slides[0].els[1]).toMatchObject({type:'line',x:50,y:80,w:70,h:0,line:'#234567',lineW:3,alt:'Line'});
  expect((await importPptx(await exportPptx(d))).slides[0].els.map(e=>e.type)).toEqual(['arrow','line']);
});
