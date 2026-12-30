import { expect,it } from 'vitest';
import JSZip from 'jszip';
import { newDeck } from '../src/slides/model';
import { exportPptx,importPptx } from '../src/slides/pptx';

it('retains the insertion formatting of an empty PPTX paragraph through import and re-export',async()=>{
  const deck=newDeck();
  deck.slides[0].els=[{id:'a',type:'text',x:10,y:15,w:300,h:200,paras:[{runs:[{t:'First'}]},{runs:[]}]}];
  const z=await JSZip.loadAsync(await exportPptx(deck)),path='ppt/slides/slide1.xml';
  let i=0;
  z.file(path,(await z.file(path)!.async('string')).replace(/<a:endParaRPr[^>]*\/>/g,match=>i++===1
    ? '<a:endParaRPr sz="2800" b="1" i="1" u="sng"><a:solidFill><a:srgbClr val="123456"/></a:solidFill><a:latin typeface="Noto Sans"/></a:endParaRPr>'
    : match));
  const d=await importPptx(await z.generateAsync({type:'uint8array'}));
  const expected={t:'',size:28,b:true,i:true,u:true,color:'#123456',font:'Noto Sans'};
  expect(d.slides[0].els[0].paras?.[1].runs).toEqual([expected]);
  expect((await importPptx(await exportPptx(d))).slides[0].els[0].paras?.[1].runs).toEqual([expected]);
});
