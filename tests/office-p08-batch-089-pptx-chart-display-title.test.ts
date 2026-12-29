import { expect,it } from 'vitest';
import JSZip from 'jszip';
import { newDeck } from '../src/slides/model';
import { exportPptx,importPptx } from '../src/slides/pptx';

it('imports linked chart display titles without including formulas and preserves rich title paragraphs',async()=>{
  const deck=newDeck();
  deck.slides[0].els=[{id:'a',type:'chart',x:10,y:15,w:300,h:200,ch:{type:'column',title:'Title',cats:['A'],series:[{name:'Series',vals:[10]}]}}];
  const z=await JSZip.loadAsync(await exportPptx(deck)),path='ppt/charts/chart1.xml';
  const base=await z.file(path)!.async('string');
  const read=async(title:string)=>{
    z.file(path,base.replace(/<c:title>[\s\S]*?<\/c:title>/,title));
    const back=await importPptx(await z.generateAsync({type:'uint8array'}));
    return back.slides[0].els[0].ch;
  };
  const linked=await read('<c:title><c:tx><c:strRef><c:f>Sheet1!$A$1</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>Annual sales</c:v></c:pt></c:strCache></c:strRef></c:tx></c:title>');
  expect(linked?.title).toBe('Annual sales');
  expect(linked?.series[0].vals).toEqual([10]);
  const rich=await read('<c:title><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:t>Annual </a:t></a:r><a:r><a:t>sales</a:t></a:r></a:p><a:p><a:r><a:t>2026</a:t></a:r></a:p></c:rich></c:tx></c:title>');
  expect(rich?.title).toBe('Annual sales\n2026');
});
