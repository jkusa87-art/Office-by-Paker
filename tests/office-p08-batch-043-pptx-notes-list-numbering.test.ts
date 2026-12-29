import { expect,it } from 'vitest';
import JSZip from 'jszip';
import { newDeck } from '../src/slides/model';
import { exportPptx,importPptx } from '../src/slides/pptx';

it('retains alphabetical and Roman numbering when importing speaker notes',async()=>{
  const d=newDeck();
  d.slides[0].notes='First\nSecond\nSeparator\nThird\nFourth';
  const z=await JSZip.loadAsync(await exportPptx(d)), path='ppt/notesSlides/notesSlide1.xml';
  const styles=['<a:buAutoNum type="alphaUcParenR" startAt="2"/>','<a:buAutoNum type="alphaUcParenR"/>','',
    '<a:buAutoNum type="romanLcParenBoth" startAt="4"/>','<a:buAutoNum type="romanLcParenBoth"/>'];
  let i=0;
  z.file(path,(await z.file(path)!.async('string')).replace(/<a:p><a:r>/g,()=>'<a:p><a:pPr>'+styles[i++]+'</a:pPr><a:r>'));
  const back=await importPptx(await z.generateAsync({type:'uint8array'}));
  expect(back.slides[0].notes).toBe('B) First\nC) Second\nSeparator\n(iv) Third\n(v) Fourth');
  expect((await importPptx(await exportPptx(back))).slides[0].notes).toBe(back.slides[0].notes);
});
