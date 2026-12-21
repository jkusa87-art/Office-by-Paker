import {it,expect} from 'vitest';
import {writeFileSync,readFileSync} from 'node:fs';
import JSZip from 'jszip';
import {newDeck,blankSlide} from '../src/slides/model';
import {exportOdp,importOdp} from '../src/slides/odp';
import {exportPptx,importPptx} from '../src/slides/pptx';

function sample(text='MARK'){
  const d=newDeck();
  d.slides.push(blankSlide(),blankSlide());
  d.slides[1].notes=text;
  d.slides[2].notes='Koniec';
  return d;
}
async function odp(edit:(xml:string)=>string) {
  const zip=await JSZip.loadAsync(await exportOdp(sample()));
  zip.file('content.xml',edit(await zip.file('content.xml')!.async('string')));
  return (await importOdp(await zip.generateAsync({type:'uint8array'}))).slides[1].notes;
}
async function ppt(edit:(xml:string)=>string) {
  const zip=await JSZip.loadAsync(await exportPptx(sample()));
  const path='ppt/notesSlides/notesSlide1.xml';
  zip.file(path,edit(await zip.file(path)!.async('string')));
  return (await importPptx(await zip.generateAsync({type:'uint8array'}))).slides[1].notes;
}
it('resolves ODP page fields in presenter text',async()=>{
  expect(await odp(x=>x.replace('MARK','Slajd <text:page-number>1</text:page-number>'))).toBe('Slajd 2');
});
it('keeps ODP list markers in plain speaker notes',async()=>{
  expect(await odp(x=>x.replace('<text:p>MARK</text:p>','<text:list><text:list-item><text:p>Plan</text:p></text:list-item></text:list>'))).toBe('• Plan');
});
it('includes extra ODP note shapes in reading order',async()=>{
  expect(await odp(x=>x.replace('</presentation:notes>','<draw:custom-shape><text:p>Extra</text:p></draw:custom-shape></presentation:notes>'))).toBe('MARK\nExtra');
});
it('resolves slide number fields without cached text in PPTX notes',async()=>{
  expect(await ppt(x=>x.replace('<a:t>MARK</a:t></a:r>','<a:t>Slajd </a:t></a:r><a:fld type="slidenum"><a:t/></a:fld>'))).toBe('Slajd 2');
});
it('keeps PPTX bullet markers on notes',async()=>{
  expect(await ppt(x=>x.replace('<a:p><a:r>','<a:p><a:pPr><a:buChar char="–"/></a:pPr><a:r>'))).toBe('– MARK');
});
it('preserves ordered PPTX lists',async()=>{
  const para=(v:string)=>'<a:p><a:pPr><a:buAutoNum type="arabicPeriod"/></a:pPr><a:r><a:t>'+v+'</a:t></a:r></a:p>';
  expect(await ppt(x=>x.replace(/<a:p>.*?<\/a:p>/,para('A')+para('B')))).toBe('1. A\n2. B');
});
it('does not duplicate PPTX fallback note content',async()=>{
  const wrap='<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="p">$&</mc:Choice><mc:Fallback>$&</mc:Fallback></mc:AlternateContent>';
  expect(await ppt(x=>x.replace(/<p:sp>.*<\/p:sp>/,wrap))).toBe('MARK');
});
it.each(['odp','pptx'])('removes invalid XML controls in %s without losing remaining notes',async kind=>{
  const d=sample('Wstęp\u0001\nPlan');
  const back=kind==='odp'?await importOdp(await exportOdp(d)):await importPptx(await exportPptx(d));
  expect(back.slides[1].notes).toBe('Wstęp\nPlan');
});
it('keeps notes on the right slides through conversion',async()=>{
  const text='Początek\n\n• Zażółć gęślą jaźń\nKoniec & pytania';
  const d=sample(text);
  const o=await exportOdp(d),p=await exportPptx(d);
  if(process.env.OBP_NOTES_SAMPLE){
    writeFileSync('../notes158.odp',o); writeFileSync('../notes158.pptx',p);
  }
  const lo=process.env.OBP_NOTES_COMPARE;
  for(const copy of [await importOdp(lo?readFileSync('../lo158/notes158.odp'):o),await importPptx(lo?readFileSync('../lo158/notes158.pptx'):p)]){
    expect(copy.slides.map(s=>s.notes)).toEqual([undefined,text,'Koniec']);
  }
});
