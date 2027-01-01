import {it,expect} from 'vitest';
import JSZip from 'jszip';
import {newDeck,blankSlide,makeTable} from '../src/slides/model';
import {exportPptx,importPptx} from '../src/slides/pptx';
async function sample(){
  const deck=newDeck(),slide=blankSlide(); deck.slides=[slide];
  slide.notes='Pierwsza uwaga';
  const t=makeTable(2,2,10,20,400);
  t.alt='Ceny & ilości';t.lineW=3;t.rowH=[.25,.75];t.colW=[.3,.7];
  t.cells![1]=['Ala','22'];
  const a=makeTable(2,2,10,180,400), b=makeTable(2,2,10,300,400);
  a.grp=b.grp='para';
  slide.els=[t,a,b];
  return exportPptx(deck);
}
it('round trips group geometry, table descriptions and border weight',async()=>{
  const back=await importPptx(await sample());
  const [t,a,b]=back.slides[0].els;
  expect(t.alt).toBe('Ceny & ilości');
  expect(t.lineW).toBe(3);
  expect(a.grp).toBeTruthy();expect(b.grp).toBe(a.grp);
  expect([a.y,b.y]).toEqual([180,300]);
});
it('keeps multiple notes without footers and repairs incomplete table dimensions',async()=>{
  const zip=await JSZip.loadAsync(await sample());
  const path='ppt/slides/slide1.xml',notes='ppt/notesSlides/notesSlide1.xml';
  const box=(type:string)=>`<p:sp><p:nvSpPr><p:nvPr>${type?'<p:ph type="'+type+'"/>':''}</p:nvPr></p:nvSpPr><p:txBody><a:p><a:r><a:t>${type||'Dodatkowa'}</a:t></a:r></a:p></p:txBody></p:sp>`;
  zip.file(notes,(await zip.file(notes)!.async('string')).replace('</p:spTree>',box('body')+box('ftr')+box('')+'</p:spTree>'));
  zip.file(path,(await zip.file(path)!.async('string')).replace('firstRow="1"','firstRow="true"')
    .replace(/<a:gridCol w="\d+"\/>/,'<a:gridCol/>').replace(/<a:tr h="\d+">/,'<a:tr>')
    .replace('descr="Ceny &amp; ilości"','title="Opis"'));
  const slide=(await importPptx(await zip.generateAsync({type:'uint8array'}))).slides[0];
  expect(slide.notes).toBe('Pierwsza uwaga\nbody\nDodatkowa');
  const t=slide.els[0];
  expect(t.hdr).toBe(true);expect(t.alt).toBe('Opis');
  expect(t.h).toBe(80);expect(t.colW![0]).toBeCloseTo(.3);expect(t.rowH![0]).toBeCloseTo(.25);
});
it('keeps data beyond a short grid and resolves encoded part names',async()=>{
  const zip=await JSZip.loadAsync(await sample());
  const rels='ppt/slides/_rels/slide1.xml.rels',notes='ppt/notesSlides/notesSlide1.xml',path='ppt/slides/slide1.xml';
  zip.file(rels,(await zip.file(rels)!.async('string')).replace('notesSlide1.xml','note%201.xml'));
  zip.file('ppt/notesSlides/note 1.xml',await zip.file(notes)!.async('string'));
  zip.remove(notes);
  zip.file(path,(await zip.file(path)!.async('string')).replace(/<a:tblGrid>.*?<\/a:tblGrid>/,'<a:tblGrid/>'));
  const slide=(await importPptx(await zip.generateAsync({type:'uint8array'}))).slides[0];
  expect(slide.notes).toBe('Pierwsza uwaga');
  expect(slide.els[0].colW).toEqual([.5,.5]);
  expect(slide.els[0].cells![1]).toEqual(['Ala','22']);
});

it('inherits paragraph and list-level formatting while honoring explicit overrides',async()=>{
  const zip=await JSZip.loadAsync(await sample());
  const path='ppt/slides/slide1.xml';
  zip.file(path,(await zip.file(path)!.async('string')).replace('</p:spTree>',
    '<p:sp><p:nvSpPr><p:cNvPr id="99" name="Text"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="800000" cy="500000"/></a:xfrm></p:spPr>'+
    '<p:txBody><a:bodyPr/><a:lstStyle><a:lvl2pPr algn="r"><a:buChar char="•"/><a:defRPr i="1" b="1"><a:latin typeface="Arial"/></a:defRPr></a:lvl2pPr></a:lstStyle>'+
    '<a:p><a:pPr lvl="1"><a:defRPr sz="2600" u="sng"><a:solidFill><a:srgbClr val="abcdef"/></a:solidFill></a:defRPr></a:pPr><a:r><a:rPr b="0"/><a:t>Test</a:t></a:r></a:p></p:txBody></p:sp></p:spTree>'));
  const slide=(await importPptx(await zip.generateAsync({type:'uint8array'}))).slides[0];
  const para=slide.els[3].paras![0];
  expect(para).toMatchObject({align:'right',bullet:true});
  expect(para.runs[0]).toMatchObject({i:true,u:true,font:'Arial',color:'#abcdef',size:26});
  expect(para.runs[0].b).toBeFalsy();
});

async function changedTable(edit:(s:string)=>string){
  const zip=await JSZip.loadAsync(await sample());
  const path='ppt/slides/slide1.xml';
  zip.file(path,edit(await zip.file(path)!.async('string')));
  return (await importPptx(await zip.generateAsync({type:'uint8array'}))).slides[0].els[0];
}
it('recognizes Impress styled headers unless firstRow is explicitly disabled',async()=>{
  expect((await changedTable(s=>s.replace(' firstRow="1"',''))).hdr).toBe(true);
  expect((await changedTable(s=>s.replace('firstRow="1"','firstRow="0"'))).hdr).toBe(false);
});
it('does not turn explicit noFill borders into visible gridlines',async()=>{
  const t=await changedTable(s=>s.replace(/<a:(ln[LTRB]) [^>]+>.*?<\/a:\1>/g,'<a:$1><a:noFill/></a:$1>'));
  expect(t.lineW).toBe(0);
  const deck=newDeck();deck.slides=[{els:[t]}];
  const xml=await (await JSZip.loadAsync(await exportPptx(deck))).file('ppt/slides/slide1.xml')!.async('string');
  expect(xml).toContain('<a:lnL><a:noFill/></a:lnL>');
});
it('uses a visible table edge when the first edge is transparent',async()=>{
  const t=await changedTable(s=>s.replace(/<a:lnL [^>]+>.*?<\/a:lnL>/g,'<a:lnL w="0"><a:noFill/></a:lnL>'));
  expect(t.lineW).toBe(3);
});
it('keeps an excessive table as an untouched object instead of building a dense matrix',async()=>{
  const kept=await changedTable(s=>s.replace('<a:tblGrid>','<a:tblGrid>'+'<a:gridCol/>'.repeat(1100)).replace('</a:tbl>','<a:tr/>'.repeat(1000)+'</a:tbl>'));expect(kept.raw).toBeTruthy();expect(kept.cells).toBeUndefined();
});
