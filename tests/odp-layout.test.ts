import {it,expect} from 'vitest';
import JSZip from 'jszip';
import {newDeck,blankSlide,makeTable} from '../src/slides/model';
import {exportOdp,importOdp} from '../src/slides/odp';

function sample(){
  const deck=newDeck();
  const slide=blankSlide();
  deck.slides=[slide];
  slide.notes='Pierwsza uwaga';
  for(const width of [1,3]){
    const table=makeTable(2,2,20,width*100,400);
    table.line='#aa1234'; table.lineW=width;
    table.rowH=[.25,.75]; table.colW=[.3,.7];
    slide.els.push(table);
  }
  return deck;
}
async function edit(transform:(s:string)=>string){
  const zip=await JSZip.loadAsync(await exportOdp(sample()));
  zip.file('content.xml',transform(await zip.file('content.xml')!.async('string')));
  return (await importOdp(await zip.generateAsync({type:'uint8array'}))).slides[0];
}
it('keeps individual table borders, groups and linked objects',async()=>{
  const slide=await edit(s=>s.replace('<draw:frame ','<draw:g><draw:a><draw:frame ').replace('</draw:frame>','</draw:frame></draw:a>').replace('<presentation:notes>','</draw:g><presentation:notes>').replace(/svg:x="[^"]+" svg:y="[^"]+" /,''));
  expect(slide.els.map(e=>e.lineW)).toEqual([1,3]);
  expect(slide.els[0].line).toBe('#aa1234');
  expect(slide.els[0].grp).toBeTruthy();
  expect(slide.els[1].grp).toBe(slide.els[0].grp);
  expect(slide.els[0].x).toBe(0);
});
it('reads all notes without footer fields and falls back to local preview and description',async()=>{
  const zip=await JSZip.loadAsync(await exportOdp(sample()));
  zip.file('Pictures/a b.png',new Uint8Array([1,2,3]));
  const box=(kind:string,t:string)=>`<draw:frame presentation:class="${kind}"><draw:text-box><text:p>${t}</text:p></draw:text-box></draw:frame>`;
  zip.file('content.xml',(await zip.file('content.xml')!.async('string'))
    .replace('</presentation:notes>',box('footer','Stopka')+box('notes','Druga uwaga')+'</presentation:notes>')
    .replace('<presentation:notes>','<draw:frame svg:width="1cm" svg:height="2cm"><draw:image xlink:href="missing.png"/><draw:image xlink:href="./Pictures/a%20b.png"/><svg:desc>Opis</svg:desc></draw:frame><presentation:notes>'));
  const slide=(await importOdp(await zip.generateAsync({type:'uint8array'}))).slides[0];
  expect(slide.notes).toBe('Pierwsza uwaga\nDruga uwaga');
  expect(slide.els.find(e=>e.type==='image')?.alt).toBe('Opis');
});
it('allocates remaining space to unspecified dimensions and honors minimum heights',async()=>{
  const slide=await edit(s=>s.replace(/style:column-width="[^"]+"/,'').replace(/style:row-height="[^"]+"/,'').replace('style:row-height=', 'style:min-row-height='));
  expect(slide.els[0].colW![0]).toBeCloseTo(.3);
  expect(slide.els[0].rowH![0]).toBeCloseTo(.25);
});
it('round trips adjacent grouped shapes with separate entrance animations',async()=>{
  const deck=sample();
  const [a,b]=deck.slides[0].els;
  a.grp=b.grp='g'; a.anim='fade'; b.anim='appear';
  const els=(await importOdp(await exportOdp(deck))).slides[0].els;
  expect(els[0].grp).toBeTruthy();
  expect(els[0].grp).toBe(els[1].grp);
  expect(els.map(e=>e.anim)).toEqual(['fade','appear']);
});
it('preserves empty declared columns and their sizes', async()=>{
  const slide=await edit(s=>s.replace(/(<table:table-column [^>]+\/>)/,'$1$1'));
  const t=slide.els[0];
  expect(t.cells![0]).toEqual(['Kolumna 1','Kolumna 2','']);
  expect(t.colW![0]).toBeCloseTo(3/13);
});
it('keeps widths when trailing column declarations are omitted',async()=>{
  const slide=await edit(s=>s.replace(/(<table:table-column [^>]+\/>)<table:table-column [^>]+\/>/,'$1'));
  expect(slide.els[0].colW![0]).toBeCloseTo(.3);
});
it('preserves ordinary table rows and rejects unsupported nested tables rather than flattening or losing data',async()=>{
  // The flat slide-table model cannot retain nested tables. Verify the supported
  // parent layout and the fail-closed behavior for the original unnamed fixture.
  const slide=await edit(s=>s);
  expect(slide.els[0].cells).toHaveLength(2);
  expect(slide.els[0].cells![0]).toEqual(['Kolumna 1','Kolumna 2']);
  await expect(edit(s=>s.replace('</table:table-cell>','<table:table><table:table-row><table:table-cell><text:p>nested</text:p></table:table-cell></table:table-row></table:table></table:table-cell>')))
    .rejects.toThrow(/zagnieżdżona tabela ODP/);
});
it('distinguishes animation targets even when stripped IDs would collide',async()=>{
  const deck=sample(), [a,b]=deck.slides[0].els;
  a.id='ab-c'; b.id='abc'; a.anim='appear'; b.anim='wipe';
  const back=await importOdp(await exportOdp(deck));
  expect(back.slides[0].els.map(el=>el.anim)).toEqual(['appear','wipe']);
});
it('sets portrait orientation and fits the notes thumbnail proportionally',async()=>{
  const deck=sample(); deck.w=540; deck.h=960;
  const zip=await JSZip.loadAsync(await exportOdp(deck));
  expect(await zip.file('styles.xml')!.async('string')).toContain('style:print-orientation="portrait"');
  const xml=await zip.file('content.xml')!.async('string');
  const m=/<draw:page-thumbnail [^>]*svg:width="([\d.]+)cm" svg:height="([\d.]+)cm"/.exec(xml)!;
  expect(Number(m[1])/Number(m[2])).toBeCloseTo(540/960,3);
});
it.each(['row','column'])('uses %s default cell style when the first cell has no style',async axis=>{
  const slide=await edit(s=>s.replace(/<table:table-cell table:style-name="([^"]+)"/, '<table:table-cell')
    .replace('<table:table-'+axis+' ', '<table:table-'+axis+' table:default-cell-style-name="'+s.match(/<table:table-cell table:style-name="([^"]+)"/)![1]+'" '));
  expect(slide.els[0].line).toBe('#aa1234');
});
it('reads Impress paragraph borders and inline table font size',async()=>{
  const slide=await edit(s=>s.replace(/<style:table-cell-properties [^>]+\/>/,'<style:paragraph-properties fo:border-left="none" fo:border-top="2pt solid #abc123"/>')
    .replace('</office:automatic-styles>','<style:style style:name="Tx" style:family="text"><style:text-properties fo:font-size="23pt"/></style:style></office:automatic-styles>')
    .replace('Kolumna 1','<text:span text:style-name="Tx">Kolumna 1</text:span>'));
  expect(slide.els[0]).toMatchObject({line:'#abc123',lineW:2,fs:23});
});
it('keeps explicitly borderless ODP tables',async()=>{
  expect((await edit(s=>s.replace(/fo:border="[^"]+"/g,'fo:border="none"'))).els[0].lineW).toBe(0);
});
it('prefers editable table over PNG preview',async()=>{
  const zip=await JSZip.loadAsync(await exportOdp(sample()));
  zip.file('Pictures/preview.png',new Uint8Array([1,2]));
  zip.file('content.xml',(await zip.file('content.xml')!.async('string')).replace('</table:table>','</table:table><draw:image xlink:href="Pictures/preview.png"/>'));
  expect((await importOdp(await zip.generateAsync({type:'uint8array'}))).slides[0].els[0].type).toBe('table');
});
