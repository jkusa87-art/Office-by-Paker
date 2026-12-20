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
