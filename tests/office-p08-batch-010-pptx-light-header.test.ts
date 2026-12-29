import {it,expect} from 'vitest';
import {newDeck,blankSlide,makeTable,tableHeaderText} from '../src/slides/model';
import {exportPptx,importPptx} from '../src/slides/pptx';
import JSZip from 'jszip';
it('P08-010 infers light contrasting headers from PPTX with no firstRow flag',async()=>{
 const deck=newDeck();deck.slides=[blankSlide()];
 const table=makeTable(2,2);table.fill='#FEE67A';table.cells=[['Name','Value'],['A','8']];
 expect(tableHeaderText(table.fill)).toBe('#000000');
 deck.slides[0].els.push(table);
 const zip=await JSZip.loadAsync(await exportPptx(deck)),p='ppt/slides/slide1.xml';
 const xml=await zip.file(p)!.async('string');expect(xml).toContain('firstRow="1"');
 zip.file(p,xml.replace(' firstRow="1"',''));
 const back=await importPptx(await zip.generateAsync({type:'uint8array'}));
 const t=back.slides[0].els.find(e=>e.type==='table')!;
 expect(t.hdr).toBe(true);expect(t.fill?.toUpperCase()).toBe('#FEE67A');expect(t.cells).toEqual(table.cells);
});
it('an explicitly disabled header flag is not overridden by styling',async()=>{
 const deck=newDeck();deck.slides=[blankSlide()];const table=makeTable(2,2);table.fill='#FEE67A';deck.slides[0].els.push(table);
 const zip=await JSZip.loadAsync(await exportPptx(deck)),p='ppt/slides/slide1.xml';
 zip.file(p,(await zip.file(p)!.async('string')).replace('firstRow="1"','firstRow="0"'));
 expect((await importPptx(await zip.generateAsync({type:'uint8array'}))).slides[0].els[0].hdr).toBe(false);
});
