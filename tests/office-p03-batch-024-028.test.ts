import { it, expect } from 'vitest';
import JSZip from 'jszip';
import { newDeck, type El } from '../src/slides/model';
import { exportPptx, importPptx } from '../src/slides/pptx';
import { exportOdp, importOdp } from '../src/slides/odp';
import { importDocx } from '../src/io/docx-import';
import { importOdt } from '../src/io/odt-import';

const formats = [{save:exportPptx,load:importPptx}, {save:exportOdp,load:importOdp}];
const elem = (type: El['type'], id: string): El => ({
  type, id, x:30, y:40, w:100, h:50
});
it('P03-024: editable shape, textbox and connector descriptions survive PPTX and ODP round trip', async () => {
  const d = newDeck();
  d.slides[0].els = [
    {...elem('text','t'), paras:[{runs:[{t:'Treść'}]}], alt:'Opis & <tekst>'},
    {...elem('rect','r'), fill:'#123456', alt:'Opis figury'},
    {...elem('arrow','a'), line:'#112233', alt:'Kierunek'}
  ];
  for (const f of formats) {
    const back = await f.load(await f.save(d));
    expect(back.slides[0].els.map(e => [e.type,e.alt])).toEqual(d.slides[0].els.map(e=>[e.type,e.alt]));
    expect(back.slides[0].els[0].paras?.[0].runs[0].t).toBe('Treść');
  }
});
it('P03-025: explicitly inserted empty text boxes remain editable after save and reopen', async () => {
  const d = newDeck();
  d.slides[0].els = [{...elem('text','empty'), paras:[{runs:[{t:''}]}]}];
  for (const f of formats) {
    const back = await f.load(await f.save(d));
    expect(back.slides[0].els).toHaveLength(1);
    expect(back.slides[0].els[0]).toMatchObject({type:'text'});
    expect(back.slides[0].els[0].w).toBeCloseTo(100,0);
    expect(back.slides[0].els[0].h).toBeCloseTo(50,0);
  }
});
it('P03-026: ODP rejects explicit zero, negative and malformed page dimensions', async () => {
  const source = await exportOdp(newDeck());
  for (const bad of ['0cm','-5cm','NaNcm','0.001pt']) {
    const z = await JSZip.loadAsync(source);
    const xml = await z.file('styles.xml')!.async('string');
    z.file('styles.xml',xml.replace(/fo:page-width="[^"]+"/,'fo:page-width="'+bad+'"'));
    await expect(importOdp(await z.generateAsync({type:'uint8array'}))).rejects.toThrow(/wymiary slajdu ODP/);
  }
  expect((await importOdp(source)).w).toBe(960);
});
const pack = async (path:string,xml:string) => {
  const z = new JSZip(); z.file(path,xml); return z.generateAsync({type:'uint8array'});
};
it('P03-027: DOCX rejects nested or duplicate body and foreign root; valid body stays readable', async () => {
  const ns='http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const wrap=(tag:string,inside:string)=>'<w:'+tag+' xmlns:w="'+ns+'">'+inside+'</w:'+tag+'>';
  const body='<w:body><w:p><w:r><w:t>Próba</w:t></w:r></w:p></w:body>';
  for (const xml of [wrap('fake',body),wrap('document','<w:customXml>'+body+'</w:customXml>'),wrap('document',body+body)]) {
    await expect(importDocx(await pack('word/document.xml',xml))).rejects.toThrow(/treści dokumentu/);
  }
  expect((await importDocx(await pack('word/document.xml',wrap('document',body)))).html).toContain('Próba');
});
it('P03-028: ODT rejects fake root, nested text and duplicate main text; valid body stays readable', async () => {
  const ns='urn:oasis:names:tc:opendocument:xmlns:office:1.0';
  const ts='urn:oasis:names:tc:opendocument:xmlns:text:1.0';
  const wrap=(tag:string,inside:string)=>'<office:'+tag+' xmlns:office="'+ns+'" xmlns:text="'+ts+'">'+inside+'</office:'+tag+'>';
  const t='<office:text><text:p>Próba</text:p></office:text>';
  const body=(s:string)=>'<office:body>'+s+'</office:body>';
  for (const xml of [wrap('fake',body(t)),wrap('document-content',body('<office:annotation>'+t+'</office:annotation>')),wrap('document-content',body(t+t))]) {
    await expect(importOdt(await pack('content.xml',xml))).rejects.toThrow(/treści dokumentu/);
  }
  expect((await importOdt(await pack('content.xml',wrap('document-content',body(t))))).html).toContain('Próba');
});
