import { it, expect } from 'vitest';
import JSZip from 'jszip';
import { importOdt } from '../src/io/odt-import';
import { importPptx, exportPptx } from '../src/slides/pptx';
import { newDeck } from '../src/slides/model';

it('P03-064: ODT table repetition and span attributes must be positive integers', async () => {
  const wrap = (rows:string) => '<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0"><office:body><office:text><table:table>'+rows+'</table:table></office:text></office:body></office:document-content>';
  const cell = (attr='') => '<table:table-cell '+attr+'><text:p>Text</text:p></table:table-cell>';
  const row = (attr='', body=cell()) => '<table:table-row '+attr+'>'+body+'</table:table-row>';
  const load = async (rows:string) => { const z=new JSZip(); z.file('content.xml',wrap(rows)); return importOdt(await z.generateAsync({type:'uint8array'})); };
  expect((await load(row('table:number-rows-repeated="2"'))).html.match(/<tr>/g)).toHaveLength(2);
  for (const bad of ['0','-1','1.5','NaN','1e2','']) {
    await expect(load(row('table:number-rows-repeated="'+bad+'"'))).rejects.toThrow(/rozmiar tabeli/);
    await expect(load(row('',cell('table:number-columns-spanned="'+bad+'"')))).rejects.toThrow(/rozmiar tabeli/);
  }
});

async function edited(source: Uint8Array, path: string, change:(xml:string)=>string) {
  const z = await JSZip.loadAsync(source);
  const old = await z.file(path)!.async('string');
  const next = change(old);
  expect(next).not.toBe(old);
  z.file(path,next);
  return z.generateAsync({type:'uint8array'});
}
it('P03-065: PPTX relationship IDs cannot be duplicated even by an external relationship', async () => {
  const source = await exportPptx(newDeck());
  const path = 'ppt/_rels/presentation.xml.rels';
  expect((await importPptx(source)).slides).toHaveLength(1);
  const R='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  for (const rel of [
    '<Relationship Id="rId2" Type="'+R+'/slide" Target="slides/slide1.xml"/>',
    '<Relationship Id="rId2" Type="'+R+'/hyperlink" TargetMode="External" Target="https://example.invalid/"/>'
  ]) {
    await expect(importPptx(await edited(source,path,s=>s.replace('</Relationships>',rel+'</Relationships>')))).rejects.toThrow(/identyfikator relacji/);
  }
});
it('P03-066: PPTX rejects ambiguous slide identities before creating duplicate editable slides', async () => {
  const source=await exportPptx(newDeck());
  const path='ppt/presentation.xml';
  for(const duplicate of [
    '<p:sldId id="256" r:id="rId2"/>',
    '<p:sldId id="257" r:id="rId2"/>',
    '<p:sldId id="256" r:id="different"/>'
  ]) {
    await expect(importPptx(await edited(source,path,s=>s.replace('</p:sldIdLst>',duplicate+'</p:sldIdLst>')))).rejects.toThrow(/identyfikator slajdu/);
  }
  expect((await importPptx(source)).slides).toHaveLength(1);
});
