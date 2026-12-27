import { it, expect } from 'vitest';
import JSZip from 'jszip';
import { newDeck } from '../src/slides/model';
import { exportOdp, importOdp } from '../src/slides/odp';
import { exportPptx, importPptx } from '../src/slides/pptx';

async function edited(source: Uint8Array, changes: Record<string,(xml:string)=>string>) {
  const zip = await JSZip.loadAsync(source);
  for (const [path, change] of Object.entries(changes)) {
    const xml = await zip.file(path)!.async('string');
    const next = change(xml);
    expect(next).not.toBe(xml);
    zip.file(path,next);
  }
  return zip.generateAsync({type:'uint8array'});
}

it('P03-035: ODP refuses a foreign root or ambiguous body/presentation instead of silently importing one', async () => {
  const source = await exportOdp(newDeck());
  for (const change of [
    (s:string)=>s.replace(/office:document-content/g,'office:fake'),
    (s:string)=>s.replace('</office:body>','</office:body><office:body><office:presentation/></office:body>'),
    (s:string)=>s.replace('</office:presentation>','</office:presentation><office:presentation/>')
  ]) {
    await expect(importOdp(await edited(source,{'content.xml':change}))).rejects.toThrow(/brak prezentacji/);
  }
  expect((await importOdp(source)).slides).toHaveLength(1);
});

it('P03-036: ODP dimensions come from the actual first slide, not a nested page elsewhere', async () => {
  const source = await exportOdp(newDeck());
  const changed = await edited(source,{
    'content.xml':s=>s.replace('<office:body>','<office:body>').replace('<office:presentation>','<office:presentation><presentation:notes><draw:page draw:master-page-name="Other"/></presentation:notes>'),
    'styles.xml':s=>s.replace('</office:automatic-styles>','<style:page-layout style:name="PM2"><style:page-layout-properties fo:page-width="10cm" fo:page-height="10cm"/></style:page-layout></office:automatic-styles>').replace('</office:master-styles>','<style:master-page style:name="Other" style:page-layout-name="PM2"/></office:master-styles>')
  });
  const result = await importOdp(changed);
  expect([result.w,result.h,result.slides.length]).toEqual([960,540,1]);
});

it('P03-037: PPTX reads only the real slide list and rejects duplicate lists', async () => {
  const source = await exportPptx(newDeck());
  const nested = await edited(source,{'ppt/presentation.xml':s=>s.replace('</p:sldIdLst>','</p:sldIdLst><p:extLst><p:ext uri="test"><p:sldId id="999" r:id="invalid"/></p:ext></p:extLst>')});
  expect((await importPptx(nested)).slides).toHaveLength(1);
  const duplicate = await edited(source,{'ppt/presentation.xml':s=>s.replace('</p:sldIdLst>','</p:sldIdLst><p:sldIdLst/>')});
  await expect(importPptx(duplicate)).rejects.toThrow(/powielona lista slajdów/);
});

it('P03-038: PPTX refuses a nested or duplicate shape tree rather than silently losing editable shapes', async () => {
  const source = await exportPptx(newDeck());
  for (const change of [
    (s:string)=>s.replace('<p:spTree>','<p:extLst><p:ext uri="test"><p:spTree>').replace('</p:spTree>','</p:spTree></p:ext></p:extLst>'),
    (s:string)=>s.replace('</p:spTree>','</p:spTree><p:spTree/>')
  ]) {
    await expect(importPptx(await edited(source,{'ppt/slides/slide1.xml':change}))).rejects.toThrow(/niepoprawny slajd/);
  }
  expect((await importPptx(source)).slides).toHaveLength(1);
});
