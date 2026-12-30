import {it,expect} from 'vitest';
import JSZip from 'jszip';
import {defaultPage, normalizePage,formatPageNumber,customPaper,pageVariant,safePageStart,type PageSetup} from '../src/io/page';
import {pageMarker} from '../src/writer/pagination';
import {exportDocx} from '../src/io/docx-export';
import {importDocx} from '../src/io/docx-import';
import {exportOdt} from '../src/io/odt-export';
import {importOdt} from '../src/io/odt-import';

const doc={type:'doc',content:[{type:'paragraph',content:[{type:'text',text:'Body'}]}]};
async function rt(overrides:Partial<PageSetup>) {
  const page=normalizePage({...defaultPage(),...overrides});
  const a=await exportDocx(doc,'Test',page),b=await exportOdt(doc,'Test',page);
  const wz=await JSZip.loadAsync(a),oz=await JSZip.loadAsync(b);
  return {w:(await importDocx(a)).page!,o:(await importOdt(b)).page!,
    wx:await wz.file('word/document.xml')!.async('string'),
    ox:await oz.file('styles.xml')!.async('string'),
    oc:await oz.file('content.xml')!.async('string'),wz};
}
it('P17-001 preserves initial physical numbering without changing first paragraph content',async()=>{
  const q=await rt({num:'footer-center',numStart:7});
  expect(q.w.numStart).toBe(7);expect(q.o.numStart).toBe(7);
  expect(q.wx).toMatch(/w:start="7"/);expect(q.oc).toMatch(/style:page-number="7"/);
  expect(q.oc).toContain('Body');expect(q.wx).toContain('Body');
  expect(safePageStart(-1)).toBe(1);expect(safePageStart('7.5')).toBe(1);
});
it('P17-002 round-trips roman and alphabetical page numbering natively',async()=>{
  for(const format of ['upperRoman','lowerRoman','upperLetter','lowerLetter'] as const){
    const q=await rt({num:'header-center',numFormat:format});
    expect(q.w.numFormat).toBe(format);expect(q.o.numFormat).toBe(format);
  }
  expect(formatPageNumber(19,'lowerRoman')).toBe('xix');
  expect(formatPageNumber(27,'upperLetter')).toBe('AA');
});
it('P17-003 preserves additional independent header and footer alignments',async()=>{
  for(const num of ['header-left','header-center','footer-left'] as const){
    const q=await rt({num});
    expect(q.w.num).toBe(num);expect(q.o.num).toBe(num);
  }
});
it('P17-004 keeps a different live page number placement on the first page',async()=>{
  const q=await rt({num:'footer-right',diffFirst:true,numFirst:'header-left'});
  expect(q.w.diffFirst).toBe(true);expect(q.o.diffFirst).toBe(true);
  expect(q.w.num).toBe('footer-right');expect(q.o.num).toBe('footer-right');
  expect(q.w.numFirst).toBe('header-left');expect(q.o.numFirst).toBe('header-left');
  expect(pageVariant({...defaultPage(),diffFirst:true,num:'footer-center'},'first')).toBe('none');
});
it('P17-005 can suppress or reposition page numbers independently on even pages',async()=>{
  for(const numEven of ['none','footer-left'] as const){
    const q=await rt({num:'footer-right',diffEven:true,numEven});
    expect(q.w.diffEven).toBe(true);expect(q.o.diffEven).toBe(true);
    expect(q.w.num).toBe('footer-right');expect(q.o.num).toBe('footer-right');
    expect(q.w.numEven).toBe(numEven);expect(q.o.numEven).toBe(numEven);
  }
});
it('P17-006 keeps explicit header and footer line breaks through native formats',async()=>{
  const q=await rt({header:'one\ntwo',footer:'Three\nfour'});
  expect(q.w.header).toBe('one\ntwo');expect(q.o.header).toBe('one\ntwo');
  expect(q.w.footer).toBe('Three\nfour');expect(q.o.footer).toBe('Three\nfour');
  expect(q.ox).toContain('<text:line-break/>');
  expect(await q.wz.file('word/header1.xml')!.async('string')).toContain('<w:br/>');
});
it('P17-007 retains custom edge distance without changing body margins',async()=>{
  const q=await rt({header:'Header',footer:'Footer',headerDist:.8,footerDist:1.9,mt:3,mb:4});
  expect(q.w.headerDist).toBeCloseTo(.8,2);expect(q.w.footerDist).toBeCloseTo(1.9,2);
  expect(q.o.headerDist).toBeCloseTo(.8,5);expect(q.o.footerDist).toBeCloseTo(1.9,5);
  expect(q.o.mt).toBeCloseTo(3,5);expect(q.o.mb).toBeCloseTo(4,5);
  expect(normalizePage({...defaultPage(),headerDist:100}).headerDist).toBe(defaultPage().mt);
});
it('P17-008 validates new custom media sizes and preserves their dimensions natively',async()=>{
  expect(customPaper('13,5','19.75')).toEqual({w:13.5,h:19.75});
  expect(customPaper('NaN',5)).toBeNull();expect(customPaper(201,15)).toBeNull();
  const q=await rt({w:13.5,h:19.75});
  expect(q.w.w).toBeCloseTo(13.5,2);expect(q.w.h).toBeCloseTo(19.75,2);
  expect(q.o.w).toBe(13.5);expect(q.o.h).toBe(19.75);
});
it('P17-009 jumps to the actual measured physical page, not its logical page number',()=>{
  const sheet=document.createElement('div'),marks=document.createElement('div');
  marks.innerHTML='<div data-page="2"></div><div data-page="3"></div>';
  expect(pageMarker(sheet,marks,1,3)).toBe(sheet);
  expect(pageMarker(sheet,marks,2,3)).toBe(marks.firstElementChild);
  expect(pageMarker(sheet,marks,3,3)).toBe(marks.lastElementChild);
  expect(pageMarker(sheet,marks,0,3)).toBeNull();expect(pageMarker(sheet,marks,4,3)).toBeNull();
  expect(pageMarker(sheet,marks,2.5,3)).toBeNull();
  expect(pageMarker(sheet,marks,3,2)).toBeNull();
});
it('P17-010 retains a live current page and total page count rather than cached text',async()=>{
  const q=await rt({num:'footer-center',numTotal:true});
  expect(q.w.numTotal).toBe(true);expect(q.o.numTotal).toBe(true);
  expect(q.w.footer).toBe('');expect(q.o.footer).toBe('');
  const word=await q.wz.file('word/footer1.xml')!.async('string');
  expect(word).toContain('PAGE');expect(word).toContain('NUMPAGES');
  expect(q.ox).toContain('<text:page-count>1</text:page-count>');
});
