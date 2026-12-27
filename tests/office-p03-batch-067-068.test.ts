import { it, expect } from 'vitest';
import JSZip from 'jszip';
import { importOdp } from '../src/slides/odp';

const ns = (name:string, suffix=name) => 'xmlns:'+name+'="urn:oasis:names:tc:opendocument:xmlns:'+suffix+':1.0"';
const wrap = (table:string, before='') => '<office:document-content '+[ns('office'),ns('draw','drawing'),ns('text'),ns('table'),ns('svg','svg-compatible'),'xmlns:x="urn:example:foreign"'].join(' ')+'><office:body><office:presentation><draw:page><draw:frame svg:x="1cm" svg:y="1cm" svg:width="10cm" svg:height="5cm">'+before+'<table:table>'+table+'</table:table></draw:frame></draw:page></office:presentation></office:body></office:document-content>';
const load = async (rows:string,before='') => { const z=new JSZip(); z.file('content.xml',wrap(rows,before)); return importOdp(await z.generateAsync({type:'uint8array'})); };
const cell=(attr='')=>'<table:table-cell '+attr+'><text:p>Text</text:p></table:table-cell>';
const row=(attr='',body=cell())=>'<table:table-row '+attr+'>'+body+'</table:table-row>';
it('P03-067: ODP editable table repetition rejects malformed counts instead of silently truncating',async()=>{
  const deck=await load(row('table:number-rows-repeated="2"',cell('table:number-columns-repeated="2"')));
  expect(deck.slides[0].els[0].cells).toEqual([['Text','Text'],['Text','Text']]);
  for(const bad of ['0','-1','1.5','2x','1e2','']){
    await expect(load(row('table:number-rows-repeated="'+bad+'"'))).rejects.toThrow(/powtórzeń tabeli/);
    await expect(load(row('',cell('table:number-columns-repeated="'+bad+'"')))).rejects.toThrow(/powtórzeń tabeli/);
  }
});
it('P03-068: ODP foreign lookalike text boxes and cells cannot hide or shift real editable tables',async()=>{
  const deck=await load(row('','<x:table-cell><text:p>Ghost</text:p></x:table-cell>'+cell()),'<x:text-box><text:p>Other</text:p></x:text-box>');
  expect(deck.slides[0].els).toHaveLength(1);
  expect(deck.slides[0].els[0].type).toBe('table');
  expect(deck.slides[0].els[0].cells).toEqual([['Text']]);
});
