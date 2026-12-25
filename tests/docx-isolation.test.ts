import {it,expect} from 'vitest';
import JSZip from 'jszip';
import {exportDocx} from '../src/io/docx-export';
import {importDocx} from '../src/io/docx-import';

const doc = (name:string, literal='') => ({type:'doc',content:[{type:'paragraph',content:[
  {type:'text',text:literal || 'Pole '}, {type:'mergeField',attrs:{name}}
]}]});
async function xml(data:Uint8Array) {
  return (await JSZip.loadAsync(data)).file('word/document.xml')!.async('string');
}
it('isolates fields during concurrent DOCX exports', async()=>{
  const results = await Promise.all(['Kwota','Termin','Numer'].map(async name=>xml(await exportDocx(doc(name)))));
  results.forEach((value,i)=>expect(value).toContain('MERGEFIELD '+['Kwota','Termin','Numer'][i]));
});
it('does not interpret private-use characters as DOCX fields',async()=>{
  const text = '\uE0010\uE001';
  const value = await xml(await exportDocx(doc('Pole',text)));
  expect(value).toContain(text);
  expect(value.match(/MERGEFIELD/g)).toHaveLength(1);
});
it('exports comments with missing or malformed timestamps',async()=>{
  const bytes = await exportDocx({type:'doc',content:[{type:'paragraph',content:[
    {type:'text',text:'tekst',marks:[{type:'comment',attrs:{id:'c',author:'A',date:'invalid',text:'Uwaga'}}]}
  ]}]});
  expect((await importDocx(bytes)).html).toContain('Uwaga');
});
it('reads special hyphens and positional tabs in notes',async()=>{
  const zip = await JSZip.loadAsync(await exportDocx({type:'doc',content:[{type:'paragraph',content:[
    {type:'footnote',attrs:{text:'ABC'}}
  ]}]}));
  const part = 'word/footnotes.xml';
  zip.file(part,(await zip.file(part)!.async('string')).replace('ABC','A</w:t><w:noBreakHyphen/><w:t>B</w:t><w:softHyphen/><w:t>C</w:t><w:ptab/><w:t>D'));
  expect((await importDocx(await zip.generateAsync({type:'uint8array'}))).html).toContain('A‑B\u00adC\tD');
});
