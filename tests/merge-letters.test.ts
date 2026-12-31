import {it,expect} from 'vitest';
import {mergeDocument,readData,tableToData} from '../src/writer/mailmerge';
import {exportDocx} from '../src/io/docx-export';
import {importDocx} from '../src/io/docx-import';
import {exportOdt} from '../src/io/odt-export';
import {importOdt} from '../src/io/odt-import';
import {newWorkbook} from '../src/sheets/model';
import {exportOds} from '../src/sheets/ods';

const file=(name:string,bytes:Uint8Array)=>({name,size:bytes.byteLength,arrayBuffer:async()=>Uint8Array.from(bytes).buffer}) as File;
const doc={type:'doc',content:[{type:'paragraph',content:[{type:'mergeField',attrs:{name:'Adres'}}]}]};
it('keeps duplicate headers distinct and ignores data outside named fields',()=>{
  const data=tableToData([[''],['  '],['Adres','Adres','','Adres (2)'],['A','B','x','C'],['','','x','']]);
  expect(data.rows).toEqual([{Adres:'A','Adres (3)':'B','Adres (2)':'C'}]);
});
it('reads Polish legacy and Unicode lists with explicit TSV columns',async()=>{
  const old=await readData(file('lista.csv',Uint8Array.from([65,10,0xa3,0xf3,100,0x9f])));
  expect(old.rows[0].A).toBe('Łódź');
  const bytes=new Uint8Array(new Uint16Array(Array.from('\ufeffMiasto, kraj\r\nŁódź, Polska',x=>x.charCodeAt(0))).buffer);
  const data=await readData(file('lista.tsv',bytes));
  expect(data.rows[0]['Miasto, kraj']).toBe('Łódź, Polska');
});
it('uses actual workbook columns even when commas outnumber separators',async()=>{
  const wb=newWorkbook();
  wb.sheets[0].cells={'0,0':{v:'A,B,C'},'0,1':{v:'D'},'1,0':{v:'E'},'1,1':{v:'F'}};
  const data=await readData(file('lista.ods',await exportOds(wb)));
  expect(data.rows[0]).toEqual({'A,B,C':'E',D:'F'});
});
it('rejects missing and inherited fields and avoids a second page boundary',()=>{
  expect(()=>mergeDocument(doc,[{}])).toThrow('Adres');
  expect(()=>mergeDocument(doc,[Object.create({Adres:'X'})])).toThrow('Adres');
  const out=mergeDocument({...doc,content:[...doc.content,{type:'pageBreak'}]},[{Adres:'A'},{Adres:'B'}]);
  expect(out.content?.map(c=>c.type)).toEqual(['paragraph','pageBreak','paragraph','pageBreak']);
});
it('retains address lines and page separation in DOCX and ODT',async()=>{
  const out=mergeDocument(doc,[{Adres:'Ala\r\nRynek 2'},{Adres:'Ola\nPolna 4'}]);
  const word=await exportDocx(out as never,'Lista');
  for(const {html} of [await importDocx(word),await importOdt(await exportOdt(out as never,'Lista'))]){
    const root=document.createElement('div'); root.innerHTML=html;
    expect(root.querySelectorAll('br')).toHaveLength(2);
    expect(root.querySelectorAll('[data-page-break]')).toHaveLength(1);
    expect(root.textContent).toContain('OlaPolna 4');
  }
});
