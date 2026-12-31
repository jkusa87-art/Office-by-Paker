import {it,expect,vi} from 'vitest';
import {mergeDocument,readData} from '../src/writer/mailmerge';

const file=(name:string,bytes:number[])=>({name,size:bytes.length,arrayBuffer:async()=>Uint8Array.from(bytes).buffer}) as File;
const doc={type:'doc',content:[{type:'paragraph',content:[{type:'mergeField',attrs:{name:'A'}}]}]};

it('P02-001 rejects corrupt BOM-declared Unicode rather than reinterpreting bytes',async()=>{
  await expect(readData(file('bad.csv',[239,187,191,0xff]))).rejects.toThrow(/Unicode/);
  await expect(readData(file('bad.tsv',[255,254,65]))).rejects.toThrow(/Unicode/);
  await expect(readData(file('bad.tsv',[254,255,0]))).rejects.toThrow(/Unicode/);
  const old=await readData(file('good.csv',[65,10,0xa3,0xf3,100,0x9f]));
  expect(old.rows[0].A).toBe('Łódź');
});

it('P02-002 rejects unknown data formats before attempting ZIP import',async()=>{
  const read=vi.fn(async()=>new ArrayBuffer(0));
  await expect(readData({name:'source.pdf',arrayBuffer:read} as unknown as File)).rejects.toThrow(/format/);
  expect(read).not.toHaveBeenCalled();
});

it('P02-003 refuses an empty merge instead of returning an invalid document',()=>{
  expect(()=>mergeDocument(doc,[])).toThrow(/Brak rekordów/);
  expect(mergeDocument(doc,[{A:''}]).content).toHaveLength(1);
});

it('P02-004 rejects oversized mail merge before allocating an unbounded line array',()=>{
  const row={A:'\n'.repeat(200001)};
  expect(()=>mergeDocument(doc,[row])).toThrow(/za duży/);
  expect(doc.content[0].content[0].attrs.name).toBe('A');
  expect(mergeDocument(doc,[{A:'a\r\nb'},{A:'c'}]).content?.map(n=>n.type)).toEqual(['paragraph','pageBreak','paragraph']);
});
