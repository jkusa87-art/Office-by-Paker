import {expect,it} from 'vitest';
import {importCsv} from '../src/sheets/csv';
import {MAX_COLS,MAX_ROWS} from '../src/sheets/model';
import {sparkSvg,scaleColor} from '../src/sheets/rules';
import {dataUriToBytes,sizeToPt} from '../src/io/util';
import {addSection,newDeck} from '../src/slides/model';

it('070 CSV/TSV refuses worksheets beyond editable bounds instead of creating inaccessible cells',()=>{
  const max=Array(MAX_COLS).fill('x').join('\t');
  expect(Object.keys(importCsv(max,'test',true).cells).length).toBe(MAX_COLS);
  expect(()=>importCsv(max+'\tx','test',true)).toThrow();
  expect(()=>importCsv('x\n'.repeat(MAX_ROWS)+'x')).toThrow();
});
it('071 sparkline paint is a normalized color and cannot introduce markup',()=>{
  expect(sparkSvg([1,2],'line','#abc')).toContain('stroke="#AABBCC"');
  const malformed=sparkSvg([1,2],'column','red" onload="invalid');
  expect(malformed).toContain('fill="#2B6CB0"');
  expect(malformed).not.toContain('onload');
});
it('072 malformed imported color scales use finite display colors',()=>{
  expect(scaleColor([],1,0,2)).toBe('#2b6cb0');
  expect(scaleColor(['#abc','bad'],1,0,2)).toBe('#aabbcc');
  expect(scaleColor(['#000','#fff'],1,0,2)).toBe('#808080');
});
it('073 data URLs preserve escaped binary bytes and reject malformed input without throwing',()=>{
  expect(Array.from(dataUriToBytes('data:application/octet-stream,%FF%00A')!.bytes)).toEqual([255,0,65]);
  expect(Array.from(dataUriToBytes('data:text/plain,ą%20b')!.bytes)).toEqual([196,133,32,98]);
  expect(dataUriToBytes('data:image/png;base64,???')).toBeNull();
  expect(dataUriToBytes('data:text/plain,bad%Q')).toBeNull();
});
it('074 imported font sizes reject invalid and nonfinite numeric tokens',()=>{
  expect(sizeToPt('12.3.4pt')).toBeNull();
  expect(sizeToPt('0pt')).toBeNull();
  expect(sizeToPt('9'.repeat(400)+'pt')).toBeNull();
  expect(sizeToPt('16PX')).toBe(12);
  expect(sizeToPt('.5pt')).toBe(.5);
});
it('075 invalid section positions are rejected without changing the slide deck',()=>{
 const deck=newDeck(),before=JSON.stringify(deck);
 for(const index of [-1,1,NaN,.5])expect(()=>addSection(deck,index,'Test')).toThrow();
 expect(JSON.stringify(deck)).toBe(before);
 expect(addSection(deck,0,'Test').name).toBe('Test');
});
