import { it, expect } from 'vitest';
import { measureBlocks, paginate } from '../src/writer/pagination';

it('keeps headings with their paragraph and recalculates after edits', () => {
  const blocks = [{top:0,bottom:72},{top:76,bottom:90,keepNext:true},{top:92,bottom:119}];
  expect(paginate(blocks,100)).toEqual({cuts:[100],gaps:[{index:1,size:24}]});
  expect(paginate(blocks,120).cuts).toEqual([]);
});
it('moves a paragraph marked keep together to the following page', () => {
  expect(paginate([{top:62,bottom:125,keepLines:true}],100).gaps).toEqual([{index:0,size:38}]);
});
it('respects manual breaks, including consecutive ones', () => {
  expect(paginate([{top:20,bottom:30,manual:true},{top:35,bottom:45,manual:true},{top:50,bottom:70}],100).cuts).toEqual([100,200]);
});
it('keeps two lines at the bottom and top and avoids breaking table rows', () => {
  expect(paginate([{top:20,bottom:120,starts:()=>[20,40,60,80,100]}],100).cuts).toEqual([80]);
  expect(paginate([{top:10,bottom:130,rows:true,starts:()=>[10,50,90]}],100).cuts).toEqual([90]);
});
it('paginates a block larger than the printable area without looping', () => {
  expect(paginate([{top:0,bottom:305,keepLines:true}],100).cuts).toEqual([100,200,300]);
});
it('keeps the first two lines of a long paragraph with its heading', () => {
  const blocks = [{top:70,bottom:85,keepNext:true},{top:86,bottom:206,starts:()=>[86,106,126,146,166,186]}];
  expect(paginate(blocks,100).gaps).toEqual([{index:0,size:30}]);
});

import { columnBreakHeight } from '../src/writer/pagination';

it('aligns manual column breaks and keeps deliberate blank pages', () => {
  expect(columnBreakHeight(75,100,0)).toBe(25);
  expect(columnBreakHeight(200,100,100)).toBe(0);
  expect(columnBreakHeight(200,100,200)).toBe(100);
  expect(columnBreakHeight(349,100,100)).toBe(51);
});

it('keeps contract table headings with the first record and measures only outer rows', () => {
  const doc = document.createElement('div');
  doc.innerHTML = '<div class="tableWrapper"><table><thead><tr><th>Strony</th></tr></thead>'
    + '<tbody><tr><td><table><tr><td>Jan</td></tr></table></td></tr><tr><td>Anna</td></tr></tbody>'
    + '<tfoot><tr><td>Podpis</td></tr></tfoot></table></div>';
  const box = (top:number, bottom:number) => () => ({ top, bottom } as DOMRect);
  doc.firstElementChild!.getBoundingClientRect = box(75,155);
  Array.from(doc.querySelector('table')!.rows).forEach((row,i) => {
    row.getBoundingClientRect = box(75+i*20,95+i*20);
  });
  const blocks = measureBlocks(doc, doc);
  expect(blocks[0].starts!(100)).toEqual([75,115,135]);
  expect(blocks[0].starts!(30)).toEqual([75,95,115,135]);
  expect(paginate(blocks,100)).toEqual({cuts:[100],gaps:[{index:0,size:25}]});
});
