import {it,expect} from 'vitest';
import {mergeSheets} from '../src/sheets/merge';
import {newSheet,type Cell} from '../src/sheets/model';
it('P19-085 ignores recovered null sparse slots without losing valid cells or notes',()=>{
 const s=newSheet('A');s.cells={'0,0':{v:'H'},'1,0':{v:'value'},'1,1':null as unknown as Cell,'2,0':{note:'note'},'3,0':null as unknown as Cell};
 const result=mergeSheets([{name:'source',sheet:s}]);
 expect(result.cells['1,1'].v).toBe('value');expect(result.cells['2,1'].note).toBe('note');
 expect(result.cells['3,1']).toBeUndefined();expect(s.cells['1,1']).toBeNull();
});
it('P19-086 bad source dimensions do not poison a merged column or row',()=>{
 const a=newSheet('A'),b=newSheet('B');for(const s of [a,b])s.cells={'0,0':{v:'H'},'1,0':{v:'value'}};
 a.colW[0]=Infinity;a.rowH={1:-30};b.colW[0]=180;b.rowH={1:44};
 const result=mergeSheets([{name:'a',sheet:a},{name:'b',sheet:b}]);
 expect(result.colW[1]).toBe(180);expect(result.rowH?.[1]).toBeUndefined();expect(result.rowH?.[2]).toBe(44);
 expect(result.cells['1,1'].v).toBe('value');expect(a.colW[0]).toBe(Infinity);
});
