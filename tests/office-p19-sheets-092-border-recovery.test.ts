import {it,expect} from 'vitest';
import {cellBorder,mountBorders} from '../src/sheets/borders';
import {newWorkbook} from '../src/sheets/model';
it('P19-092 tolerates malformed recovered border attributes in the editor and keeps valid neighboring borders',()=>{
 const sh=newWorkbook().sheets[0],box={r1:0,c1:0,r2:0,c2:1};
 sh.cells['0,0']={s:{bd:12 as unknown as string}};sh.cells['0,1']={s:{bd:'t'}};
 expect(cellBorder({b:true},box,0,0,12 as unknown as string)).toBe('b');
 expect(cellBorder({b:true},box,0,1,'t')).toBe('tb');
 const bg=document.createElement('div');bg.innerHTML='<div id="fc-bd"></div><select id="fc-bc"></select><select id="fc-bw"></select><span id="fc-caption"></span>';
 expect(()=>mountBorders(bg,{},box,sh)).not.toThrow();
 expect(bg.querySelector('[data-edge="t"]')?.getAttribute('aria-pressed')).toBe('mixed');
});