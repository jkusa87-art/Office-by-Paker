// @vitest-environment jsdom
import {it,expect} from 'vitest';
import {Editor} from '@tiptap/core';
import {createExtensions} from '../src/writer/extensions';
import {calcHtml} from '../src/writer/clipboard';
import {writerFindAdapter} from '../src/writer/find';
import {newWorkbook,setCell,getCell} from '../src/sheets/model';
import {mergeSheets} from '../src/sheets/merge';
import {Evaluator} from '../src/sheets/formula';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';

it('P11-063: row and table alignment is editable in Writer; cell and paragraph override',()=>{
  const html=calcHtml('<table align="right"><tbody><tr align="center"><td>A</td><td align="left"><p>B</p></td><td><p style="text-align:justify">C</p></td></tr><tr><td>D</td><td>E</td><td>F</td></tr></tbody></table>');
  const ed=new Editor({extensions:createExtensions(),content:html});
  try{
    const align=new Map<string,unknown>();ed.state.doc.descendants(n=>{if(n.type.name==='paragraph')align.set(n.textContent,n.attrs.textAlign)});
    expect(align.get('A')).toBe('center');expect(align.get('B')).toBe('left');expect(align.get('C')).toBe('justify');expect(align.get('D')).toBe('right');
  }finally{ed.destroy();}
});
it('P11-064: a formula with an error cache becomes literal text when merging files, not a new error cell',async()=>{
  const source=newWorkbook().sheets[0];setCell(source,0,0,{v:'Calculation'});setCell(source,1,0,{f:'1/0',v:'#DZIEL/0!',error:true,note:'keep'});
  const out=mergeSheets([{name:'file',sheet:source}]),wb={sheets:[out]};
  const check=(copy:typeof wb)=>{const c=getCell(copy.sheets[0],1,1)!;expect(c.v).toBe('=1/0');expect(c.f).toBeUndefined();expect(c.error).toBeUndefined();};
  check(wb);expect(getCell(out,1,1)?.note).toBe('keep');
  check(await importXlsx(await exportXlsx(wb)));check(await importOds(await exportOds(wb)));
});
it('P11-065: regex lookaround captures cannot insert the inline-object sentinel in Writer',()=>{
  const ed=new Editor({extensions:createExtensions(),content:'<p>A<img src="data:image/png;base64,AA==" />B</p>'});
  try{
    expect(ed.getHTML()).toContain('<img');const ad=writerFindAdapter(ed);
    expect(ad.search('A(?=(?<after>.))',{matchCase:true,whole:false,regex:true})).toBe(1);
    expect(ad.replaceAll('X$<after>')).toBe(1);
    expect(ed.getText()).not.toContain('\u0001');expect(ed.getText()).toContain('X');expect(ed.getHTML()).toContain('<img');
  }finally{ed.destroy();}
});
it('P11-066: RANDBETWEEN requires two arguments, including when an imported formula has an omitted argument',()=>{
  const wb=newWorkbook(),sh=wb.sheets[0];const forms=['RANDBETWEEN()','RANDBETWEEN(0)','RANDBETWEEN(1,1,9)','RANDBETWEEN(7,7)'];
  forms.forEach((f,c)=>setCell(sh,0,c,{f}));const ev=new Evaluator(wb);
  for(const c of [0,1,2])expect(String(ev.value(0,0,c))).toBe('#ARG!');
  expect(ev.value(0,0,3)).toBe(7);
});
