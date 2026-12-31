import { it, expect } from 'vitest';
import { newWorkbook } from '../src/sheets/model';
import { planDragFill } from '../src/sheets/fill';
import { convertCase, changeCase } from '../src/writer/everyday';
import { Editor } from '@tiptap/core';
import { createExtensions } from '../src/writer/extensions';
import { applyTheme, THEMES, newDeck } from '../src/slides/model';

it('P06-001 extends consistent text-number seeds in both directions without mutating sources',()=>{
  const wb=newWorkbook(), sh=wb.sheets[0];
  sh.cells={'0,0':{v:'INV007',s:{b:true}},'1,0':{v:'INV009'}};
  const before=JSON.stringify(wb);
  const vertical=planDragFill(wb,0,{r1:0,c1:0,r2:1,c2:0},3,0);
  expect(vertical.ok&&vertical.writes.map(w=>w.cell?.v)).toEqual(['INV011','INV013']);
  expect(vertical.ok&&vertical.writes[0].cell?.s).toEqual({b:true});
  expect(JSON.stringify(wb)).toBe(before);
  sh.cells={'0,0':{v:'A10'},'0,1':{v:'A8'}};
  const horizontal=planDragFill(wb,0,{r1:0,c1:0,r2:0,c2:1},0,3);
  expect(horizontal.ok&&horizontal.writes.map(w=>w.cell?.v)).toEqual(['A6','A4']);
  sh.cells={'0,0':{v:'A1'},'0,1':{v:'B2'}};
  const repeated=planDragFill(wb,0,{r1:0,c1:0,r2:0,c2:1},0,3);
  expect(repeated.ok&&repeated.writes.map(w=>w.cell?.v)).toEqual(['A1','B2']);
  sh.cells={'0,0':{v:'A9007199254740991'}};
  const exactBefore=JSON.stringify(wb);
  const extended=planDragFill(wb,0,{r1:0,c1:0,r2:0,c2:0},0,1);
  expect(extended.ok&&extended.writes.map(w=>w.cell?.v)).toEqual(['A9007199254740992']);
  expect(JSON.stringify(wb)).toBe(exactBefore);
  // P18-075 uses exact bounded integers instead of the binary64 safe-integer
  // ceiling. A suffix beyond 128 digits, or one whose increment would exceed
  // that bound, must still fail atomically without mutating the workbook.
  for(const suffix of ['9'.repeat(128),'1'.repeat(129)]){
    sh.cells={'0,0':{v:'A'+suffix},'0,1':{v:'unchanged'}};
    const boundedBefore=JSON.stringify(wb);
    expect(planDragFill(wb,0,{r1:0,c1:0,r2:0,c2:0},0,2).ok).toBe(false);
    expect(JSON.stringify(wb)).toBe(boundedBefore);
  }
});
it('P06-002 sentence casing recognizes opening quotation marks and retains formatting when casing expands',()=>{
  expect(convertCase('„ALA”. „KOT”','sentence')).toBe('„Ala”. „Kot”');
  expect(convertCase('  (RAPORT). «PODSUMOWANIE»','sentence')).toBe('  (Raport). «Podsumowanie»');
  const ed=new Editor({extensions:createExtensions(), content:'<p>„<strong>ß</strong>ETA”. „KOT”</p>'});
  try {
    ed.commands.selectAll();
    changeCase(ed,'sentence');
    expect(ed.state.doc.textContent).toBe('„SSeta”. „Kot”');
    expect(ed.getHTML()).toContain('<strong>SS</strong>');
  } finally { ed.destroy(); }
});
it('P06-003 applies theme title and body colors independently within one text box',()=>{
  const d=newDeck(), e=d.slides[0].els[0];
  e.paras=[{runs:[{t:'Tytuł',size:44,b:true}]},{runs:[{t:'Opis',size:20,i:true}]}];
  applyTheme(d,THEMES[1]);
  expect(e.paras[0].runs[0]).toMatchObject({t:'Tytuł',size:44,b:true,color:THEMES[1].title});
  expect(e.paras[1].runs[0]).toMatchObject({t:'Opis',size:20,i:true,color:THEMES[1].text});
});
