import {expect,it} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {clipboardCells,encodeClipboardField,parseClipboardTsv} from '../src/sheets/clipboard';
import {printTable} from '../src/sheets/printTable';
import {planDragFill} from '../src/sheets/fill';

it('P12-041: a partial copy of a spilled array preserves displayed values while copying its anchor does not block the new spill',()=>{
  const wb=newWorkbook(),sh=wb.sheets[0];
  setCell(sh,0,0,{f:'SEQUENCE(3,1,2,3)'});
  setCell(sh,1,0,{s:{b:true},note:'spill style'});
  const ev=new Evaluator(wb);
  const child=clipboardCells(sh,ev,0,{r1:1,c1:0,r2:2,c2:0});
  expect(child[0][0]).toMatchObject({v:5,s:{b:true},note:'spill style'});expect(child[1][0]).toMatchObject({v:8});
  const all=clipboardCells(sh,ev,0,{r1:0,c1:0,r2:2,c2:0});
  expect(all[0][0]?.f).toBe('SEQUENCE(3,1,2,3)');
  expect(all[1][0]?.v).toBeUndefined();expect(all[1][0]?.s?.b).toBe(true);
  expect(all[2][0]).toBeUndefined();expect(sh.cells['1,0'].v).toBeUndefined();
  child[0][0]!.s!.b=false;expect(sh.cells['1,0'].s?.b).toBe(true);
});

it('P12-042: malformed or oversized clipboard text is rejected before writes and CRLF inside a quoted field is not normalized',()=>{
  expect(()=>parseClipboardTsv('"unterminated')).toThrow();
  expect(()=>parseClipboardTsv('"a"x')).toThrow();
  expect(()=>parseClipboardTsv(Array(16385).fill('x').join('\t'))).toThrow();
  expect(()=>parseClipboardTsv(Array(501).fill(Array(200).fill('x').join('\t')).join('\n'))).toThrow();
  expect(parseClipboardTsv('"a\r\nb"\t2\r\nc\t3')).toEqual([['a\r\nb','2'],['c','3']]);
});

it('P12-043: clipboard encoding retains an empty last record and a single empty-cell selection',()=>{
  expect(parseClipboardTsv(['a','',''].map(v=>encodeClipboardField(v,true)).join('\n'))).toEqual([['a'],[''],['']]);
  expect(parseClipboardTsv(encodeClipboardField('',true))).toEqual([['']]);
  expect(parseClipboardTsv([encodeClipboardField('',false),encodeClipboardField('',false)].join('\t'))).toEqual([['','']]);
  expect(parseClipboardTsv(encodeClipboardField('a"b\nc',true))).toEqual([['a"b\nc']]);
});

it('P12-044: conditional color-scale fills override manual colors both for ordinary low/high values and explicit higher-priority formatting',()=>{
  const wb=newWorkbook(),sh=wb.sheets[0];
  setCell(sh,0,0,{v:0,s:{bg:'#abcdef'}});setCell(sh,1,0,{v:100,s:{bg:'#abcdef'}});
  setCell(sh,2,0,{v:'txt',s:{bg:'#abcdef'}});
  sh.scales=[{r1:0,c1:0,r2:1,c2:0,colors:['#112233','#aabbcc']}];
  const ev=new Evaluator(wb);
  let html=printTable(sh,(r,c)=>ev.value(0,r,c));
  expect(html).toMatch(/background:#112233[^>]*>0<\/td>/);
  expect(html).toMatch(/background:#aabbcc[^>]*>100<\/td>/);
  expect(html).toMatch(/background:#abcdef[^>]*>txt<\/td>/);
  sh.cf=[{r1:1,c1:0,r2:1,c2:0,op:'gt',v1:'1',bg:'#ff0000'}];
  html=printTable(sh,(r,c)=>ev.value(0,r,c));
  expect(html).toMatch(/background:#ff0000[^>]*>100<\/td>/);
});

it('P12-045: drag-fill a single date with a month-only format extends the date; an elapsed minute format keeps its value',()=>{
  const wb=newWorkbook(),sh=wb.sheets[0];
  setCell(sh,0,0,{v:45000,s:{fmt:'mmmm'}});
  setCell(sh,0,1,{v:2,s:{fmt:'[m]'}});
  setCell(sh,0,2,{v:0.5,s:{fmt:'mm:ss'}});
  const plan=planDragFill(wb,0,{r1:0,c1:0,r2:0,c2:2},2,2);
  expect(plan.ok).toBe(true);
  if(!plan.ok)throw Error(plan.error);
  expect(plan.writes.filter(w=>w.c===0).map(w=>w.cell?.v)).toEqual([45001,45002]);
  expect(plan.writes.filter(w=>w.c===1).map(w=>w.cell?.v)).toEqual([2,2]);
  expect(plan.writes.filter(w=>w.c===2).map(w=>w.cell?.v)).toEqual([0.5,0.5]);
});
