import {it,expect} from 'vitest';
import {newWorkbook,newSheet,setCell,rowHidden,rowHiddenMap} from '../src/sheets/model';
import {Evaluator,xlLet} from '../src/sheets/formula';
import {rows} from '../src/sheets/axisGeometry';
import {printTable} from '../src/sheets/printTable';

function example(){
  const wb=newWorkbook(),sh=wb.sheets[0];
  setCell(sh,0,0,{v:'Kwota'});setCell(sh,1,0,{v:10});setCell(sh,2,0,{v:20});setCell(sh,3,0,{v:30});
  setCell(sh,4,0,{f:'SUBTOTAL(9,A2:A4)'});
  setCell(sh,5,0,{v:5});setCell(sh,6,0,{f:'1/0'});
  sh.hidden={2:true};sh.filterHidden={3:true};
  wb.names=[{name:'Amounts',ref:'Arkusz1!A2:A6'}];
  return wb;
}
const calc=(f:string)=>{
  const wb=example();setCell(wb.sheets[0],0,5,{f});
  return new Evaluator(wb).value(0,0,5);
};
it('P17-077 SUBTOTAL distinguishes filtering from manual hiding, ignores nested totals, and works with named and cross-sheet refs',()=>{
  expect(calc('SUBTOTAL(9,A2:A6)')).toBe(35);
  expect(calc('SUBTOTAL(109,A2:A6)')).toBe(15);
  expect(calc('SUBTOTAL(101,A2:A6)')).toBe(7.5);
  expect(calc('SUBTOTAL(2,A2:A6)')).toBe(3);
  expect(calc('SUMY.CZĘŚCIOWE(109,Amounts)')).toBe(15);
  expect(calc('SUBTOTAL(109,A2:A3,A6)')).toBe(15);
  expect(String(calc('SUBTOTAL(9,A2:A7)'))).toBe('#DZIEL/0!');
  expect(String(calc('SUBTOTAL(9,{1,2})'))).toBe('#ARG!');
  expect(String(calc('SUBTOTAL(100,A2)'))).toBe('#ARG!');
  const wb=example(),sh=wb.sheets[0],target=newSheet('Inny'); wb.sheets.push(target);
  setCell(target,0,0,{f:'SUBTOTAL(109,Arkusz1!A2:A6)'});
  expect(new Evaluator(wb).value(1,0,0)).toBe(15);
  expect(rowHidden(sh,2)&&rowHidden(sh,3)).toBe(true);
  expect(rows(sh).size(2)).toBe(0);
  expect(rows(sh).size(3)).toBe(0);
  const html=printTable(sh,(r,c)=>new Evaluator(wb).value(0,r,c));
  expect(html.includes('>20<')).toBe(false);
  delete sh.filterHidden;
  expect(rowHiddenMap(sh)).toEqual({2:true});
  expect(rows(sh).size(3)).toBe(24);
  expect(new Evaluator(wb).value(1,0,0)).toBe(45);
});
it('P17-078 AGGREGATE implements the 19-function dispatch and eight omission modes, retaining computed-array semantics',()=>{
  expect(String(calc('AGGREGATE(9,0,A2:A7)'))).toBe('#DZIEL/0!');
  expect(String(calc('AGGREGATE(9,1,A2:A7)'))).toBe('#DZIEL/0!');
  expect(calc('AGGREGATE(9,2,A2:A7)')).toBe(35);
  expect(calc('AGGREGATE(9,3,A2:A7)')).toBe(15);
  expect(String(calc('AGGREGATE(9,4,A2:A7)'))).toBe('#DZIEL/0!');
  expect(String(calc('AGGREGATE(9,5,A2:A7)'))).toBe('#DZIEL/0!');
  expect(calc('AGGREGATE(9,6,A2:A7)')).toBe(65);
  expect(calc('AGGREGATE(9,7,A2:A7)')).toBe(45);
  expect(calc('AGGREGATE(14,3,A2:A7,1)')).toBe(10);
  expect(calc('AGGREGATE(14,3,A2:A7*1,1)')).toBe(30);
  expect(calc('AGREGUJ(15,6,{1,2,#DIV/0!},2)')).toBe(2);
  expect(calc('AGGREGATE(12,4,{1,3,5})')).toBe(3);
  expect(calc('AGGREGATE(13,4,{1,2,2,3})')).toBe(2);
  expect(calc('AGGREGATE(16,6,{1,2,3,#DIV/0!},0.5)')).toBe(2);
  expect(calc('AGGREGATE(17,4,{1,2,3,4,5},2)')).toBe(3);
  expect(calc('AGGREGATE(18,4,{1,2,3,4,5},0.5)')).toBe(3);
  expect(calc('AGGREGATE(19,4,{1,2,3,4,5},2)')).toBe(3);
  expect(String(calc('AGGREGATE(14,6,{1,2})'))).toBe('#ARG!');
  expect(String(calc('AGGREGATE(9,8,A2:A7)'))).toBe('#ARG!');
  expect(xlLet('AGGREGATE(9,6,A1:A3)')).toBe('_xlfn.AGGREGATE(9,6,A1:A3)');
});
