import {afterEach,expect,it,vi} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {paginate} from '../src/writer/pagination';
import {openSlideWizard} from '../src/slides/wizard';
import * as ai from '../src/ai/core';

function evalFormula(f:string) {
  const wb=newWorkbook(), sh=wb.sheets[0];
  setCell(sh,0,0,{v:3});setCell(sh,1,0,{v:5});
  setCell(sh,4,0,{f});
  return new Evaluator(wb).value(0,4,0);
}
it('P04-043 duplicate case-insensitive LAMBDA parameters cannot shadow an argument',()=>{
  expect(String(evalFormula('LAMBDA(x,X,x)(1,2)'))).toBe('#ARG!');
  expect(evalFormula('IFERROR(LAMBDA(x,X,x)(1,2),42)')).toBe(42);
  expect(evalFormula('LAMBDA(x,y,x+y)(1,2)')).toBe(3);
});
it('P04-044 BYROW and BYCOL reject extra data arguments rather than silently ignoring them',()=>{
  expect(String(evalFormula('BYROW(A1:A2,99,LAMBDA(x,SUM(x)))'))).toBe('#ARG!');
  expect(String(evalFormula('BYCOL(A1:A2,99,LAMBDA(x,SUM(x)))'))).toBe('#ARG!');
  expect(String(evalFormula('BYROW(A1:A2,LAMBDA(x,y,x+y))'))).toBe('#ARG!');
  expect(evalFormula('BYROW(A1:A2,LAMBDA(x,SUM(x)))')).toBe(3);
  expect(evalFormula('BYCOL(A1:A2,LAMBDA(x,SUM(x)))')).toBe(8);
});
it('P04-045 pagination refuses invalid or subpixel measurements without entering an unbounded page loop',()=>{
  expect(paginate([{top:0,bottom:Infinity}],100)).toEqual({cuts:[],gaps:[]});
  expect(paginate([{top:0,bottom:100}],0.01)).toEqual({cuts:[],gaps:[]});
  expect(paginate([{top:NaN,bottom:100}],100)).toEqual({cuts:[],gaps:[]});
  expect(paginate([{top:0,bottom:305}],100).cuts).toEqual([100,200,300]);
});
afterEach(()=>{vi.restoreAllMocks();document.body.replaceChildren();});
it('P04-046 the presentation wizard refuses an oversized response and leaves the existing deck unchanged',async()=>{
  vi.spyOn(ai,'loadAiSettings').mockReturnValue({...ai.defaultSettings(),consent:true,key:'test',provider:'openai'});
  vi.spyOn(ai,'ask').mockResolvedValue(JSON.stringify({slides:Array.from({length:21},(_,i)=>({title:'Slajd '+i,bullets:['Treść']}))}));
  const root=document.body.appendChild(document.createElement('div'));
  const apply=vi.fn();
  openSlideWizard(root,[],apply);
  root.querySelector<HTMLInputElement>('#p-topic')!.value='Test';
  const go=root.querySelector<HTMLButtonElement>('[data-x=ai]')!;
  go.click();
  await vi.waitFor(()=>expect(go.disabled).toBe(false));
  expect(apply).not.toHaveBeenCalled();
  expect(go.isConnected).toBe(true);
  expect(root.querySelector('.toast')).toBeTruthy();
});
