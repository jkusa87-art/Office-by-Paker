import { expect, it } from 'vitest';
import { newWorkbook, setCell } from '../src/sheets/model';
import { Evaluator } from '../src/sheets/formula';

it('VALUE and NUMBERVALUE scale percentages before converting the decimal to a double', () => {
  const wb = newWorkbook(), sh = wb.sheets[0];
  const cases: [string,number|string][] = [
    ['VALUE("1e310%")',1e308],
    ['VALUE("-1e310%")',-1e308],
    ['NUMBERVALUE("1e312%%",".",",")',1e308],
    ['NUMBERVALUE("1e308'+'%'.repeat(162)+'",".",",")',1e-16],
    ['NUMBERVALUE("1e320%",".",",")','#LICZBA!'],
    ['VALUE("12,5%")',.125],
    ['NUMBERVALUE("12.5%%",".",",")',.00125],
    ['VALUE("1e310")','#LICZBA!'],
    ['VALUE("1e-999999%")',0],
    ['VALUE("1e-100000000000000000000000%")',0],
  ];
  cases.forEach(([f],r)=>setCell(sh,r,0,{f}));
  const e=new Evaluator(wb);
  cases.forEach(([f,want],r)=>{
    const v=e.value(0,r,0);
    expect(typeof v==='number'?v:String(v),f).toBe(want);
  });
});
