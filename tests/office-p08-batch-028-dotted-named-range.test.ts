import { expect, it } from 'vitest';
import { newWorkbook, setCell } from '../src/sheets/model';
import { validRangeName } from '../src/sheets/namedRanges';
import { Evaluator, adjustFormula, parseFormula, shiftFormula } from '../src/sheets/formula';

it('evaluates dotted defined names even when they start with an A1-looking prefix', () => {
  const wb = newWorkbook(), sh = wb.sheets[0];
  expect(validRangeName('A1.Sales')).toBe(true);
  expect(validRangeName('A1')).toBe(false);
  wb.names = [{name:'A1.Sales',ref:'$B$1'}];
  setCell(sh,0,1,{v:52});
  setCell(sh,1,1,{f:'a1.sales+1'});
  expect(parseFormula('A1.Sales')).toEqual({t:'name',name:'A1.Sales'});
  expect(new Evaluator(wb).value(0,1,1)).toBe(53);
  expect(shiftFormula('A1.Sales+A1',1,1)).toBe('A1.Sales+B2');
  expect(adjustFormula('A1.Sales+A1',sh.name,sh.name,'row',0,1)).toBe('A1.Sales+A2');
});
