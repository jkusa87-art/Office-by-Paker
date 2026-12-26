import { addr, getCell, key, MAX_COLS, MAX_ROWS, setCell, type Cell, type Merge, type Workbook } from './model';
import { ARRAY_FN, Evaluator, isErr, shiftFormula } from './formula';
import { validationAt, validateInput } from './rules';

type Write = { r: number; c: number; cell: Cell | undefined };
type FillPlan = { ok: true; writes: Write[] } | { ok: false; error: string };
const fail = (error: string): FillPlan => ({ok:false,error});
const intersects = (a:Merge,b:Merge) => a.r1<=b.r2 && b.r1<=a.r2 && a.c1<=b.c2 && b.c1<=a.c2;

/** Validate the complete edit before writing anything or adding an undo entry. */
export function planFill(wb:Workbook, si:number, rect:Merge, dir:'down'|'right'):FillPlan {
  const sh = wb.sheets[si];
  if (!sh || sh.protect) return fail('Arkusz jest chroniony.');
  const {r1,r2,c1,c2} = rect;
  if (![r1,r2,c1,c2].every(Number.isInteger) || r1<0 || c1<0 || r2<r1 || c2<c1 || r2>=MAX_ROWS || c2>=MAX_COLS)
    return fail('Nieprawidłowy zakres wypełnienia.');
  const down = dir==='down';
  if (down ? r1===r2 : c1===c2) return {ok:true,writes:[]};
  if ((r2-r1+1)*(c2-c1+1)>100000) return fail('Wypełnij mniejszy zakres (do 100 000 komórek).');
  if (sh.merges.some(m=>intersects(m,rect))) return fail('Wybierz zakres bez scalonych komórek.');
  const spill = new Evaluator(wb).spillOf(si);
  const writes:Write[]=[];
  for(let r=r1;r<=r2;r++) for(let c=c1;c<=c2;c++) {
    const existing=getCell(sh,r,c);
    if(spill.has(key(r,c)) || (existing?.f!==undefined && ARRAY_FN.test(existing.f)))
      return fail('Zakres obejmuje formułę tablicową lub jej wynik: '+addr(r,c));
    if(down ? r===r1 : c===c1) continue;
    const source=getCell(sh,down?r1:r,down?c:c1);
    const cell=source ? {...source,s:source.s?{...source.s}:undefined,
      f:source.f===undefined?undefined:shiftFormula(source.f,down?r-r1:0,down?0:c-c1)} : undefined;
    writes.push({r,c,cell});
  }
  // Evaluate validation against the proposed workbook, so relative formulas
  // are checked in their new locations, not against the original source.
  const validated=writes.filter(w=>validationAt(sh,w.r,w.c));
  if(validated.length){
    const candidate={...sh,cells:{...sh.cells}};
    writes.forEach(w=>setCell(candidate,w.r,w.c,w.cell));
    const evalCandidate=new Evaluator({...wb,sheets:wb.sheets.map((s,i)=>i===si?candidate:s)});
    for(const {r,c,cell} of validated){
      const rule=validationAt(sh,r,c)!;
      const value=cell?.f===undefined?cell?.v:evalCandidate.value(si,r,c);
      if(isErr(value)) return fail(addr(r,c)+': błąd formuły w komórce z walidacją.');
      const error=validateInput(rule,value==null?'':String(value),false);
      if(error) return fail(addr(r,c)+': '+error);
    }
  }
  return {ok:true,writes};
}
