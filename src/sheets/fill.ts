import { addr, getCell, key, MAX_COLS, MAX_ROWS, setCell, type Cell, type Merge, type Workbook } from './model';
import { ARRAY_FN, Evaluator, isErr, shiftFormula } from './formula';
import { validationAt, validateCellValue } from './rules';
import { formatValue, parseFmt } from './format';

type Write = { r: number; c: number; cell: Cell | undefined };
type FillPlan = { ok: true; writes: Write[] } | { ok: false; error: string };
const fail = (error: string): FillPlan => ({ok:false,error});
const intersects = (a:Merge,b:Merge) => a.r1<=b.r2 && b.r1<=a.r2 && a.c1<=b.c2 && b.c1<=a.c2;

const validRect=(m:Merge)=>[m.r1,m.r2,m.c1,m.c2].every(Number.isInteger) && m.r1>=0 && m.c1>=0 && m.r2>=m.r1 && m.c2>=m.c1 && m.r2<MAX_ROWS && m.c2<MAX_COLS;

function rangeError(wb:Workbook,si:number,rect:Merge):string|undefined {
  const sh=wb.sheets[si];
  if(!sh || sh.protect) return 'Arkusz jest chroniony.';
  if(!validRect(rect)) return 'Nieprawidłowy zakres operacji.';
  if((rect.r2-rect.r1+1)*(rect.c2-rect.c1+1)>100000) return 'Wybierz mniejszy zakres (do 100 000 komórek).';
  if(sh.merges.some(m=>intersects(m,rect))) return 'Wybierz zakres bez scalonych komórek.';
  const spill=new Evaluator(wb).spillOf(si);
  for(let r=rect.r1;r<=rect.r2;r++) for(let c=rect.c1;c<=rect.c2;c++){
    const existing=getCell(sh,r,c);
    if(spill.has(key(r,c)) || (existing?.f!==undefined && ARRAY_FN.test(existing.f)))
      return 'Zakres obejmuje formułę tablicową lub jej wynik: '+addr(r,c);
  }
}

function validatedPlan(wb:Workbook,si:number,writes:Write[]):FillPlan {
  const sh=wb.sheets[si];
  if(!sh.dv?.length&&writes.length===1)return {ok:true,writes};
  const targets=new Set<string>();
  for(const {r,c} of writes){
    const target=key(r,c);
    if(targets.has(target))return fail(addr(r,c)+': powielona komórka docelowa.');
    targets.add(target);
  }
  const validated=writes.filter(w=>validationAt(sh,w.r,w.c));
  if(validated.length){
    const candidate={...sh,cells:{...sh.cells}};
    writes.forEach(w=>setCell(candidate,w.r,w.c,w.cell));
    const evalCandidate=new Evaluator({...wb,sheets:wb.sheets.map((s,i)=>i===si?candidate:s)});
    for(const {r,c,cell} of validated){
      const rule=validationAt(sh,r,c)!;
      const value=cell?.f===undefined&&!cell?.error?cell?.v:evalCandidate.value(si,r,c);
      if(isErr(value)) return fail(addr(r,c)+': błąd formuły w komórce z walidacją.');
      const error=validateCellValue(rule,value);
      if(error){
        // W komunikacie pokazujemy pozycje listy tak, jak widać je w komórce (23%, nie 0.23).
        const fmt=getCell(sh,r,c)?.s?.fmt;
        return fail(addr(r,c)+': '+(rule.kind==='list'&&fmt?'Dozwolone wartości: '+(rule.items??[]).map(x=>x.trim()&&Number.isFinite(Number(x))?formatValue(Number(x),fmt):x).join(', '):error));
      }
    }
  }
  return {ok:true,writes};
}

/** Editing one cell may replace a merge or array's anchor, but never its covered cells. */
export function planSingleCellWrite(wb:Workbook,si:number,r:number,c:number,cell:Cell|undefined,ev?:Evaluator):FillPlan {
  const sh=wb.sheets[si];
  if(!sh||sh.protect)return fail('Arkusz jest chroniony.');
  if(!validRect({r1:r,r2:r,c1:c,c2:c}))return fail('Nieprawidłowa komórka docelowa.');
  if(sh.merges.some(m=>r>=m.r1&&r<=m.r2&&c>=m.c1&&c<=m.c2&&(r!==m.r1||c!==m.c1)))return fail('Edytuj pierwszą komórkę scalonego zakresu.');
  if((ev??new Evaluator(wb)).spillOf(si).has(key(r,c)))return fail('Nie można zmienić wyniku formuły tablicowej. Edytuj jej źródło.');
  return validatedPlan(wb,si,[{r,c,cell}]);
}

/** Common preflight for an atomic cell-range write, including paste. */
export function planCellWrites(wb:Workbook,si:number,rect:Merge,writes:Write[]):FillPlan {
  const err=rangeError(wb,si,rect);if(err)return fail(err);
  if(writes.some(w=>!Number.isInteger(w.r)||!Number.isInteger(w.c)||w.r<rect.r1||w.r>rect.r2||w.c<rect.c1||w.c>rect.c2))
    return fail('Nieprawidłowa komórka docelowa.');
  return validatedPlan(wb,si,writes);
}

/** Preflight disjoint writes without treating untouched cells between them as targets. */
export function planSparseWrites(wb:Workbook,si:number,writes:Write[]):FillPlan {
  const sh=wb.sheets[si];
  if(!sh||sh.protect)return fail('Arkusz jest chroniony.');
  if(writes.length>100000)return fail('Wybierz mniej komórek (do 100 000).');
  if(writes.some(({r,c})=>!validRect({r1:r,r2:r,c1:c,c2:c})))return fail('Nieprawidłowa komórka docelowa.');
  const spill=new Evaluator(wb).spillOf(si);
  for(const {r,c} of writes){
    if(sh.merges.some(m=>r>=m.r1&&r<=m.r2&&c>=m.c1&&c<=m.c2))return fail(addr(r,c)+': komórka scalona.');
    const cell=getCell(sh,r,c);
    if(spill.has(key(r,c))||(cell?.f!==undefined&&ARRAY_FN.test(cell.f)))return fail(addr(r,c)+': formuła tablicowa lub jej wynik.');
  }
  return validatedPlan(wb,si,writes);
}

export const copyShiftedCell=(source:Cell|undefined,dr:number,dc:number):Cell|undefined=>{
  if (!source) return undefined;
  const copy={...source,s:source.s?{...source.s}:undefined};
  if (source.f!==undefined) {
    copy.f=shiftFormula(source.f,dr,dc);
    // A cached result belongs to the source cell, not a newly copied formula.
    // In particular, an unsupported function must not display a stale value.
    if (dr || dc) {delete copy.v;delete copy.error;}
  }
  return copy;
};

/** Remove repeated data rows using computed values, not formula strings.
 * Keep blank/error rows instead of deleting data on an uncertain comparison.
 * Relocate relative references with retained rows and validate all writes. */
export function planRemoveDuplicateRows(wb:Workbook,si:number,rect:Merge):FillPlan&{removed:number} {
  const err=rangeError(wb,si,rect);if(err)return {...fail(err),removed:0};
  const sh=wb.sheets[si],ev=new Evaluator(wb),seen=new Set<string>(),keep:number[]=[];
  let removed=0;
  for(let r=rect.r1;r<=rect.r2;r++){
    const parts:string[]=[];let uncertain=false;
    for(let c=rect.c1;c<=rect.c2;c++){
      const v=ev.value(si,r,c);
      if(isErr(v)){uncertain=true;break;}
      parts.push(v===null?'':String(v).trim().toLowerCase());
    }
    if(uncertain||parts.every(v=>v==='')){keep.push(r);continue;}
    const k=JSON.stringify(parts);
    if(seen.has(k)){removed++;continue;}
    seen.add(k);keep.push(r);
  }
  if(!removed)return {ok:true,writes:[],removed:0};
  const writes:Write[]=[];
  for(let r=rect.r1;r<=rect.r2;r++)for(let c=rect.c1;c<=rect.c2;c++){
    const source=keep[r-rect.r1];
    if(source===r)continue;
    const cell=source===undefined?undefined:copyShiftedCell(getCell(sh,source,c),r-source,0);
    if(cell!==undefined||getCell(sh,r,c)!==undefined)writes.push({r,c,cell});
  }
  const plan=validatedPlan(wb,si,writes);
  return {...plan,removed:plan.ok?removed:0};
}

/** Validate the complete edit before writing anything or adding an undo entry. */
export function planFill(wb:Workbook, si:number, rect:Merge, dir:'down'|'right'):FillPlan {
  const sh=wb.sheets[si];
  if(!sh || sh.protect) return fail('Arkusz jest chroniony.');
  if(!validRect(rect)) return fail('Nieprawidłowy zakres wypełnienia.');
  const {r1,r2,c1,c2}=rect,down=dir==='down';
  if(down?r1===r2:c1===c2) return {ok:true,writes:[]};
  const err=rangeError(wb,si,rect);if(err)return fail(err);
  const writes:Write[]=[];
  for(let r=r1;r<=r2;r++) for(let c=c1;c<=c2;c++) {
    if(down?r===r1:c===c1)continue;
    writes.push({r,c,cell:copyShiftedCell(getCell(sh,down?r1:r,down?c:c1),down?r-r1:0,down?0:c-c1)});
  }
  return validatedPlan(wb,si,writes);
}

/** Plan an entire drag-fill (including numeric and text-number series) atomically. */
export function planDragFill(wb:Workbook,si:number,src:Merge,tr:number,tc:number):FillPlan {
  if(!validRect(src)|| !Number.isInteger(tr)|| !Number.isInteger(tc)||
    tr<src.r2||tc<src.c2||(tr>src.r2&&tc>src.c2)) return fail('Nieprawidłowy zakres wypełnienia.');
  if(tr===src.r2&&tc===src.c2)return {ok:true,writes:[]};
  const rect={...src,r2:tr,c2:tc};
  const err=rangeError(wb,si,rect);if(err)return fail(err);
  const sh=wb.sheets[si], down=tr>src.r2;
  const n=down?src.r2-src.r1+1:src.c2-src.c1+1;
  const lines=down?src.c2-src.c1+1:src.r2-src.r1+1;
  const total=down?tr-src.r2:tc-src.c2;
  const writes:Write[]=[];
  for(let li=0;li<lines;li++){
    const cells=Array.from({length:n},(_,k)=>getCell(sh,down?src.r1+k:src.r1+li,down?src.c1+li:src.c1+k));
    const nums=cells.map(x=>x&&x.f===undefined&&typeof x.v==='number'?x.v:null);
    const allNum=n>=2&&nums.every(x=>x!==null);
    // A single calendar date is extended by one day; a plain number or an
    // elapsed/time-only value still follows ordinary single-seed copying.
    const seedFormat = n===1 && nums[0]!==null ? parseFmt(cells[0]?.s?.fmt) : undefined;
    const dateTokens=seedFormat?.date.replace(/"[^"]*"|\\./g,'')??'';
    const dateSeries=seedFormat?.kind==='date' && (/[dy]/i.test(dateTokens)||
      (/m/i.test(dateTokens)&&!/[hs]|\[(?:hh?|mm?|ss?)\]/i.test(dateTokens)));
    const start=nums[0] as number, end=nums[n-1] as number;
    const difference=allNum?end-start:0;
    // If endpoint subtraction overflows, divide first; a valid finite
    // per-cell step can still exist in a series across both numeric signs.
    const step=allNum?(Number.isFinite(difference)?difference/(n-1):end/(n-1)-start/(n-1)):0;
    // Extend multiple consecutive text-number seeds (e.g. INV007, INV009)
    // only when they share the prefix and have a consistent integer step.
    const labels=cells.map(cell=>cell?.f===undefined&&typeof cell?.v==='string'
      ? /^(.*?)(\d+)$/.exec(cell.v):null);
    const m0=labels[0];
    // Identifiers are strings, not binary64 numbers. Bound integer parsing
    // and expansion so excessive text cannot turn fill into unbounded work.
    const maxSuffixDigits=128;
    const suffixes=labels.map(m=>m&&m[2].length<=maxSuffixDigits?BigInt(m[2]):null);
    if(n===1&&m0&&suffixes[0]===null)return fail('Numer serii jest zbyt długi.');
    const labelStep=n===1?1n:suffixes[0]!==null&&suffixes[1]!==null?suffixes[1]-suffixes[0]:0n;
    const textSeries=!!m0&&(n===1||(labels.every(m=>m&&m[1]===m0[1])&&
      suffixes.every((v,i)=>v!==null&&(i===0||suffixes[i-1]!==null&&v-(suffixes[i-1] as bigint)===labelStep))));
    const padWidth=m0&&labels.some(m=>m&&/^0\d/.test(m[2]))?
      labels.reduce((max,m)=>Math.max(max,m?.[2].length??0),0):0;
    for(let k=1;k<=total;k++){
      const r=down?src.r2+k:src.r1+li,c=down?src.c1+li:src.c2+k;
      const i=(k-1)%n,base=cells[i];
      let cell=copyShiftedCell(base,down?r-(src.r1+i):0,down?0:c-(src.c1+i));
      if(cell&&allNum){
        const last=nums[n-1] as number;
        const product=step*k;
        // Step multiplication can overflow although adding the opposite-signed
        // last seed would bring the extrapolated value into the finite range.
        const value=Number.isFinite(product)?last+product:(last/2+step*(k/2))*2;
        if(!Number.isFinite(value))return fail(addr(r,c)+': wynik serii nie jest skończoną liczbą.');
        cell.v=value;
      }else if(cell&&dateSeries){
        const value=(nums[0] as number)+k;
        if(!Number.isFinite(value))return fail(addr(r,c)+': wynik serii nie jest skończoną liczbą.');
        cell.v=value;
      }else if(cell&&m0&&textSeries){
        const value=suffixes[n-1]!+labelStep*BigInt(k);
        const digits=String(value);
        if(value<0n||digits.length>maxSuffixDigits)return fail(addr(r,c)+': numer serii przekracza bezpieczny zakres.');
        cell.v=m0[1]+digits.padStart(padWidth,'0');
      }
      writes.push({r,c,cell});
    }
  }
  return validatedPlan(wb,si,writes);
}
