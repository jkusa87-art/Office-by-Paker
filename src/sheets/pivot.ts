import { MAX_ROWS, MAX_COLS } from './model';
import { isErr } from './formula';
// Tabela przestawna: grupuje dane z zakresu (pierwszy wiersz = nagłówki) i zwraca gotową tabelę wartości.
export type PivotFn = 'sum' | 'count' | 'avg' | 'min' | 'max' | 'countNums' | 'var' | 'varp' | 'stdev' | 'stdevp' | 'product';
export const PIVOT_LABEL: Record<PivotFn, string> = { sum: 'Suma', count: 'Liczba', avg: 'Średnia', min: 'Minimum', max: 'Maksimum', countNums:'Liczba wartości liczbowych', var:'Wariancja próby', varp:'Wariancja populacji', stdev:'Odchylenie standardowe próby', stdevp:'Odchylenie standardowe populacji', product:'Iloczyn' };
export interface PivotSpec { rowField: number; colField: number | null; valField: number; fn: PivotFn }

const label = (v: unknown) => (v === null || v === undefined || v === '' ? '(puste)' : String(v));
// A literal value equal to the empty-category caption must remain a separate group.
const groupKey = (v: unknown) => v === null || v === undefined || v === '' ? '' :
  (typeof v==='number'?'n:':typeof v==='boolean'?'b:':isErr(v)?'e:':'s:') + String(v);
const groupLabels = (keys: ReadonlyMap<string,Group>): Map<string,string> => {
  const base=(k:string)=>k?k.slice(2):'(puste)';
  const counts=new Map<string,number>(),used=new Set<string>();
  for(const k of keys.keys()){const t=base(k);counts.set(t,(counts.get(t)??0)+1);used.add(t);}
  used.add('Razem'); // reserved for the grand total, not a source category
  const out=new Map<string,string>();
  for(const k of keys.keys()){
    const t=base(k);let display=t;
    if((counts.get(t)??0)>1&&k){
      if(k==='s:(puste)'&&keys.has(''))display='"'+t+'"';
      else if(k.startsWith('n:'))display=t+' [liczba]';
      else if(k.startsWith('b:'))display=t+' [logiczna]';
      else if(k.startsWith('e:'))display=t+' [błąd]';
      if(display!==t){while(used.has(display))display='"'+display+'"';used.add(display);}
    }
    if(display==='Razem'){
      display='"Razem"';
      while(used.has(display))display='"'+display+'"';
      used.add(display);
    }
    out.set(k,display);
  }
  return out;
};
interface Group { n: number; value: number; scale?: number; sum?: number; correction?:number; direct?:number; directCorrection?:number; overflow?:boolean; mean?:number; m2?:number; productMantissa?:number; productExponent?:number; productZero?:boolean }
const dispersion = (fn:PivotFn) => fn==='var'||fn==='varp'||fn==='stdev'||fn==='stdevp';
function add(group: Group, x: number, fn: PivotFn) {
  if(fn==='product'){
    if(x===0)group.productZero=true;
    else if(!group.productZero){
      // Keep the exponent separate so intermediate overflow or underflow
      // does not destroy a later finite result (or a real zero).
      const e=Math.min(1023,Math.floor(Math.log2(Math.abs(x))));
      let m=(group.productMantissa??1)*(x/2**e),ex=(group.productExponent??0)+e;
      if(Math.abs(m)>=2){m/=2;ex++;}
      else if(Math.abs(m)<1){m*=2;ex--;}
      group.productMantissa=m;group.productExponent=ex;
    }
  }else if(dispersion(fn)){
    // Welford in a dynamically scaled domain. The standard deviation can
    // be finite even when squaring the original observations would overflow.
    let scale=group.scale??0,mean=group.mean??0,m2=group.m2??0;
    const abs=Math.abs(x);
    if(abs>scale){const factor=scale/abs;mean*=factor;m2*=factor*factor;scale=abs;}
    const value=scale?x/scale:0;
    const delta=value-mean;
    mean+=delta/(group.n+1);
    m2+=delta*(value-mean);
    group.scale=scale;group.mean=mean;group.m2=m2;
  }else if(fn==='sum'||fn==='avg'){
    if(!group.overflow){
      const direct=group.direct??0,next=direct+x;
      if(Number.isFinite(next)){
        group.direct=next;
        group.directCorrection=(group.directCorrection??0)+(Math.abs(direct)>=Math.abs(x)?(direct-next)+x:(x-next)+direct);
      }else group.overflow=true;
    }
    let scale=group.scale??0,sum=group.sum??0,correction=group.correction??0;
    const abs=Math.abs(x);
    if(abs>scale){const factor=scale/abs;sum*=factor;correction*=factor;scale=abs;}
    if(scale){const v=x/scale,next=sum+v;correction+=Math.abs(sum)>=Math.abs(v)?(sum-next)+v:(v-next)+sum;sum=next;}
    group.scale=scale;group.sum=sum;group.correction=correction;
  }else if(!group.n)group.value=x;
  else if(fn==='min')group.value=Math.min(group.value,x);
  else if(fn==='max')group.value=Math.max(group.value,x);
  group.n++;
}

/** rows: dane z nagłówkiem w rows[0]. Wynik: macierz komórek (z wierszem/kolumną sum). */
export function buildPivot(rows: unknown[][], spec: PivotSpec): (string | number | null)[][] {
  const head = rows[0] ?? [];
  const validField = (i:number) => Number.isInteger(i) && i>=0 && i<head.length;
  if(!Object.prototype.hasOwnProperty.call(PIVOT_LABEL,spec.fn) || !validField(spec.rowField) || !validField(spec.valField) || (spec.colField!==null && !validField(spec.colField)))
    throw new RangeError('Niepoprawne pole lub funkcja tabeli przestawnej.');
  const rowAll = new Map<string,Group>(), colAll = new Map<string,Group>();
  const cell = new Map<string, Map<string,Group>>();
  const all = { n:0, value:0 };
  function group(map: Map<string,Group>, key: string) {
    let g = map.get(key);
    if (!g) { g = { n:0, value:0 }; map.set(key,g); }
    return g;
  }
  function result(g?: Group) {
    if (spec.fn === 'count' || spec.fn==='countNums') return g?.n ?? 0;
    if (!g?.n) return null;
    if(spec.fn==='product'){
      if(g.productZero)return 0;
      const m=g.productMantissa??1,e=g.productExponent??0;
      const value=e < -1022 ? m*2**(e+1022)*2**-1022 : m*2**e;
      if(!Number.isFinite(value))throw new RangeError('Wynik tabeli przestawnej przekracza zakres liczbowy.');
      return value||0;
    }
    if(dispersion(spec.fn)){
      const sample=spec.fn==='var'||spec.fn==='stdev';
      if(sample&&g.n<2)return null; // undefined statistic, not zero
      const sd=Math.sqrt(Math.max(0,(g.m2??0)/(g.n-(sample?1:0))))*(g.scale??0);
      const value=spec.fn==='var'||spec.fn==='varp'?sd*sd:sd;
      if(!Number.isFinite(value))throw new RangeError('Wynik tabeli przestawnej przekracza zakres liczbowy.');
      return value;
    }
    const divisor=spec.fn==='avg'?g.n:1;
    const direct=g.overflow?NaN:((g.direct??0)+(g.directCorrection??0))/divisor;
    const value=spec.fn==='sum'||spec.fn==='avg'?(Number.isFinite(direct)?direct:((g.sum??0)+(g.correction??0))/divisor*(g.scale??0)):g.value;
    if(!Number.isFinite(value))throw new RangeError('Wynik tabeli przestawnej przekracza zakres liczbowy.');
    return value;
  }
  const num = (v: unknown): number | null => {
    if (typeof v === 'number') return Number.isFinite(v) ? v : null;
    if (typeof v !== 'string') return null;
    const t = v.trim();
    // Use the decimal syntax accepted by sheet editing, not JS-specific 0x/0b/0o literals.
    if (!/^[+-]?(?:\d+(?:[.,]\d*)?|[.,]\d+)(?:e[+-]?\d+)?$/i.test(t)) return null;
    const n = Number(t.replace(',', '.'));
    return Number.isFinite(n) ? n : null;
  };
  for (let i=1; i<rows.length; i++) {
    const r = rows[i];
    const a = groupKey(r[spec.rowField]); const b = spec.colField === null ? '' : groupKey(r[spec.colField]);
    const row = group(rowAll,a);
    const col = spec.colField === null ? null : group(colAll,b);
    if (rowAll.size + 2 > MAX_ROWS || (col && (colAll.size + 2 > MAX_COLS || (rowAll.size + 2) * (colAll.size + 2) > 1000000)))
      throw new RangeError('Tabela przestawna przekracza granice edytora (liczba kategorii lub limit miliona pól).');
    const raw = r[spec.valField];
    if (spec.fn !== 'count' && spec.fn !== 'countNums' && isErr(raw)) throw new Error('Błąd wartości w danych tabeli przestawnej (wiersz '+(i+1)+'): '+raw.code);
    const x = spec.fn === 'count' ? (raw === null || raw === undefined || raw === '' ? null : 1)
      : spec.fn==='countNums'||spec.fn==='product'||dispersion(spec.fn) ? (typeof raw==='number'&&Number.isFinite(raw)?raw:null) : num(raw);
    if (x === null) continue;
    add(row,x,spec.fn);
    add(all,x,spec.fn);
    if (col) {
      add(col,x,spec.fn);
      let fields = cell.get(a);
      if (!fields) { fields = new Map(); cell.set(a,fields); }
      add(group(fields,b),x,spec.fn);
    }
  }
  const rk = Array.from(rowAll.keys()), ck = Array.from(colAll.keys());
  const cmp = new Intl.Collator('pl', { numeric:true }).compare;
  const rl=groupLabels(rowAll),cl=groupLabels(colAll);
  rk.sort((a,b)=>cmp(rl.get(a)!,rl.get(b)!)); ck.sort((a,b)=>cmp(cl.get(a)!,cl.get(b)!));
  const title = `${PIVOT_LABEL[spec.fn]}: ${label(head[spec.valField])}`;
  const out: (string | number | null)[][] = [];
  if (spec.colField === null) {
    out.push([label(head[spec.rowField]), title]);
    for (const a of rk) out.push([rl.get(a)!, result(rowAll.get(a))]);
    out.push(['Razem', result(all)]);
  } else {
    out.push([`${title} (${label(head[spec.rowField])} \\ ${label(head[spec.colField])})`, ...ck.map(b=>cl.get(b)!), 'Razem']);
    for (const a of rk) out.push([rl.get(a)!, ...ck.map((b) => result(cell.get(a)?.get(b))), result(rowAll.get(a))]);
    out.push(['Razem', ...ck.map((b) => result(colAll.get(b))), result(all)]);
  }
  return out;
}
