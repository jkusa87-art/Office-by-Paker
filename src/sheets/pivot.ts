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
const groupLabels = (keys: ReadonlyMap<string,unknown>): Map<string,string> => {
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

function groupResult(fn:PivotFn,g?:Group):number|null {
  if (fn === 'count' || fn==='countNums') return g?.n ?? 0;
  if (!g?.n) return null;
  if(fn==='product'){
    if(g.productZero)return 0;
    const m=g.productMantissa??1,e=g.productExponent??0;
    const value=e < -1022 ? m*2**(e+1022)*2**-1022 : m*2**e;
    if(!Number.isFinite(value))throw new RangeError('Wynik tabeli przestawnej przekracza zakres liczbowy.');
    return value||0;
  }
  if(dispersion(fn)){
    const sample=fn==='var'||fn==='stdev';
    if(sample&&g.n<2)return null; // undefined statistic, not zero
    const sd=Math.sqrt(Math.max(0,(g.m2??0)/(g.n-(sample?1:0))))*(g.scale??0);
    const value=fn==='var'||fn==='varp'?sd*sd:sd;
    if(!Number.isFinite(value))throw new RangeError('Wynik tabeli przestawnej przekracza zakres liczbowy.');
    return value;
  }
  const divisor=fn==='avg'?g.n:1;
  const direct=g.overflow?NaN:((g.direct??0)+(g.directCorrection??0))/divisor;
  const value=fn==='sum'||fn==='avg'?(Number.isFinite(direct)?direct:((g.sum??0)+(g.correction??0))/divisor*(g.scale??0)):g.value;
  if(!Number.isFinite(value))throw new RangeError('Wynik tabeli przestawnej przekracza zakres liczbowy.');
  return value;
}
const pivotNumber = (v: unknown): number | null => {
  if (typeof v === 'number') return Number.isFinite(v) ? v : null;
  if (typeof v !== 'string') return null;
  const t = v.trim();
  // Use the decimal syntax accepted by sheet editing, not JS-specific 0x/0b/0o literals.
  if (!/^[+-]?(?:\d+(?:[.,]\d*)?|[.,]\d+)(?:e[+-]?\d+)?$/i.test(t)) return null;
  const n = Number(t.replace(',', '.'));
  return Number.isFinite(n) ? n : null;
};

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
  const result=(g?:Group)=>groupResult(spec.fn,g);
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
      : spec.fn==='countNums'||spec.fn==='product'||dispersion(spec.fn) ? (typeof raw==='number'&&Number.isFinite(raw)?raw:null) : pivotNumber(raw);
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
  const rl=groupLabels(rowAll),cl=groupLabels(colAll);
  rk.sort((a,b)=>compareCategories(a,b,rl)); ck.sort((a,b)=>compareCategories(a,b,cl));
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

// Advanced static pivot layout. The legacy buildPivot remains available for
// existing callers. Every displayed subtotal is aggregated from its original
// observations, not from already computed child statistics.
export type PivotOrder='asc'|'desc'|'source';
export type PivotDisplay='value'|'rowPercent'|'columnPercent'|'grandPercent';
export interface PivotDimension {field:number; order?:PivotOrder; subtotal?:boolean}
export interface PivotMeasure {field:number; fn:PivotFn; caption?:string; display?:PivotDisplay}
export interface PivotFilter {field:number; include:string[]}
export interface PivotTableSpec {
  rows:PivotDimension[];
  columns:PivotDimension[];
  measures:PivotMeasure[];
  filters?:PivotFilter[];
  bottomTotal?:boolean;
  rightTotal?:boolean;
  numericText?:boolean;
}
type PivotKind='detail'|'subtotal'|'grand';
export type PivotValue=string|number|null;
export interface PivotTableResult {
  matrix:PivotValue[][];
  headerRows:number;
  labelColumns:number;
  rowKinds:PivotKind[];
  columnKinds:PivotKind[];
  percentageColumns:boolean[];
  includedRows:number;
}
export const PIVOT_MAX_DIMENSIONS=8, PIVOT_MAX_MEASURES=8;
const PIVOT_MAX_OUTPUT=1_000_000, PIVOT_MAX_STATES=1_000_000, PIVOT_MAX_WORK=16_000_000;
const pivotCompare=new Intl.Collator('pl',{numeric:true}).compare;
// Compare typed numeric categories by actual value, not their displayed label.
// A stable type ordering also avoids a non-transitive mixed comparator.
const categoryNumber=(key:string)=>key.startsWith('n:')&&Number.isFinite(Number(key.slice(2)))?Number(key.slice(2)):undefined;
function compareCategories(a:string,b:string,labels:ReadonlyMap<string,string>):number{
  const x=categoryNumber(a),y=categoryNumber(b);
  if(x!==undefined&&y!==undefined)return x<y?-1:x>y?1:0;
  if(x!==undefined||y!==undefined)return x!==undefined?-1:1;
  return pivotCompare(labels.get(a)!,labels.get(b)!);
}
export const pivotCategoryKey=groupKey;

/** Values are keyed by both type and literal, not their displayed caption. */
export function pivotCategories(rows:unknown[][],field:number,limit=5000):{key:string;label:string}[] {
  if(!Number.isInteger(field)||field<0||field>=(rows[0]?.length??0))throw new RangeError('Niepoprawne pole filtru.');
  const keys=new Map<string,unknown>();
  for(let i=1;i<rows.length;i++){
    const v=rows[i][field],k=groupKey(v);
    keys.set(k,v);
    if(keys.size>limit)throw new RangeError('Za dużo różnych wartości w polu filtru (limit '+limit+'). Wybierz inne pole.');
  }
  const labels=groupLabels(keys);
  return [...labels].map(([key,label])=>({key,label})).sort((a,b)=>compareCategories(a.key,b.key,labels));
}
export function pivotFieldTitles(head:unknown[]):string[] {
  const values=head.map((v,i)=>v===null||v===undefined||v===''?'Pole '+(i+1):String(v));
  const counts=new Map<string,number>(),used=new Set<string>();
  for(const name of values)counts.set(name,(counts.get(name)??0)+1);
  return values.map((value,i)=>{
    let name=(counts.get(value)??0)>1?value+' (pole '+(i+1)+')':value;
    while(used.has(name))name+=' (pole '+(i+1)+')';
    used.add(name);return name;
  });
}
interface AxisNode { id:number; key:string; depth:number; children:Map<string,AxisNode> }
interface Axis { root:AxisNode; next:number; dimensions:PivotDimension[] }
interface AxisEntry {node:AxisNode; labels:string[]; kind:PivotKind}
const newAxis=(dimensions:PivotDimension[]):Axis=>({
  root:{id:0,key:'',depth:0,children:new Map()},next:1,dimensions
});
function axisPath(axis:Axis,row:unknown[],create:boolean):AxisNode[] {
  let node=axis.root;const path=[node];
  for(const field of axis.dimensions){
    const key=groupKey(row[field.field]);
    let child=node.children.get(key);
    if(!child){
      if(!create)throw new Error('Dane tabeli zmieniły się podczas obliczania.');
      if(axis.next>=PIVOT_MAX_OUTPUT)throw new RangeError('Za dużo kategorii tabeli przestawnej.');
      child={id:axis.next++,key,depth:node.depth+1,children:new Map()};
      node.children.set(key,child);
    }
    node=child;path.push(node);
  }
  return path;
}
function axisEntries(axis:Axis,showGrand:boolean):AxisEntry[] {
  if(!axis.dimensions.length)return [{node:axis.root,labels:[],kind:'detail'}];
  const out:AxisEntry[]=[];
  function walk(node:AxisNode,labels:string[]){
    if(node.depth===axis.dimensions.length){out.push({node,labels,kind:'detail'});return;}
    const titles=groupLabels(node.children);
    const children=[...node.children.values()];
    const order=axis.dimensions[node.depth].order??'asc';
    if(order!=='source')children.sort((a,b)=>(order==='desc'?-1:1)*compareCategories(a.key,b.key,titles));
    for(const child of children){
      const path=[...labels,titles.get(child.key)!];
      walk(child,path);
      if(child.depth<axis.dimensions.length&&axis.dimensions[child.depth-1].subtotal)
        out.push({node:child,labels:[...path,'Razem'],kind:'subtotal'});
    }
  }
  walk(axis.root,[]);
  if(showGrand)out.push({node:axis.root,labels:['Razem'],kind:'grand'});
  return out;
}
function selectedPath(axis:Axis,row:unknown[]):AxisNode[] {
  const path=axisPath(axis,row,false);
  return path.filter((_,i)=>i===0||i===path.length-1||axis.dimensions[i-1].subtotal);
}
function measureValue(raw:unknown,fn:PivotFn,numericText:boolean,sourceRow:number):number|null {
  if(fn==='count')return raw===null||raw===undefined||raw===''?null:1;
  if(fn!=='countNums'&&isErr(raw))
    throw new Error('Błąd wartości w danych tabeli przestawnej (wiersz '+sourceRow+'): '+raw.code);
  if(typeof raw==='number'&&Number.isFinite(raw))return raw;
  if(numericText&&(fn==='sum'||fn==='avg'||fn==='min'||fn==='max'))return pivotNumber(raw);
  return null;
}
export function buildPivotTable(source:unknown[][],spec:PivotTableSpec):PivotTableResult {
  const head=source[0]??[];
  const validField=(field:number)=>Number.isInteger(field)&&field>=0&&field<head.length;
  const validOrder=(o:PivotOrder|undefined)=>o===undefined||o==='asc'||o==='desc'||o==='source';
  const validDisplay=(d:PivotDisplay|undefined)=>d===undefined||d==='value'||d==='rowPercent'||d==='columnPercent'||d==='grandPercent';
  if(!head.length||head.length>MAX_COLS||source.length>MAX_ROWS||source.length*head.length>PIVOT_MAX_OUTPUT)
    throw new RangeError('Źródło tabeli przestawnej przekracza granice edytora lub limit miliona pól.');
  if(!Array.isArray(spec.rows)||!Array.isArray(spec.columns)||!Array.isArray(spec.measures)||
    spec.rows.length+spec.columns.length>PIVOT_MAX_DIMENSIONS||
    spec.measures.length<1||spec.measures.length>PIVOT_MAX_MEASURES)
    throw new RangeError('Wybierz od jednej do ośmiu wartości i maksymalnie osiem pól grupowania.');
  const dimensions=[...spec.rows,...spec.columns];
  if(dimensions.some(d=>!validField(d.field)||!validOrder(d.order))||
    new Set(dimensions.map(d=>d.field)).size!==dimensions.length)
    throw new RangeError('Pola wierszy i kolumn muszą być różne i poprawne.');
  if(spec.measures.some(m=>!validField(m.field)||!Object.prototype.hasOwnProperty.call(PIVOT_LABEL,m.fn)||
    !validDisplay(m.display)||m.caption!==undefined&&(typeof m.caption!=='string'||m.caption.length>120)))
    throw new RangeError('Niepoprawna wartość, podpis lub funkcja tabeli przestawnej.');
  const rawFilters=spec.filters??[];
  if(!Array.isArray(rawFilters)||rawFilters.length>PIVOT_MAX_DIMENSIONS||rawFilters.some(f=>
    !validField(f.field)||!Array.isArray(f.include)||f.include.length>5000||f.include.some(k=>typeof k!=='string'))||
    new Set(rawFilters.map(f=>f.field)).size!==rawFilters.length)
    throw new RangeError('Niepoprawne lub powtórzone pola filtrów tabeli przestawnej.');
  const filters=rawFilters.map(f=>({field:f.field,include:new Set(f.include)}));
  const accepted=(row:unknown[])=>filters.every(f=>f.include.has(groupKey(row[f.field])));
  const rowAxis=newAxis(spec.rows),colAxis=newAxis(spec.columns);
  let includedRows=0;
  // Build axes before allocating the aggregate grid. The materialized output
  // is checked before performing the potentially much more expensive pass.
  for(let i=1;i<source.length;i++){
    const row=source[i];if(!accepted(row))continue;
    includedRows++;axisPath(rowAxis,row,true);axisPath(colAxis,row,true);
  }
  if(!includedRows)throw new RangeError('Żaden wiersz nie spełnia filtrów tabeli przestawnej.');
  const rowEntries=axisEntries(rowAxis,spec.bottomTotal!==false);
  const colEntries=axisEntries(colAxis,spec.rightTotal!==false);
  const measureCount=spec.measures.length;
  const labelColumns=Math.max(1,spec.rows.length),headerRows=Math.max(1,spec.columns.length+1);
  const height=headerRows+rowEntries.length,width=labelColumns+colEntries.length*measureCount;
  if(height>MAX_ROWS||width>MAX_COLS||height*width>PIVOT_MAX_OUTPUT)
    throw new RangeError('Tabela przestawna przekracza granice edytora (liczba kategorii lub limit miliona pól).');
  const paths=(axis:Axis)=>axis.dimensions.length===0?1:2+axis.dimensions.slice(0,-1).filter(d=>d.subtotal).length;
  if(includedRows*paths(rowAxis)*paths(colAxis)*measureCount>PIVOT_MAX_WORK)
    throw new RangeError('Tabela przestawna wymaga zbyt wielu obliczeń. Użyj mniejszej liczby pól, sum częściowych lub filtrów.');
  const groups=new Map<string,Group>();
  const address=(row:AxisNode,col:AxisNode,m:number)=>row.id+','+col.id+','+m;
  for(let i=1;i<source.length;i++){
    const row=source[i];if(!accepted(row))continue;
    const rp=selectedPath(rowAxis,row),cp=selectedPath(colAxis,row);
    const values=spec.measures.map(m=>measureValue(row[m.field],m.fn,spec.numericText===true,i+1));
    for(const a of rp)for(const b of cp)for(let m=0;m<measureCount;m++){
      const value=values[m];if(value===null)continue;
      const key=address(a,b,m);
      let group=groups.get(key);
      if(!group){
        if(groups.size>=PIVOT_MAX_STATES)throw new RangeError('Za dużo agregatów tabeli przestawnej.');
        group={n:0,value:0};groups.set(key,group);
      }
      add(group,value,spec.measures[m].fn);
    }
  }
  const get=(r:AxisNode,c:AxisNode,m:number)=>groupResult(spec.measures[m].fn,groups.get(address(r,c,m)));
  const display=(r:AxisNode,c:AxisNode,m:number):number|null=>{
    const value=get(r,c,m),mode=spec.measures[m].display??'value';
    if(value===null||mode==='value')return value;
    const denominator=mode==='rowPercent'?get(r,colAxis.root,m):
      mode==='columnPercent'?get(rowAxis.root,c,m):get(rowAxis.root,colAxis.root,m);
    if(denominator===null||denominator===0)return null;
    const percent=value/denominator;
    if(!Number.isFinite(percent))throw new RangeError('Wynik procentowy tabeli przestawnej przekracza zakres liczbowy.');
    return percent;
  };
  const names=pivotFieldTitles(head),captionUsed=new Set<string>();
  const captions=spec.measures.map(m=>{
    const base=m.caption?.trim()||PIVOT_LABEL[m.fn]+': '+names[m.field];
    let caption=base,n=1;while(captionUsed.has(caption))caption=base+' ('+(++n)+')';
    captionUsed.add(caption);return caption;
  });
  const matrix:PivotValue[][]=Array.from({length:headerRows},()=>Array<PivotValue>(width).fill(null));
  for(let i=0;i<spec.rows.length;i++)matrix[headerRows-1][i]=names[spec.rows[i].field];
  if(!spec.rows.length)matrix[headerRows-1][0]='Wszystkie dane';
  for(let i=0;i<spec.columns.length;i++)matrix[i][0]=names[spec.columns[i].field];
  const columnKinds:PivotKind[]=Array<PivotKind>(labelColumns).fill('detail');
  const percentageColumns:boolean[]=Array<boolean>(labelColumns).fill(false);
  colEntries.forEach((entry,c)=>spec.measures.forEach((m,j)=>{
    const col=labelColumns+c*measureCount+j;
    for(let i=0;i<spec.columns.length;i++)matrix[i][col]=entry.labels[i]??null;
    matrix[headerRows-1][col]=captions[j];
    columnKinds.push(entry.kind);
    percentageColumns.push(!!m.display&&m.display!=='value');
  }));
  const rowKinds:PivotKind[]=Array<PivotKind>(headerRows).fill('detail');
  for(const row of rowEntries){
    const out:PivotValue[]=Array<PivotValue>(width).fill(null);
    if(!spec.rows.length)out[0]='Wszystkie dane';
    else for(let i=0;i<labelColumns;i++)out[i]=row.labels[i]??null;
    colEntries.forEach((col,c)=>spec.measures.forEach((_,m)=>{
      out[labelColumns+c*measureCount+m]=display(row.node,col.node,m);
    }));
    matrix.push(out);rowKinds.push(row.kind);
  }
  return {matrix,headerRows,labelColumns,rowKinds,columnKinds,percentageColumns,includedRows};
}
