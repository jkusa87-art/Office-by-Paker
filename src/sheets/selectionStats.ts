import { MAX_ROWS, type Sheet, type Merge } from './model';
import type { Evaluator } from './formula';

// Walk occupied cells rather than truncating the selection or scanning its entire area.
export function selectionStats(sh:Sheet,ev:Evaluator,si:number,box:Merge) {
  let n=0,sum=0,mean=0,count=0;
  const keys=new Set([...Object.keys(sh.cells),...ev.spillOf(si).keys()]);
  for(const k of keys) {
    const [r,c]=k.split(',').map(Number);
    if(r<box.r1||r>box.r2||c<box.c1||c>box.c2)continue;
    const v=ev.value(si,r,c);
    if(v!==null&&v!=='')count++;
    if(typeof v==='number'&&Number.isFinite(v)){
      n++;sum+=v;
      mean=mean*((n-1)/n)+v/n;
    }
  }
  return {n,sum,mean,count};
}

// Build the row index once, including displayed array results without scanning
// every occupied cell again for each neighboring row.
export function dataRowSet(sh:Sheet,ev:Evaluator,si:number) {
  const rows=new Set<number>();
  for(const [k,cell] of Object.entries(sh.cells)){
    if(cell.v===undefined&&cell.f===undefined)continue;
    const r=Number(k.split(',')[0]);
    if(r>=0&&r<MAX_ROWS)rows.add(r);
  }
  for(const [k,v] of ev.spillOf(si)){
    if(v===null||v==='')continue;
    const r=Number(k.split(',')[0]);
    if(r>=0&&r<MAX_ROWS)rows.add(r);
  }
  return rows;
}
