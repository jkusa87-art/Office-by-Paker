import { MAX_ROWS, MAX_COLS, type Sheet, type Merge } from './model';
import type { Evaluator } from './formula';

// Walk occupied cells rather than truncating the selection or scanning its entire area.
export function selectionStats(sh:Sheet,ev:Evaluator,si:number,box:Merge) {
  let n=0,scale=0,total=0,correction=0,count=0;
  const visit=(r:number,c:number)=>{
    const v=ev.value(si,r,c);
    // COUNT(A) semantics: a formula returning an empty string is still a value.
    if(v!==null)count++;
    if(typeof v==='number'&&Number.isFinite(v)){
      n++;
      const abs=Math.abs(v);
      if(abs>scale){
        const factor=scale/abs;total*=factor;correction*=factor;scale=abs;
      }
      if(scale){
        const x=v/scale,next=total+x;
        correction+=Math.abs(total)>=Math.abs(x)?(total-next)+x:(x-next)+total;
        total=next;
      }
    }
  };
  if((box.r2-box.r1+1)*(box.c2-box.c1+1)<=1024){
    for(let r=box.r1;r<=box.r2;r++)for(let c=box.c1;c<=box.c2;c++)visit(r,c);
  }else{
    const keys=new Set([...Object.keys(sh.cells),...ev.spillOf(si).keys()]);
    for(const k of keys){
      const [r,c]=k.split(',').map(Number);
      // Match the canonical cell lookup used by the dense path; malformed
      // aliases in a recovered draft must not count the same cell twice.
      if(Number.isSafeInteger(r)&&Number.isSafeInteger(c)&&k===r+','+c&&r>=box.r1&&r<=box.r2&&c>=box.c1&&c<=box.c2)visit(r,c);
    }
  }
  const normalized=total+correction;
  return {n,sum:normalized*scale,mean:n?normalized/n*scale:0,count};
}

// Build the row index once, including displayed array results without scanning
// every occupied cell again for each neighboring row.
export function dataRowSet(sh:Sheet,ev:Evaluator,si:number) {
  const rows=new Set<number>();
  const add=(k:string)=>{
    const [r,c]=k.split(',').map(Number);
    if(Number.isSafeInteger(r)&&Number.isSafeInteger(c)&&k===r+','+c&&
       r>=0&&r<MAX_ROWS&&c>=0&&c<MAX_COLS) rows.add(r);
  };
  for(const [k,cell] of Object.entries(sh.cells)){
    // A literal empty string is a blank row, but a formula still occupies its cell.
    if((cell.v===undefined||cell.v==='')&&cell.f===undefined)continue;
    add(k);
  }
  for(const [k,v] of ev.spillOf(si)){
    if(v===null||v==='')continue;
    add(k);
  }
  return rows;
}
