import {parseSeparated} from '../io/delimited';
import {MAX_ROWS,MAX_COLS,key,getCell,type Cell,type Merge,type Sheet} from './model';
import {isErr,type Evaluator} from './formula';

/** A clipboard snapshot can include just the result cells of a spill.
 * Preserve their displayed values unless the formula anchor is also copied,
 * in which case those values must remain derived cells at the new location. */
export function clipboardCells(sh:Sheet,ev:Evaluator,si:number,box:Merge):(Cell|undefined)[][]{
  const {r1,r2,c1,c2}=box,spill=ev.spillOf(si);
  const derived=new Set<string>();
  if(spill.size)for(let r=r1;r<=r2;r++)for(let c=c1;c<=c2;c++){
    const anchor=getCell(sh,r,c);
    if(anchor?.f===undefined)continue;
    const dims=ev.arrayDims(si,r,c);
    if(!dims)continue;
    for(let i=r;i<=Math.min(r2,r+dims[0]-1);i++)for(let j=c;j<=Math.min(c2,c+dims[1]-1);j++)
      if(i!==r||j!==c)derived.add(key(i,j));
  }
  return Array.from({length:r2-r1+1},(_,i)=>Array.from({length:c2-c1+1},(_,j)=>{
    const r=r1+i,c=c1+j,k=key(r,c),cell=getCell(sh,r,c);
    const copy=cell?{...cell,s:cell.s?{...cell.s}:undefined}:undefined;
    if(!spill.has(k)||derived.has(k))return copy;
    const v=spill.get(k);
    if(v===null||v===undefined)return copy;
    if(isErr(v))return {...copy,v:v.code,error:true};
    return {...copy,v};
  }));
}

/** Quote empty single-field rows, so a terminal row is not mistaken for a
 * record terminator by a spreadsheet clipboard parser. */
export function encodeClipboardField(value:string,singleColumn:boolean):string{
  return /["\t\n\r]/.test(value)||(!value&&singleColumn)?'"'+value.replace(/"/g,'""')+'"':value;
}

/** Limit the parser itself rather than first allocating an oversized grid.
 * Quoted line breaks are cell data and must not be normalized away. */
export function parseClipboardTsv(text:string):string[][]{
  if(text.length>10000000)throw new Error('Tekst schowka jest zbyt duży.');
  return parseSeparated(text,'\t',100000,MAX_ROWS,MAX_COLS);
}
