/**
 * Sparse geometry for sheet rows/columns.
 * Store only exceptions to the normal pitch. Positions and hit tests do not
 * allocate an array proportional to the whole virtual canvas.
 */
import {rowHiddenMap,type Sheet} from './model';

type Sizes = Record<number, number> | undefined;
type Hidden = Record<number, boolean> | undefined;
type Preview = { index: number; size: number } | undefined;

export function sparseAxis(defaultSize:number, limit:number, sizes:Sizes, hidden:Hidden, preview:Preview=undefined) {
  if(!Number.isFinite(defaultSize)||defaultSize<=0||!Number.isSafeInteger(limit)||limit<1)throw new RangeError('Nieprawidłowa geometria osi.');
  const validIndex=(i:number)=>Number.isSafeInteger(i)&&i>=0&&i<limit;
  const entries = new Map<number,number>();
  for(const [key,value] of Object.entries(sizes??{})){
    const index=Number(key);
    if(validIndex(index)&&key===String(index)&&Number.isFinite(value)&&value>0&&value<=1000000&&value!==defaultSize)entries.set(index,value);
  }
  if(preview&&validIndex(preview.index)&&Number.isFinite(preview.size)&&preview.size>0&&preview.size<=1000000){
    if(preview.size===defaultSize)entries.delete(preview.index);else entries.set(preview.index,preview.size);
  }
  for(const [key,value] of Object.entries(hidden??{})){
    const index=Number(key);
    if(validIndex(index)&&key===String(index)&&value===true)entries.set(index,0);
  }
  const indices=Array.from(entries.keys()).sort((a,b)=>a-b);
  const deviations=new Array<number>(indices.length+1);deviations[0]=0;
  for(let i=0;i<indices.length;i++)deviations[i+1]=deviations[i]+entries.get(indices[i])!-defaultSize;
  function offset(index:number):number{
    index=Number.isFinite(index)?Math.max(0,Math.min(limit,Math.trunc(index))):0;
    let lo=0,hi=indices.length;
    while(lo<hi){const mid=Math.floor((lo+hi)/2);if(indices[mid]<index)lo=mid+1;else hi=mid;}
    return index*defaultSize+deviations[lo];
  }
  function size(index:number):number{
    return validIndex(index)?entries.get(index)??defaultSize:0;
  }
  function at(position:number):number{
    // At a shared boundary choose the first visible cell beyond a hidden run.
    if(!Number.isFinite(position)||position<0)position=0;
    if(position>=offset(limit))return limit;
    let lo=0,hi=limit;
    while(lo<hi){const mid=Math.floor((lo+hi+1)/2);if(offset(mid)<=position)lo=mid;else hi=mid-1;}
    return lo;
  }
  function locate(position:number):{index:number;delta:number}{
    const target=Number.isFinite(position)?Math.max(0,position):0;
    const total=offset(limit);
    if(total<=0)return {index:0,delta:0};
    if(target>=total){
      // First boundary at the total extent, so trailing hidden cells are skipped.
      let lo=1,hi=limit;
      while(lo<hi){const mid=Math.floor((lo+hi)/2);if(offset(mid)>=total)hi=mid;else lo=mid+1;}
      const index=lo-1;return {index,delta:size(index)};
    }
    const index=at(target);
    return {index,delta:Math.max(0,target-offset(index))};
  }
  const signature=JSON.stringify(indices.map(index=>[index,entries.get(index)]));
  return {offset,size,at,locate,limit,signature,exceptionCount:indices.length};
}

export const columns=(sh:Sheet)=>sparseAxis(96,16384,sh.colW,sh.hiddenCols);
export const rows=(sh:Sheet)=>sparseAxis(24,1048576,sh.rowH,rowHiddenMap(sh));
