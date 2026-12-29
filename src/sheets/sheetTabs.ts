import type { Sheet } from './model';

/** Next/previous visible sheet in workbook order, with no wrap. */
export function adjacentVisibleSheetIndex(sheets:readonly Pick<Sheet,'visibility'>[], from:number, step:-1|1):number {
  if(!Number.isInteger(from)||from<0||from>=sheets.length)return -1;
  for(let i=from+step;i>=0&&i<sheets.length;i+=step)if(!sheets[i].visibility)return i;
  return -1;
}

/** Preserve a visible current index, or prefer its nearest usable neighbor. */
export function nearestVisibleSheetIndex(sheets:readonly Pick<Sheet,'visibility'>[], preferred:number):number {
  if(!sheets.length)return 0;
  const start=Math.min(sheets.length-1,Math.max(0,Number.isFinite(preferred)?Math.trunc(preferred):0));
  for(let d=0;d<sheets.length;d++){
    const left=start-d,right=start+d;
    if(left>=0&&!sheets[left].visibility)return left;
    if(right!==left&&right<sheets.length&&!sheets[right].visibility)return right;
  }
  return 0;
}
