import type { Sheet } from './model';

function axis(size:number, limit:number, custom:Record<number,number> = {}, hidden:Record<number,boolean> = {}) {
  const width = (i:number) => hidden[i] ? 0 : custom[i] ?? size;
  // Skip uniform stretches, including cells far beyond the visible editor grid.
  function offset(index:number) {
    const end = Number.isFinite(index) ? Math.min(limit, Math.max(0,index)) : 0;
    if (end < 256) {
      let sum = 0;
      for (let i=0; i<end; i++) sum+=width(i);
      return sum;
    }
    let pos = end * size;
    for (const k of Object.keys(custom)) if (+k < end && !hidden[+k]) pos += custom[+k] - size;
    for (const k of Object.keys(hidden)) if (+k < end && hidden[+k]) pos -= size;
    return pos;
  }
  function locate(px:number) {
    const target = Math.max(0,px);
    let i=0, pos=0;
    const changes = new Set([...Object.keys(custom), ...Object.keys(hidden)]);
    for (const k of Array.from(changes, Number).sort((a,b)=>a-b)) {
      if (k >= limit || k < i || !Number.isInteger(k)) continue;
      const start = pos + (k-i)*size;
      if (target < start) break;
      const end = start + width(k);
      if (target < end) return {index:k,delta:target-start};
      i=k+1; pos=end;
    }
    const index=Math.min(limit-1,i+Math.floor((target-pos)/size));
    return {index,delta:Math.max(0,target-pos-(index-i)*size)};
  }
  return {offset,locate};
}
export const columns = (sh:Sheet) => axis(96,16384,sh.colW,sh.hiddenCols);
export const rows = (sh:Sheet) => axis(24,1048576,sh.rowH,sh.hidden);
