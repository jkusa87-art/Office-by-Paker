import type { Sheet } from './model';

function axis(size:number, limit:number, custom:Record<number,number> = {}, hidden:Record<number,boolean> = {}) {
  const valid = (i:number) => Number.isInteger(i) && i >= 0 && i < limit;
  // Sparse object keys must be canonical decimal indices. Otherwise aliases
  // like "0256" can count the same custom/hidden cell twice in the fast path.
  const validKey=(k:string)=>valid(Number(k))&&String(Number(k))===k;
  const dimension = (i:number) => {
    const n = custom[i];
    return Number.isFinite(n) && n > 0 && n <= 1000000 ? n : size;
  };
  const width = (i:number) => hidden[i] ? 0 : dimension(i);
  // Skip uniform stretches, including cells far beyond the visible editor grid.
  function offset(index:number) {
    const end = Number.isFinite(index) ? Math.min(limit, Math.max(0,Math.floor(index))) : 0;
    if (end < 256) {
      let sum = 0;
      for (let i=0; i<end; i++) sum+=width(i);
      return sum;
    }
    let pos = end * size;
    for (const k of Object.keys(custom)) if (validKey(k) && +k < end && !hidden[+k]) pos += dimension(+k) - size;
    for (const k of Object.keys(hidden)) if (validKey(k) && +k < end && hidden[+k]) pos -= size;
    return pos;
  }
  function locate(px:number) {
    const target = Number.isFinite(px) ? Math.max(0,px) : 0;
    const total = offset(limit);
    if (target >= total) {
      let last = limit - 1;
      while (last >= 0 && hidden[last]) last--;
      return last < 0 ? {index:0,delta:0} : {index:last,delta:width(last)};
    }
    let i=0, pos=0;
    const changes = new Set([...Object.keys(custom), ...Object.keys(hidden)].filter(validKey));
    for (const k of Array.from(changes, Number).sort((a,b)=>a-b)) {
      if (k >= limit || k < i || !Number.isInteger(k)) continue;
      const start = pos + (k-i)*size;
      if (target < start) break;
      const end = start + width(k);
      if (target < end) return {index:k,delta:target-start};
      i=k+1; pos=end;
    }
    const index=Math.max(0,Math.min(limit-1,i+Math.floor((target-pos)/size)));
    return {index,delta:Math.max(0,target-pos-(index-i)*size)};
  }
  return {offset,locate};
}
export const columns = (sh:Sheet) => axis(96,16384,sh.colW,sh.hiddenCols);
export const rows = (sh:Sheet) => axis(24,1048576,sh.rowH,sh.hidden);
