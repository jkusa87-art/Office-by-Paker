import { colName, parseAddr, type Merge } from './model';

// Quoted sheet names can include spaces, commas and doubled apostrophes.
// Calc also writes semicolons between non-contiguous XLSX areas.
export function readAreas(text:string): Merge[] {
  const ref = /(?:\$?(?:'(?:[^']|'')*'|[^'!.,;:\s]+)?[.!])?(\$?[A-Za-z]{1,3}\$?\d+)/y;
  const source = text.trim().replace(/^=/,'');
  const result: Merge[] = [];
  let pos=0;
  function next() {
    ref.lastIndex=pos;
    const match=ref.exec(source);
    if (!match) return null;
    pos=ref.lastIndex;
    return parseAddr(match[1]);
  }
  while (pos<source.length) {
    const start=next();
    let end=start;
    if (source[pos]===':') { pos++; end=next(); }
    // Never broaden a bad print area to the entire sheet.
    if (!start || !end || (pos<source.length && !/[,;\s]/.test(source[pos]))) return [];
    result.push({r1:Math.min(start.r,end.r), c1:Math.min(start.c,end.c),
      r2:Math.max(start.r,end.r), c2:Math.max(start.c,end.c)});
    while (pos<source.length && /[,;\s]/.test(source[pos])) pos++;
  }
  return result;
}

export function writeAreas(name:string, areas:Merge[], ods:boolean) {
  const prefix="'"+name.replace(/'/g,"''")+"'"+(ods?'.':'!');
  const cell=(r:number,c:number)=>'$'+colName(c)+'$'+(r+1);
  return areas.map(a=>prefix+cell(a.r1,a.c1)+':'+(ods?prefix:'')+cell(a.r2,a.c2)).join(ods?' ':',');
}
