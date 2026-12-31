import { colName, parseAddr, type Merge } from './model';

// Quoted sheet names can include spaces, commas and doubled apostrophes.
// Calc also writes semicolons between non-contiguous XLSX areas.
export function readAreas(text:string, sheetName?:string): Merge[] {
  const ref = /(?:\$?('(?:[^']|'')*'|[^'!,;:\s\[\]]+)?[.!])?(\$?[A-Za-z]{1,3}\$?\d+)/y;
  const source = text.trim().replace(/^=/,'').trimStart();
  const result: Merge[] = [];
  let pos=0;
  function next() {
    ref.lastIndex=pos;
    const match=ref.exec(source);
    if (!match) return null;
    pos=ref.lastIndex;
    const name=match[1]?.replace(/^'|'$/g,'').replace(/''/g,"'");
    const prefix=match[0].slice(0,-match[2].length);
    // ODF permits an unqualified local dot; XLSX never permits a bare !.
    if (name === '' || (!name && prefix && prefix !== '.')) return null;
    if (name && (name.includes('[') || name.includes(']') ||
        (sheetName !== undefined && name.toLowerCase() !== sheetName.toLowerCase()))) return null;
    const cell=parseAddr(match[2]);
    return cell ? {...cell,name} : null;
  }
  while (pos<source.length) {
    const start=next();
    let end=start;
    const colon=/^\s*:\s*/.exec(source.slice(pos));
    if (colon) { pos+=colon[0].length; end=next(); }
    // Never broaden a bad or foreign print area to the entire sheet.
    if (!start || !end || (start.name && end.name && start.name.toLowerCase() !== end.name.toLowerCase()) ||
        (pos<source.length && !/[,;\s]/.test(source[pos]))) return [];
    result.push({r1:Math.min(start.r,end.r), c1:Math.min(start.c,end.c),
      r2:Math.max(start.r,end.r), c2:Math.max(start.c,end.c)});
    if (result.length>1024) return [];
    while (pos<source.length && /\s/.test(source[pos])) pos++;
    if (source[pos]===',' || source[pos]===';') {
      pos++;
      while (pos<source.length && /\s/.test(source[pos])) pos++;
      if (pos===source.length) return [];
    }
  }
  return result;
}

export function writeAreas(name:string, areas:Merge[], ods:boolean) {
  // Match the native address limits and the reader's area count limit.
  // A malformed recovered range must not become an invalid or broader print definition.
  if(areas.length>1024||areas.some(a=>!a||![a.r1,a.r2,a.c1,a.c2].every(Number.isSafeInteger)||a.r1<0||a.c1<0||a.r2>=1048576||a.c2>=16384||a.r1>a.r2||a.c1>a.c2))
    throw new RangeError('Nieprawidłowy zakres wydruku.');
  const prefix="'"+name.replace(/'/g,"''")+"'"+(ods?'.':'!');
  const cell=(r:number,c:number)=>'$'+colName(c)+'$'+(r+1);
  return areas.map(a=>prefix+cell(a.r1,a.c1)+':'+(ods?prefix:'')+cell(a.r2,a.c2)).join(ods?' ':',');
}
