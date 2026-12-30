import type { Sheet, Workbook } from './model';
import { mapRefs, parseFormula, sheetPrefix, type Node } from './formula';

/** Copy an entire supported workbook as new tabs, never change source or target.
 * Reject dependencies we cannot faithfully migrate instead of silently pointing
 * them at the destination's unrelated names or external workbook. */
export function copyWorkbookSheets(source:Workbook,target:Workbook):Sheet[]{
  const fail=()=>{throw new Error('Nieobsługiwane zależności w kopiowanym skoroszycie.');};
  if(!source.sheets.length||!source.sheets.some(s=>!s.visibility)||
    source.names?.length||source.chartNames?.length||source.sheets.some(s=>s.foreign?.length))return fail();
  const names=new Map<string,string>(),reserved=new Set(target.sheets.map(s=>s.name.toLowerCase()));
  const sourceNames=new Set<string>();
  for(const s of source.sheets){
    const lower=s.name.toLowerCase();
    if(!s.name||s.name.length>31||/[\\/?*[\]:\u0000-\u001f]/.test(s.name)||/^'|'$/.test(s.name)||/^history$/i.test(s.name)||sourceNames.has(lower))return fail();
    sourceNames.add(lower);
  }
  for(const s of source.sheets){
    const lower=s.name.toLowerCase();
    let candidate=s.name,n=1;
    while(reserved.has(candidate.toLowerCase())||(candidate.toLowerCase()!==lower&&sourceNames.has(candidate.toLowerCase()))){
      const suffix=' ('+(++n)+')';
      candidate=s.name.slice(0,31-suffix.length).replace(/[\uD800-\uDBFF]$/,'')+suffix;
    }
    reserved.add(candidate.toLowerCase());names.set(lower,candidate);
  }
  const check=(node:Node):void=>{
    if((node.t==='ref'||node.t==='range')&&node.sheet!==undefined&&!names.has(node.sheet.toLowerCase()))fail();
    if(node.t==='name')fail(); // workbook names and LET/LAMBDA locals require a separate migration contract
    if(node.t==='fn'){
      if(/^(?:INDIRECT|SHEET|SHEETS|CELL|INFO|GETPIVOTDATA|LET|LAMBDA)$/i.test(node.name))fail();
      node.args.forEach(check);
    }else if(node.t==='bin'){check(node.a);check(node.b);}
    else if(node.t==='un'||node.t==='pct')check(node.a);
  };
  return source.sheets.map(s=>{
    const cloned:Sheet=JSON.parse(JSON.stringify(s));
    cloned.name=names.get(s.name.toLowerCase())!;
    delete cloned.origName;
    for(const cell of Object.values(cloned.cells))if(cell.f!==undefined){
      try{check(parseFormula(cell.f));}catch{return fail();}
      cell.f=mapRefs(cell.f,(sheet,c,r,c2,r2,raw)=>{
        if(sheet===undefined)return raw;
        const renamed=names.get(sheet.toLowerCase());
        if(!renamed)return fail();
        return renamed===sheet?raw:sheetPrefix(renamed)+c+r+(c2?':'+c2+r2:'');
      });
    }
    return cloned;
  });
}
