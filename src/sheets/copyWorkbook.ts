import type { Sheet, Workbook } from './model';
import { mapRefs, parseFormula, sheetPrefix, type Node } from './formula';

/** Copy an entire supported workbook as new tabs, never change source or target.
 * Reject dependencies we cannot faithfully migrate instead of silently pointing
 * them at the destination's unrelated names or external workbook. */
export function copyWorkbookSheets(source:Workbook,target:Workbook,selected?:readonly number[]):Sheet[]{
  const fail=()=>{throw new Error('Nieobsługiwane zależności w kopiowanym skoroszycie.');};
  if(!source.sheets.length||source.chartNames?.length||(selected===undefined&&source.names?.length))return fail();
  if(selected!==undefined&&(!selected.length||new Set(selected).size!==selected.length||
    selected.some(i=>!Number.isSafeInteger(i)||i<0||i>=source.sheets.length)))return fail();
  const chosen=selected===undefined?source.sheets:source.sheets.filter((_,i)=>selected.includes(i));
  // A selected-tab copy does not copy workbook-level names. Permit simple
  // explicit names on unselected tabs only; names on selected tabs, implicit
  // names and computed definitions still require actual name migration.
  if(source.names?.length){
    const unselected=new Set(source.sheets.filter(sh=>!chosen.includes(sh)).map(sh=>sh.name.toLowerCase()));
    for(const name of source.names){
      try{
        const node=parseFormula(name.ref);
        if((node.t!=='ref'&&node.t!=='range')||node.sheet===undefined||!unselected.has(node.sheet.toLowerCase()))return fail();
      }catch{return fail();}
    }
  }
  // An explicit hidden-only selection is safe if a visible destination tab
  // remains. Keep the existing whole-workbook rejection for malformed inputs.
  if((!chosen.some(s=>!s.visibility)&&(selected===undefined||!target.sheets.some(s=>!s.visibility)))||
    chosen.some(s=>s.foreign?.length||s.tables?.length))return fail();
  const names=new Map<string,string>(),reserved=new Set(target.sheets.map(s=>s.name.toLowerCase()));
  const sourceNames=new Set<string>();
  for(const s of source.sheets){
    const lower=s.name.toLowerCase();
    if(!s.name||s.name.length>31||/[\\/?*[\]:\u0000-\u001f]/.test(s.name)||/^'|'$/.test(s.name)||/^history$/i.test(s.name)||sourceNames.has(lower))return fail();
    sourceNames.add(lower);
  }
  for(const s of chosen){
    const lower=s.name.toLowerCase();
    let candidate=s.name,n=1;
    while(reserved.has(candidate.toLowerCase())||(candidate.toLowerCase()!==lower&&sourceNames.has(candidate.toLowerCase()))){
      const suffix=' ('+(++n)+')';
      candidate=s.name.slice(0,31-suffix.length).replace(/[\uD800-\uDBFF]$/,'')+suffix;
    }
    reserved.add(candidate.toLowerCase());names.set(lower,candidate);
  }
  const check=(node:Node,locals:ReadonlySet<string>=new Set()):void=>{
    if((node.t==='ref'||node.t==='range')&&node.sheet!==undefined&&!names.has(node.sheet.toLowerCase()))fail();
    // Only statically bound local names are safe. A free name may resolve
    // differently in the destination workbook, so keep rejecting it.
    if(node.t==='name'&&!locals.has(node.name.toLowerCase()))fail();
    if(node.t==='fn'){
      if(/^(?:INDIRECT|SHEET|SHEETS|CELL|INFO|GETPIVOTDATA)$/i.test(node.name))fail();
      if(node.name==='LET'){
        if(node.args.length<3||node.args.length%2===0)fail();
        const scope=new Set(locals);
        for(let i=0;i<node.args.length-1;i+=2){
          const binding=node.args[i];
          if(binding.t!=='name')return fail();
          // A binding's value can see earlier bindings, not itself.
          check(node.args[i+1],scope);scope.add(binding.name.toLowerCase());
        }
        check(node.args[node.args.length-1],scope);return;
      }
      if(node.name==='LAMBDA'){
        if(!node.args.length)fail();
        const scope=new Set(locals),params=new Set<string>();
        for(const param of node.args.slice(0,-1)){
          if(param.t!=='name')return fail();
          const name=param.name.toLowerCase();
          if(params.has(name))fail();
          params.add(name);scope.add(name);
        }
        check(node.args[node.args.length-1],scope);return;
      }
      node.args.forEach(arg=>check(arg,locals));
    }else if(node.t==='bin'){check(node.a,locals);check(node.b,locals);}
    else if(node.t==='un'||node.t==='pct')check(node.a,locals);
  };
  return chosen.map(s=>{
    const cloned:Sheet=JSON.parse(JSON.stringify(s));
    cloned.name=names.get(s.name.toLowerCase())!;
    delete cloned.origName;
    // Zapis z pliku źródłowego odwołuje się do jego stylów, tabel i motywu – kopia zostaje przy zwykłych danych.
    delete cloned.pivots;delete cloned.slicers;delete cloned.tabId;delete cloned.cf14;for(const ch of cloned.charts??[]){delete ch.src;delete ch.srcKey;}
    for(const c of Object.values(cloned.cells))if(c.s)delete c.s.raw;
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
