import type { Workbook } from './model';
import { parseFormula } from './formula';

/** A workbook name must be reachable by the formula parser, not a literal boolean. */
export function validRangeName(name:string):boolean {
  return name.length<=255 && !/^(?:R|C|R\d+C\d+)$/i.test(name) &&
    /^[\p{L}_][\p{L}\p{N}_.]*$/u.test(name) &&
    !/^[A-Za-z]{1,3}\d+$/.test(name) &&
    !/^(?:TRUE|FALSE|PRAWDA|FAŁSZ)$/iu.test(name);
}

/** Match a reference exactly, including doubled apostrophes in quoted sheet names.
 * Use the same address limits as the formula parser, and require a real sheet. */
export function validNamedRange(ref:string, wb:Workbook):boolean {
  if (!/^(?:(?:'(?:[^']|'')+'|[\p{L}_][\p{L}\p{N}_.]*)!)?\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?$/u.test(ref)) return false;
  try {
    const node=parseFormula(ref);
    return (node.t==='ref'||node.t==='range') &&
      (node.sheet===undefined || wb.sheets.some(s=>s.name.toLowerCase()===node.sheet!.toLowerCase()));
  } catch {return false;}
}
