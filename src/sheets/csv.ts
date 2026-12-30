import { Sheet, newSheet, parseInput, key, MAX_ROWS, MAX_COLS } from './model';
import { Evaluator } from './formula';
import { formatValue } from './format';
import { Workbook } from './model';

import { parseCsv, parseSeparated } from '../io/delimited';
export { parseCsv, parseSeparated };

export function importCsv(text: string, name = 'Arkusz1', tsv = false): Sheet {
  const sh = newSheet(name);
  const rows = tsv ? parseSeparated(text.replace(/^\uFEFF/, ''), '\t', Infinity, MAX_ROWS, MAX_COLS) : parseCsv(text, Infinity, MAX_ROWS, MAX_COLS);
  if (rows.length > MAX_ROWS || rows.some(row => row.length > MAX_COLS))
    throw new Error(`CSV/TSV przekracza zakres edytora (${MAX_ROWS} wierszy, ${MAX_COLS} kolumn).`);
  rows.forEach((row, r) => row.forEach((val, c) => {
    if (val === '') return;
    // Identifiers and padded fields must survive numeric coercion and IEEE rounding.
    const literal = /^[=']/.test(val) || val !== val.trim() || /^[+-]?(?:0\d+|\d{16,})$/.test(val);
    const grouped = /^[+-]?[1-9]\d{0,2}(?:[ \u00a0\u202f]\d{3})+(?:[,.]\d+)?$/.test(val);
    const ungrouped = grouped ? val.replace(/[ \u00a0\u202f]/g, '') : val;
    const longGroupedInteger = grouped && /^[+-]?\d{16,}$/.test(ungrouped);
    const cell = literal || longGroupedInteger ? { v: val } : parseInput(ungrouped);
    if (cell) sh.cells[key(r, c)] = cell;
  }));
  return sh;
}

export function exportCsv(wb: Workbook, si = 0, delim = ';'): string {
  const sh = wb.sheets[si];
  const ev = new Evaluator(wb);
  let maxR = -1, maxC = -1;
  const extend=(k:string)=>{
    const [r,c]=k.split(',').map(Number);
    if(!Number.isSafeInteger(r)||!Number.isSafeInteger(c)||r<0||r>=MAX_ROWS||c<0||c>=MAX_COLS||k!==key(r,c))
      throw new Error('Niepoprawny adres komórki podczas eksportu CSV/TSV.');
    maxR=Math.max(maxR,r);maxC=Math.max(maxC,c);
  };
  for(const [k,cell] of Object.entries(sh.cells))if(cell.v!==undefined||cell.f!==undefined)extend(k);
  const spill = ev.spillOf(si);
  for(const k of spill.keys())extend(k);
  // Delimited formats cannot encode sparse ranges; reject oversized dense output
  // before allocating rows, rather than hanging or silently truncating data.
  if ((maxR + 1) * (maxC + 1) > 5000000) throw new Error('Za duży zakres eksportu CSV/TSV. Użyj XLSX lub ODS.');
  const lines: string[] = [];
  for (let r = 0; r <= maxR; r++) {
    const f: string[] = [];
    for (let c = 0; c <= maxC; c++) {
      const cell = sh.cells[key(r, c)];
      const k = key(r, c);
      const v = spill.has(k) ? spill.get(k) ?? null : cell ? ev.value(si,r,c) : null;
      const fmt = cell?.s?.fmt;
      let s: string;
      if(typeof v==='number'&&Number.isFinite(v)&&(!fmt||/^general$/i.test(fmt))){
        // General display intentionally rounds for the grid. A delimited
        // interchange file must retain the actual numeric value instead.
        const raw=String(v);
        // Long digit-only fields are deliberately imported as identifiers;
        // use an exponent for genuine numeric values past that threshold.
        s=(/^[+-]?\d{16,}$/.test(raw)?v.toExponential():raw).replace('.',',');
      }else s=formatValue(v,fmt);
      if (s.includes(delim) || ((r === 0 || maxC === 0) && /[,;\t]/.test(s)) || /["\n\r]/.test(s) || s.trim() !== s || (!s && maxC === 0)) s = '"' + s.replace(/"/g, '""') + '"';
      f.push(s);
    }
    lines.push(f.join(delim));
  }
  // A real first cell named sep=... must not be mistaken for Excel's directive.
  // An explicit delimiter directive protects that cell without changing its text.
  const directiveLike = /^(?:"sep=[,;|\t]"|sep=[,;|\t])$/i.test(lines[0] ?? '');
  const directive = lines.length && (delim === '|' || (directiveLike && (delim === ';' || delim === ',')))
    ? `sep=${delim}\r\n` : '';
  return '﻿' + directive + lines.join('\r\n');
}
