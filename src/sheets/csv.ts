import { Sheet, newSheet, parseInput, key } from './model';
import { Evaluator } from './formula';
import { formatValue } from './format';
import { Workbook } from './model';

export function parseCsv(text: string): string[][] {
  text = text.replace(/^﻿/, '');
  // Count separators only outside quoted fields, including multiline headings.
  const directive = /^"?sep=([,;\t])"?(?:\r\n?|\n)/i.exec(text);
  if (directive) text = text.slice(directive[0].length);
  let delim = directive?.[1] ?? ',';
  if (!directive) {
    const counts = new Map([['\t', 0], [';', 0], [',', 0]]);
    // Skip blank lines for detection only, preserving their sheet positions.
    const sample = text.replace(/^(?:[ ]*(?:\r\n?|\n))+/, '');
    let quoted = false, offset = 0, decimalCommas = 0, hasDecimal = false;
    for (const ch of sample) {
      const pos = offset;
      offset += ch.length;
      if (ch === '"') quoted = !quoted;
      if (quoted) continue;
      if (ch === '\n' || ch === '\r') break;
      // In headerless Polish data, each amount may contain a decimal comma.
      if (ch === ';') hasDecimal = false;
      if (ch === ',' && !hasDecimal && /[0-9]/.test(sample[pos - 1]) && /[0-9]/.test(sample[offset])) {
        decimalCommas++;
        hasDecimal = true;
      }
      if (counts.has(ch)) counts.set(ch, counts.get(ch)! + 1);
    }
    if (counts.get('\t')) delim = '\t';
    else if (counts.get(';') && (counts.get(';')! >= counts.get(',')! || decimalCommas === counts.get(',')!)) delim = ';';
  }
  const rows: string[][] = [];
  let row: string[] = [], field = '', q = false;
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (q) {
      if (ch === '"') { if (text[i + 1] === '"') { field += '"'; i++; } else q = false; } else field += ch;
    } else if (ch === '"') q = true;
    else if (ch === delim) { row.push(field); field = ''; }
    else if (ch === '\n' || ch === '\r') { if (ch === '\r' && text[i + 1] === '\n') i++; row.push(field); rows.push(row); row = []; field = ''; }
    else field += ch;
  }
  if (field !== '' || row.length || text.endsWith('"')) { row.push(field); rows.push(row); }
  return rows;
}

export function importCsv(text: string, name = 'Arkusz1'): Sheet {
  const sh = newSheet(name);
  parseCsv(text).forEach((row, r) => row.forEach((val, c) => {
    if (val === '') return;
    const cell = val.startsWith('=') ? { v: val } : parseInput(val);
    if (cell) sh.cells[key(r, c)] = cell;
  }));
  return sh;
}

export function exportCsv(wb: Workbook, si = 0, delim = ';'): string {
  const sh = wb.sheets[si];
  const ev = new Evaluator(wb);
  let maxR = -1, maxC = -1;
  for (const k of Object.keys(sh.cells)) { const [r, c] = k.split(',').map(Number); maxR = Math.max(maxR, r); maxC = Math.max(maxC, c); }
  const lines: string[] = [];
  for (let r = 0; r <= maxR; r++) {
    const f: string[] = [];
    for (let c = 0; c <= maxC; c++) {
      const cell = sh.cells[key(r, c)];
      let s = cell ? formatValue(ev.value(si, r, c), cell.s?.fmt) : '';
      if (new RegExp(`["${delim}\\n\\r]`).test(s)) s = '"' + s.replace(/"/g, '""') + '"';
      f.push(s);
    }
    lines.push(f.join(delim));
  }
  return '﻿' + lines.join('\r\n');
}
