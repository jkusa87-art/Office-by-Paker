import { Sheet, newSheet, parseInput, key } from './model';
import { Evaluator } from './formula';
import { formatValue } from './format';
import { Workbook } from './model';

export function parseCsv(text: string): string[][] {
  text = text.replace(/^﻿/, '');
  // Count separators only outside quoted fields, including multiline headings.
  const directive = /^(?:"sep=([,;|\t])"|sep=([,;|\t]))(?:\r\n?|\n)/i.exec(text);
  if (directive) text = text.slice(directive[0].length);
  let delim = directive?.[1] ?? directive?.[2] ?? ',';
  if (!directive) {
    const counts = new Map([['\t', 0], [';', 0], [',', 0]]);
    // Skip blank lines for detection only, preserving their sheet positions.
    const sample = text.replace(/^(?:[ ]*(?:\r\n?|\n))+/, '');
    let quoted = false, offset = 0, decimalCommas = 0, hasDecimal = false;
    for (const ch of sample) {
      const pos = offset;
      offset += ch.length;
      if (ch === '"' && (quoted || pos === 0 || counts.has(sample[pos-1]) || sample[pos-1] === '"')) quoted = !quoted;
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
  return parseSeparated(text, delim);
}

export function parseSeparated(text: string, delim: string): string[][] {
  const rows: string[][] = [];
  let row: string[] = [], field = '', q = false;
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (q) {
      if (ch === '"') { if (text[i + 1] === '"') { field += '"'; i++; } else q = false; } else field += ch;
    } else if (ch === '"' && field === '') q = true;
    else if (ch === delim) { row.push(field); field = ''; }
    else if (ch === '\n' || ch === '\r') { if (ch === '\r' && text[i + 1] === '\n') i++; row.push(field); rows.push(row); row = []; field = ''; }
    else field += ch;
  }
  if (field !== '' || row.length || text.endsWith('"')) { row.push(field); rows.push(row); }
  return rows;
}

export function importCsv(text: string, name = 'Arkusz1', tsv = false): Sheet {
  const sh = newSheet(name);
  (tsv ? parseSeparated(text.replace(/^\uFEFF/, ''), '\t') : parseCsv(text)).forEach((row, r) => row.forEach((val, c) => {
    if (val === '') return;
    // Identifiers and padded fields must survive numeric coercion and IEEE rounding.
    const literal = val.startsWith('=') || val !== val.trim() || /^[+-]?(?:0\d+|\d{16,})$/.test(val);
    const grouped = /^[+-]?[1-9]\d{0,2}(?:[ \u00a0\u202f]\d{3})+[,.]\d+$/.test(val);
    const cell = literal ? { v: val } : parseInput(grouped ? val.replace(/[ \u00a0\u202f]/g, '') : val);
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
      if (s.includes(delim) || ((r === 0 || maxC === 0) && /[,;\t]/.test(s)) || /["\n\r]/.test(s) || s.trim() !== s || (!s && maxC === 0)) s = '"' + s.replace(/"/g, '""') + '"';
      f.push(s);
    }
    lines.push(f.join(delim));
  }
  return '﻿' + (delim === '|' && lines.length ? 'sep=|\r\n' : '') + lines.join('\r\n');
}
