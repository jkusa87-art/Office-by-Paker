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
