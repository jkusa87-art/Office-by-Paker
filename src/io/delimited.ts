export function parseCsv(text: string, maxCells=Infinity, maxRows=Infinity, maxCols=Infinity): string[][] {
  text = text.replace(/^﻿/, '');
  // Count separators only outside quoted fields, including multiline headings.
  const directive = /^(?:"sep=([,;|\t])"|sep=([,;|\t]))(?:\r\n?|\n)/i.exec(text);
  if (directive) text = text.slice(directive[0].length);
  let delim = directive?.[1] ?? directive?.[2] ?? ',';
  if (!directive) {
    const counts = new Map([['\t', 0], [';', 0], [',', 0]]);
    // A report may begin with a single-cell title or a quoted multiline title.
    // Find the first logical record that actually contains a separator.
    const sample = text;
    let quoted = false, offset = 0, recordStart = 0, decimalCommas = 0, hasDecimal = false;
    for (const ch of sample) {
      const pos = offset;
      offset += ch.length;
      if (ch === '"' && (quoted || pos === recordStart || counts.has(sample[pos-1]) || sample[pos-1] === '"')) quoted = !quoted;
      if (quoted) continue;
      if (ch === '\n' || ch === '\r') {
        if ([...counts.values()].some(n => n > 0)) break;
        recordStart = offset;
        decimalCommas = 0;
        hasDecimal = false;
        continue;
      }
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
  return parseSeparated(text, delim,maxCells,maxRows,maxCols);
}

export function parseSeparated(text: string, delim: string, maxCells=Infinity, maxRows=Infinity, maxCols=Infinity): string[][] {
  const rows: string[][] = [];
  let row: string[] = [], field = '', q = false, closedQuote = false;
  let count=0;
  const pushField=()=>{
    if(row.length>=maxCols || rows.length>=maxRows)throw new Error('CSV/TSV przekracza zakres edytora.');
    if(++count>maxCells)throw new Error('Dane CSV/TSV przekraczają limit liczby pól.');row.push(field);
  };
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (q) {
      if (ch === '"') { if (text[i + 1] === '"') { field += '"'; i++; } else { q = false; closedQuote = true; } } else field += ch;
    } else if (ch === delim) { pushField(); field = ''; closedQuote = false; }
    else if (ch === '\n' || ch === '\r') { if (ch === '\r' && text[i + 1] === '\n') i++; pushField(); rows.push(row); row = []; field = ''; closedQuote = false; }
    else if (closedQuote) throw new Error('Niepoprawny znak po zamknięciu pola CSV/TSV.');
    else if (ch === '"' && field === '') q = true;
    else field += ch;
  }
  if (q) throw new Error('Niezamknięte pole w cudzysłowie w pliku CSV/TSV.');
  if (field !== '' || row.length || text.endsWith('"')) { pushField(); rows.push(row); }
  return rows;
}
