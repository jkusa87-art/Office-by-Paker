import { MAX_ROWS, MAX_COLS, Cell, Sheet, getCell, newSheet, setCell } from './model';

export interface MergePart { name: string; sheet: Sheet }

const headerKey = (text: string) => text.normalize('NFC').trim().replace(/\s+/g, ' ').toLowerCase();
const hasData = (cell: Cell | null | undefined) => !!cell && (cell.f !== undefined || (cell.v !== undefined && cell.v !== '') || !!cell.note);
const validDimension = (n: unknown): n is number => typeof n === 'number' && Number.isFinite(n) && n > 0 && n <= 1000000;

/** Append sparse rows in source order. The nth occurrence of a heading matches
 * the nth occurrence in each file, even when other columns have moved. */
export function mergeSheets(parts: MergePart[], name = 'Scalone'): Sheet {
  const out = newSheet(name);
  const columns = new Map<string, number>();
  const labels = new Set(['plik']);
  const suffix = new Map<string, number>();
  setCell(out, 0, 0, { v: 'Plik', s: { b: true } });
  let targetRow = 0;
  for (const { name: source, sheet } of parts) {
    // Style-only trailing columns do not form part of the imported data table.
    // Keep their formatting only when they fall within the actual data width.
    let cols = 0;
    for (const [address, cell] of Object.entries(sheet.cells)) {
      if (!hasData(cell)) continue;
      const [r,c] = address.split(',').map(Number);
      if (!Number.isInteger(r) || !Number.isInteger(c) || r < 0 || c < 0 ||
          r >= 1048576 || c >= 16384 || address !== `${r},${c}`)
        throw new Error('Niepoprawny adres komórki w arkuszu źródłowym.');
      cols = Math.max(cols,c+1);
    }
    if (!cols) continue;
    if (cols >= MAX_COLS) throw new Error('Brak miejsca na kolumnę z nazwą pliku.');
    const occurrences = new Map<string, number>();
    const mapping: number[] = [];
    for (let c = 0; c < cols; c++) {
      const header = getCell(sheet, 0, c);
      const text = (header?.f ? '=' + header.f : String(header?.v ?? '')).trim();
      const label = text || 'Kolumna ' + (c + 1);
      const key = headerKey(label);
      const occurrence = (occurrences.get(key) ?? 0) + 1;
      if (text) occurrences.set(key, occurrence);
      // A generated heading must not overwrite an actual column named "Kolumna 2".
      const id = text ? occurrence + ':' + key : 'blank:' + c;
      let target = columns.get(id);
      if (target === undefined) {
        target = columns.size + 1;
        if (target >= MAX_COLS) throw new Error(`Scalony arkusz przekracza limit ${MAX_COLS} kolumn edytora.`);
        columns.set(id, target);
        let unique = label;
        let next = suffix.get(key) ?? 2;
        while (labels.has(headerKey(unique))) unique = label + ' (' + next++ + ')';
        suffix.set(key, next);
        labels.add(headerKey(unique));
        setCell(out, 0, target, { v: unique, s: { ...header?.s, b: true }, note: header?.note });
      }
      mapping[c] = target;
      const width = sheet.colW[c];
      if (validDimension(width)) out.colW[target] = Math.max(out.colW[target] ?? 0, width);
    }

    const rows = new Map<number, [number, Cell][]>();
    for (const [address, cell] of Object.entries(sheet.cells)) {
      if (!cell) continue; // recovered sparse empty slot, not an actual cell
      const [r, c] = address.split(',').map(Number);
      if (!Number.isInteger(r) || !Number.isInteger(c) || r <= 0 || c < 0 ||
          r >= 1048576 || c >= 16384 || address !== `${r},${c}` || mapping[c] === undefined) continue;
      let row = rows.get(r);
      if (!row) rows.set(r, row = []);
      row.push([mapping[c], cell]);
    }
    for (const r of [...rows.keys()].sort((a, b) => a - b)) {
      const cells = rows.get(r)!;
      if (!cells.some(([, cell]) => hasData(cell))) continue;
      if (++targetRow >= MAX_ROWS) throw new Error(`Scalony arkusz przekracza limit ${MAX_ROWS} wierszy edytora.`);
      setCell(out, targetRow, 0, { v: source });
      const height = sheet.rowH?.[r];
      if (validDimension(height)) (out.rowH ??= {})[targetRow] = height;
      for (const [c, cell] of cells) {
        // Keep formulas literal: references would point at unrelated cells after reordering.
        const copy: Cell = { ...cell };
        if (cell.s) copy.s = { ...cell.s };
        if (cell.f !== undefined) { copy.v = '=' + cell.f; delete copy.f; delete copy.error; }
        setCell(out, targetRow, c, copy);
      }
    }
  }
  return out;
}
