import { Sheet, getCell, newSheet, setCell, usedRange } from './model';

export interface MergePart { name: string; sheet: Sheet }

const txt = (sh: Sheet, r: number, c: number) => { const x = getCell(sh, r, c); return x?.f ? `=${x.f}` : x?.v === undefined ? '' : String(x.v); };

/**
 * Skleja arkusze jeden pod drugim. Nagłówek (pierwszy wiersz) bierzemy z pierwszego pliku;
 * w kolejnych plikach kolumny dopasowujemy po nazwie nagłówka (brakujące dopisujemy na końcu).
 * Pierwsza kolumna „Plik" mówi, skąd pochodzi wiersz.
 */
export function mergeSheets(parts: MergePart[], name = 'Scalone'): Sheet {
  const out = newSheet(name);
  const headers: string[] = ['Plik'];
  const colOf = new Map<string, number>();
  const rows: string[][] = [];
  for (const p of parts) {
    const u = usedRange(p.sheet);
    if (!u.rows || !u.cols) continue;
    const map: number[] = [];
    for (let c = 0; c < u.cols; c++) {
      let h = txt(p.sheet, 0, c).trim() || `Kolumna ${c + 1}`;
      const k = h.toLowerCase();
      if (!colOf.has(k)) { colOf.set(k, headers.length); headers.push(h); }
      map.push(colOf.get(k)!);
      h = '';
    }
    for (let r = 1; r < u.rows; r++) {
      const row: string[] = [p.name];
      let any = false;
      for (let c = 0; c < u.cols; c++) { const v = txt(p.sheet, r, c); if (v !== '') any = true; row[map[c]] = v; }
      if (any) rows.push(row);
    }
  }
  const put = (r: number, c: number, v: string) => {
    if (v === '') return;
    const n = Number(v.replace(',', '.'));
    setCell(out, r, c, v.startsWith('=') ? { v } : v.trim() !== '' && Number.isFinite(n) && !/^0\d/.test(v) ? { v: n } : { v });
  };
  headers.forEach((h, c) => setCell(out, 0, c, { v: h, s: { b: true } } as never));
  rows.forEach((row, i) => { for (let c = 0; c < headers.length; c++) put(i + 1, c, row[c] ?? ''); });
  return out;
}
