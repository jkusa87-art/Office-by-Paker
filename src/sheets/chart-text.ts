import { parseCsv } from '../io/delimited';
import type { ChartContent } from './chart-read';

/** Parsuje dane wykresu: 1. wiersz – nagłówki (Kategoria; Seria 1; …), kolejne – etykieta; wartości. */
export function parseChartData(text: string): { cats: string[]; series: { name: string; vals: number[]; missing?: boolean[] }[] } {
  // A separator-only row is a real empty category with missing values.
  // Ignore only a completely blank physical line, not a structured record.
  const rows = parseCsv(text).filter(r => r.length>1 || r.some(x => x.trim()));
  const head = rows.shift() ?? [];
  const n = rows.reduce((max,row)=>Math.max(max,row.length-1),Math.max(1,head.length-1));
  if (n>256 || n*rows.length>100000) throw new Error('Zbyt wiele danych wykresu.');
  const series = Array.from({ length: n }, (_, i) => ({
    name: head[i+1] || 'Seria ' + (i+1),
    ...(rows.some(r=>!(r[i+1]??'').trim())?{missing:rows.map(r=>!(r[i+1]??'').trim())}:{}),
    vals: rows.map((r,index)=>{
      const raw=(r[i+1] ?? '').trim();
      if (!raw) return 0;
      const v=Number(raw.replace(',','.'));
      if (!/^[+-]?(?:\d+(?:[.,]\d*)?|[.,]\d+)(?:[eE][+-]?\d+)?$/.test(raw) || !Number.isFinite(v))
        throw new Error('Niepoprawna liczba w wierszu '+(index+2)+', kolumnie '+(i+2)+'.');
      return v;
    })
  }));
  return { cats: rows.map((r) => r[0] ?? ''), series };
}
export const chartToText = (c: ChartContent) => {
  const quote = (value: string) => /[;,"\t\r\n]/.test(value) ? '"' + value.replace(/"/g, '""') + '"' : value;
  return [['Kategoria', ...c.series.map(s => s.name)], ...c.cats.map((k,i) => [k, ...c.series.map(s => s.missing?.[i]?'':String(s.vals[i] ?? ''))])]
    .map(row => row.map(quote).join(';')).join('\n');
};
