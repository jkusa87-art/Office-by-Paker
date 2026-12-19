import { key, usedRange, type Sheet } from './model';
import type { Val } from './formula';
import { formatValue } from './format';
import { esc } from '../io/util';

export function printTable(sh: Sheet, value: (r: number, c: number) => Val, spill?: ReadonlyMap<string, Val>): string {
  const u = usedRange(sh);
  for (const address of spill?.keys() ?? []) {
    const [r,c] = address.split(',').map(Number);
    u.rows = Math.max(u.rows, r+1);
    u.cols = Math.max(u.cols, c+1);
  }
  for (const m of sh.merges) {
    u.rows = Math.max(u.rows, m.r2 + 1);
    u.cols = Math.max(u.cols, m.c2 + 1);
  }
  const visibleRange = (start: number, end: number, hidden?: Record<number, boolean>) =>
    Array.from({length: end - start + 1}, (_, i) => start + i).filter(i => !hidden?.[i]);
  const rows = visibleRange(0, u.rows - 1, sh.hidden), cols = visibleRange(0, u.cols - 1, sh.hiddenCols);
  if (!rows.length || !cols.length) return '';
  const covered = new Set<string>(), spans = new Map<string, {cs: number; rs: number}>();
  for (const m of sh.merges) {
    const rr = visibleRange(m.r1, m.r2, sh.hidden);
    const cc = visibleRange(m.c1, m.c2, sh.hiddenCols);
    if (!rr.length || !cc.length) continue;
    spans.set(key(rr[0], cc[0]), {cs: cc.length, rs: rr.length});
    for (const r of rr) for (const c of cc) if (r !== rr[0] || c !== cc[0]) covered.add(key(r, c));
  }
  const widths = cols.map(c => sh.colW[c] ?? 96);
  const total = widths.reduce((a,b) => a+b, 0);
  // A4 landscape, 12 mm margins on each side.
  const scale = Math.min(1, (297 - 24) * 96 / 25.4 / total);
  const group = widths.map(w => '<col style="width:' + w * scale + 'px">').join('');
  let h = '<h2 class="pt-title">' + esc(sh.name) + '</h2><table class="pt" style="table-layout:fixed;width:' +
    total * scale + 'px"><colgroup>' + group + '</colgroup><tbody>';
  for (const r of rows) {
    h += '<tr style="height:' + (sh.rowH?.[r] ?? 24) + 'px">';
    for (const c of cols) {
      const k = key(r,c);
      if (covered.has(k)) continue;
      const sp = spans.get(k);
      const cell = sh.cells[k], v = cell?.v !== undefined || cell?.f !== undefined ? value(r,c) : spill?.get(k) ?? null, s = cell?.s;
      const align = s?.align ?? (typeof v === 'number' ? 'right' : typeof v === 'boolean' ? 'center' : 'left');
      const st = [`text-align:${align}`];
      if (s?.b) st.push('font-weight:700'); if (s?.i) st.push('font-style:italic'); if (s?.u) st.push('text-decoration:underline');
      if (s?.color) st.push(`color:${s.color}`); if (s?.bg) st.push(`background:${s.bg}`);
      if (s?.wrap) st.push('white-space:pre-wrap', 'overflow-wrap:anywhere');
      if (s?.va) st.push('vertical-align:' + s.va);
      if (s?.size) st.push('font-size:' + s.size + 'pt');
      h += `<td style="${st.join(';')}"${sp ? ` colspan="${sp.cs}" rowspan="${sp.rs}"` : ''}>${esc(formatValue(v, s?.fmt))}</td>`;
    }
    h += '</tr>';
  }
  h += '</tbody></table>';
  return h;
}
