import { key, usedRange, type Sheet } from './model';
import type { Val } from './formula';
import { formatValue } from './format';
import { condFor, inRect, scaleColor, sparkSvg, type ColorScale } from './rules';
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
  const sparks = new Map(sh.spark?.map(sp => [key(sp.r1, sp.c1), sp]));
  for (const sp of sparks.values()) {
    u.rows = Math.max(u.rows, sp.r1 + 1);
    u.cols = Math.max(u.cols, sp.c1 + 1);
  }
  const read = (r: number, c: number) => {
    const k = key(r,c), cell = sh.cells[k];
    return cell?.v !== undefined || cell?.f !== undefined ? value(r,c) : spill?.get(k) ?? null;
  };
  const bounds = new Map<ColorScale, [number, number]>();
  function scaleFill(g: ColorScale, v: number) {
    if (!bounds.has(g)) {
      let lo = Infinity, hi = -Infinity;
      for (let r = Math.max(0,g.r1); r <= g.r2 && r < u.rows; r++) {
        for (let c = Math.max(0,g.c1); c <= g.c2 && c < u.cols; c++) {
          const n = read(r,c);
          if (typeof n === 'number') { lo = Math.min(lo,n); hi = Math.max(hi,n); }
        }
      }
      bounds.set(g,[lo,hi]);
    }
    return scaleColor(g.colors, v, ...bounds.get(g)!);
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
      const v = read(r,c), s = sh.cells[k]?.s;
      const rule = sh.cf?.length ? condFor(sh,r,c,v) : undefined;
      const scaleRule = typeof v === 'number' && sh.scales?.find(g => inRect(g,r,c));
      const bg = rule?.bg ?? s?.bg ?? (scaleRule && typeof v === 'number' && scaleFill(scaleRule,v));
      const color = rule?.color ?? s?.color;
      const align = s?.align ?? (typeof v === 'number' ? 'right' : typeof v === 'boolean' ? 'center' : 'left');
      const st = [`text-align:${align}`];
      if (s?.b || rule?.b) st.push('font-weight:700'); if (s?.i) st.push('font-style:italic'); if (s?.u) st.push('text-decoration:underline');
      if (color) st.push('color:' + color);
      if (bg) st.push('background:' + bg);
      if (s?.font) st.push("font-family:'" + s.font.replace(/['\\]/g,'') + "',Calibri,Carlito,Arial,sans-serif");
      if (s?.bd) {
        const width = s.bw === 'thick' ? 3 : s.bw === 'medium' ? 2 : 1;
        for (const side of ['top','bottom','left','right']) {
          if (s.bd.includes(side[0])) st.push('border-' + side + ':' + width + 'px solid ' + (s.bc ?? '#111'));
        }
      }
      const spark = sparks.get(k);
      if (spark) {
        const {src, type, color} = spark;
        const width = src.c2 - src.c1 + 1;
        const vals: (number | null)[] = [];
        for (let rr = src.r1; rr <= src.r2 && rr < u.rows; rr++) {
          for (let cc = src.c1; cc <= src.c2 && cc < u.cols; cc++) {
            const n = read(rr,cc);
            vals[(rr - src.r1) * width + cc - src.c1] = typeof n === 'number' ? n : null;
          }
        }
        const count = width * (src.r2 - src.r1 + 1);
        if (count > vals.length && count <= 1048576) vals.length = count;
        const svg = sparkSvg(vals,type,color);
        if (svg) st.push('background-image:url("data:image/svg+xml,' + encodeURIComponent(svg) + '")',
          'background-repeat:no-repeat','background-size:calc(100% - 6px) 70%','background-position:center');
      }
      if (s?.wrap) st.push('white-space:pre-wrap', 'overflow-wrap:anywhere');
      if (s?.va) st.push('vertical-align:' + s.va);
      if (s?.size) st.push('font-size:' + s.size + 'pt');
      h += `<td style="${esc(st.join(';'))}"${sp ? ` colspan="${sp.cs}" rowspan="${sp.rs}"` : ''}>${esc(formatValue(v, s?.fmt))}</td>`;
    }
    h += '</tr>';
  }
  h += '</tbody></table>';
  return h;
}
