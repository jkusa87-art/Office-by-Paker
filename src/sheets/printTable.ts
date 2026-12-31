import { key, usedRange, rowHidden, rowHiddenMap, type Sheet, type Merge } from './model';
import type { Val } from './formula';
import { formatValue } from './format';
import { decorator, extraCss, iconHtml } from './sheettools';
import type { PageSetup } from './model';
import { condFor, inRect, scaleColor, sparseScaleBounds, sparkSvg, sparkValues, type ColorScale } from './rules';
import { esc, colorToHex, dataUriToBytes, bytesToDataUri } from '../io/util';

// Keep supported spreadsheet colors but never interpret arbitrary CSS declarations.
const printColor=(v:unknown):string|undefined=>typeof v==='string'&&colorToHex(v)?v.trim():undefined;
function printImageSource(src:string):string|undefined {
  if(/^data:image\/(png|jpe?g|gif|webp|bmp|svg\+xml);base64,/i.test(src))return src;
  if(!/^data:image\/(png|jpe?g|gif|webp|bmp|svg\+xml)(?:;charset=utf-8)?(?:;base64)?,/i.test(src))return;
  const data=dataUriToBytes(src);
  return data?.bytes.length?bytesToDataUri(data.bytes,data.mime==='image/jpg'?'image/jpeg':data.mime):undefined;
}

const PAPER: Record<number, [number, number, string]> = { 1: [216, 279, 'letter'], 5: [216, 356, 'legal'], 8: [297, 420, 'A3'], 9: [210, 297, 'A4'], 11: [148, 210, 'A5'] };
/** Kartka, orientacja, marginesy oraz nagłówek i stopka wydruku według układu strony arkusza. */
export function pagePrint(sh: Sheet): { paper: { width: number; height: number }; landscape: boolean; css: string } {
  const p = sh.page, [width, height, name] = PAPER[p?.paper ?? 9] ?? PAPER[9], landscape = p?.landscape ?? true, m = p?.margins;
  const mm = (v: number) => (v * 25.4).toFixed(1) + 'mm', now = new Date();
  const text = (s: string) => s.replace(/&&|&"[^"]*"|&K(?:[0-9A-Fa-f]{6}|\d\d[+-]\d{3})|&[BIUSEXYG]|&\d+/g, (m) => (m === '&&' ? m : '')).split(/(&[PNDTAFZ&])/).filter(Boolean).map((x) => x === '&P' ? 'counter(page)' : x === '&N' ? 'counter(pages)' :
    JSON.stringify(x === '&D' ? now.toLocaleDateString('pl-PL') : x === '&T' ? now.toLocaleTimeString('pl-PL', { hour: '2-digit', minute: '2-digit' }) : x === '&A' ? sh.name : x === '&&' ? '&' : /^&[FZ]$/.test(x) ? '' : x).replace(/</g, '\\3c ').replace(/\\n/g, '\\a ')).join(' ');
  const boxes = (s: string | undefined, at: 'top' | 'bottom') => { const o: Record<string, string> = {}; let k = 'C'; for (const x of (s ?? '').split(/(&[LCR])/)) { if (/^&[LCR]$/.test(x)) k = x[1]; else if (x) o[k] = (o[k] ?? '') + x; } return Object.entries(o).map(([z, v]) => `@${at}-${{ L: 'left', C: 'center', R: 'right' }[z]}{content:${text(v)};font:9pt Calibri,Carlito,Arial,sans-serif;white-space:pre}`).join(''); };
  return { paper: { width, height }, landscape, css: `size:${name}${landscape ? ' landscape' : ''}; margin:${m ? [m.top, m.right, m.bottom, m.left].map(mm).join(' ') : '12mm'};${boxes(p?.header, 'top')}${boxes(p?.footer, 'bottom')}` };
}
export function printTable(sh: Sheet, value: (r: number, c: number) => Val, spill?: ReadonlyMap<string, Val>, opt: { deco?: ReturnType<typeof decorator>; page?: PageSetup } = {}): string {
  if (sh.visibility) return '';
  const tooLarge = 'Za du\u017cy zakres wydruku. Zmniejsz obszar arkusza.';
  const dimension = (n: number | undefined, fallback:number) =>
    typeof n === 'number' && Number.isFinite(n) && n > 0 && n <= 1000000 ? n : fallback;
  if (sh.printAreas !== undefined) {
    if (sh.printAreas.length > 1024) throw new Error(tooLarge);
    let count = 0;
    for (const a of sh.printAreas) {
      if (![a.r1,a.r2,a.c1,a.c2].every(Number.isInteger) || a.r1<0 || a.c1<0 ||
          a.r2<a.r1 || a.c2<a.c1 || a.r2>=1048576 || a.c2>=16384) throw new Error(tooLarge);
      count += (a.r2-a.r1+1)*(a.c2-a.c1+1);
      if (count > 1000000) throw new Error(tooLarge);
    }
  }
  // usedRange deliberately ignores invalid sparse aliases for safe grid
  // navigation. Printing must instead fail before silently omitting data.
  const validAddress=(address:string)=>{
    const [r,c]=address.split(',').map(Number);
    return Number.isSafeInteger(r)&&Number.isSafeInteger(c)&&address===key(r,c)&&r>=0&&c>=0&&r<1048576&&c<16384;
  };
  if(Object.keys(sh.cells).some(address=>!validAddress(address)))throw new Error(tooLarge);
  const u = usedRange(sh);
  for (const address of spill?.keys() ?? []) {
    if(!validAddress(address))throw new Error(tooLarge);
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
  const images = (sh.images ?? []).flatMap(im=>{
    const src=printImageSource(im.src);return src?[{...im,src}]:[];
  }).filter(im =>
    [im.r, im.c].every(n => Number.isInteger(n) && n >= 0) &&
    [im.dx, im.dy, im.w, im.h].every(Number.isFinite) && im.w > 0 && im.h > 0 &&
    !rowHidden(sh,im.r) && !sh.hiddenCols?.[im.c]);
  for (const im of images) {
    u.rows = Math.max(u.rows, im.r + 1);
    u.cols = Math.max(u.cols, im.c + 1);
  }
  if (!(u.rows <= 1048576 && u.cols <= 16384)) throw new Error(tooLarge);
  const read = (r: number, c: number) => {
    const k = key(r,c), cell = sh.cells[k];
    return cell?.v !== undefined || cell?.f !== undefined ? value(r,c) : spill?.get(k) ?? null;
  };
  const bounds = new Map<ColorScale, [number, number, number?]>();
  function scaleFill(g: ColorScale, v: number) {
    if (!bounds.has(g)) bounds.set(g,sparseScaleBounds(sh,g,read,spill?.keys()));
    return scaleColor(g.colors,v,...bounds.get(g)!);
  }
  const visibleRange = (start: number, end: number, hidden?: Record<number, boolean>) =>
    Array.from({length: end - start + 1}, (_, i) => start + i).filter(i => !hidden?.[i]);
  if (sh.printAreas === undefined) return printRegion();
  return sh.printAreas.map(printRegion).filter(Boolean).join('<div style="break-before:page"></div>');

  function printRegion(area?: Merge): string {
    const rows = visibleRange(area?.r1 ?? 0, area?.r2 ?? u.rows - 1, rowHiddenMap(sh)), cols = visibleRange(area?.c1 ?? 0, area?.c2 ?? u.cols - 1, sh.hiddenCols);
    if (!rows.length || !cols.length) return '';
    if (rows.length * cols.length > 1000000) throw new Error(tooLarge);
    const covered = new Set<string>(), spans = new Map<string, {cs: number; rs: number; sourceR: number; sourceC: number}>();
    for (const m of sh.merges) {
      const rr = visibleRange(Math.max(m.r1,rows[0]), Math.min(m.r2,rows[rows.length-1]), rowHiddenMap(sh));
      const cc = visibleRange(Math.max(m.c1,cols[0]), Math.min(m.c2,cols[cols.length-1]), sh.hiddenCols);
      if (!rr.length || !cc.length) continue;
      const anchorInside = !area || inRect(area,m.r1,m.c1);
      spans.set(key(rr[0], cc[0]), {cs: cc.length, rs: rr.length, sourceR: anchorInside ? m.r1 : rr[0], sourceC: anchorInside ? m.c1 : cc[0]});
      for (const r of rr) for (const c of cc) if (r !== rr[0] || c !== cc[0]) covered.add(key(r, c));
    }
    const widths = cols.map(c => dimension(sh.colW[c],96));
    const total = widths.reduce((a,b) => a+b, 0);
    // A4 landscape, 12 mm margins on each side.
    const job = pagePrint({ ...sh, page: opt.page }), mg = opt.page?.margins, side = mg ? (mg.left + mg.right) * 25.4 : 24;
    const pageWidth = Math.max(40, (job.landscape ? job.paper.height : job.paper.width) - side) * 96 / 25.4;
    const fixed = sh.page && sh.page.fitW === undefined ? (sh.page.scale ?? 100) / 100 : 1;
    const scale = Math.min(fixed, pageWidth / total);
    const overlays = new Map<string,string>();
    if (images.length) {
      const x = new Map<number,number>(), y = new Map<number,number>();
      let left = 0, top = 0;
      cols.forEach((c,i) => { x.set(c,left); left += widths[i] * scale; });
      rows.forEach(r => { y.set(r,top); top += dimension(sh.rowH?.[r],24); });
      for (const im of images) {
        if (area && !inRect(area,im.r,im.c)) continue;
        let r = im.r, c = im.c;
        if (covered.has(key(r,c))) {
          const merge = sh.merges.find(m => inRect(m,r,c));
          if (!merge) continue;
          r = rows.find(i => i >= merge.r1)!;
          c = cols.find(i => i >= merge.c1)!;
        }
        const k = key(r,c);
        const px = x.get(im.c)! + im.dx * scale;
        const py = y.get(im.r)! + im.dy;
        const fit = Math.min(scale, (pageWidth - px) / im.w);
        if (fit <= 0) continue;
        const style = 'position:absolute;z-index:1;left:' + (px - x.get(c)!) +
          'px;top:' + (py - y.get(r)!) + 'px;width:' + im.w * fit + 'px;height:' + im.h * fit + 'px';
        overlays.set(k, (overlays.get(k) ?? '') + '<img alt="" src="' + esc(im.src) + '" style="' + style + '">');
      }
    }
    const group = widths.map(w => '<col style="width:' + w * scale + 'px">').join('');
    let h = '<h2 class="pt-title">' + esc(sh.name) + '</h2><table class="pt" style="table-layout:fixed;width:' +
      total * scale + 'px"><colgroup>' + group + '</colgroup>';
    const tr = sh.page?.titleRows, titles = tr ? rows.filter((r) => r >= tr[0] && r <= tr[1]) : [];
    if (titles.length && titles.length < rows.length && !sh.merges.some((m) => m.r1 <= tr![1] && m.r2 > tr![1])) { h += '<thead>'; titles.forEach(line); h += '</thead>'; } else titles.length = 0;
    h += '<tbody>'; rows.filter((r) => !titles.includes(r)).forEach(line);
    function line(r: number) {
      h += '<tr style="height:' + dimension(sh.rowH?.[r],24) + 'px">';
      for (const c of cols) {
        const k = key(r,c);
        if (covered.has(k)) continue;
        const sp = spans.get(k);
        const sr = sp?.sourceR ?? r, sc = sp?.sourceC ?? c;
        const v = read(sr,sc), s = sh.cells[key(sr,sc)]?.s;
        const base = sh.cf?.length ? condFor(sh,sr,sc,v) : undefined, dec = opt.deco?.(sr,sc,v,base), rule = dec ? dec.look : base;
        const scaleRule = typeof v === 'number' && sh.scales?.find(g => inRect(g,sr,sc));
        const bg = printColor(rule?.bg) ?? (scaleRule && typeof v === 'number' ? printColor(scaleFill(scaleRule,v)) : undefined) ?? printColor(s?.bg);
        const color = printColor(rule?.color) ?? printColor(s?.color);
        const align = s?.align && ['left','center','right'].includes(s.align) ? s.align : (typeof v === 'number' ? 'right' : typeof v === 'boolean' ? 'center' : 'left');
        const st = [`text-align:${align}`];
        if (s?.b || rule?.b) st.push('font-weight:700'); if (s?.i) st.push('font-style:italic');
        if (color) st.push('color:' + color);
        if (bg) st.push('background:' + bg);
        st.push(...extraCss(s, dec));
        if (s?.font) st.push("font-family:'" + s.font.replace(/['\\]/g,'') + "',Calibri,Carlito,Arial,sans-serif");
        if (s?.bd) {
          const width = s.bw === 'thick' ? 3 : s.bw === 'medium' ? 2 : 1;
          for (const side of ['top','bottom','left','right']) {
            if (s.bd.includes(side[0])) st.push('border-' + side + ':' + width + 'px solid ' + (printColor(s.bc) ?? '#111'));
          }
        }
        if (sh.page?.grid && !s?.bd) st.push('border:1px solid #bbb');
        const spark = sparks.get(k);
        if (spark) {
          const {src, type, color} = spark;
          const vals = sparkValues(src,read);
          const svg = sparkSvg(vals,type,color);
          if (svg) st.push('background-image:url("data:image/svg+xml,' + encodeURIComponent(svg) + '")',
            'background-repeat:no-repeat','background-size:calc(100% - 6px) 70%','background-position:center');
        }
        if (s?.wrap) st.push('white-space:pre-wrap', 'overflow-wrap:anywhere');
        if (s?.va && ['top','middle','bottom'].includes(s.va)) st.push('vertical-align:' + s.va);
        if (typeof s?.size==='number' && Number.isFinite(s.size) && s.size>0) st.push('font-size:' + s.size + 'pt');
        if (overlays.has(k)) st.push('position:relative');
        h += `<td style="${esc(st.join(';'))}"${sp ? ` colspan="${sp.cs}" rowspan="${sp.rs}"` : ''}>${iconHtml(dec)}${dec?.look.hide ? '' : esc(formatValue(v, s?.fmt))}${overlays.get(k) ?? ''}</td>`;
      }
      h += '</tr>';
    }
    h += '</tbody></table>';
    return h;
  }
}
