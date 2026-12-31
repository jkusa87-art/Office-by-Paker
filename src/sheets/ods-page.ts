// Układ strony i łącza arkusza w ODS: kartka, marginesy, skala, nagłówek i stopka, wiersze tytułu, podziały stron.
import { addr, parseAddr, type Link, type PageSetup, type Sheet } from './model';
import { escapeXml as esc } from '../io/util';

const STYLE = 'urn:oasis:names:tc:opendocument:xmlns:style:1.0', FO = 'urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0';
const TEXT = 'urn:oasis:names:tc:opendocument:xmlns:text:1.0', SVG = 'urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0', XLINK = 'http://www.w3.org/1999/xlink';
const OFFICE = 'urn:oasis:names:tc:opendocument:xmlns:office:1.0', LOEXT = 'urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0';
/** Numery papieru Excela i wymiary w milimetrach (pionowo). */
const PAPERS: [number, number, number][] = [[9, 210, 297], [1, 215.9, 279.4], [5, 215.9, 355.6], [7, 184.2, 266.7], [8, 297, 420], [11, 148, 210], [12, 250, 353], [13, 176, 250], [3, 279.4, 431.8], [66, 420, 594]];
const MARGINS = { left: 0.7, right: 0.7, top: 0.75, bottom: 0.75, header: 0.3, footer: 0.3 };
const cm = (inch: number) => (inch * 2.54).toFixed(3) + 'cm';
const local = (el: Element | undefined, name: string, ns = STYLE) => el && Array.from(el.children).find((e) => e.namespaceURI === ns && e.localName === name);

const FIELDS: Record<string, string> = {
  '&P': '<text:page-number>1</text:page-number>', '&N': '<text:page-count>1</text:page-count>', '&D': '<text:date/>', '&T': '<text:time/>',
  '&A': '<text:sheet-name>???</text:sheet-name>', '&F': '<text:file-name text:display="name-and-extension"/>', '&Z': '<text:file-name text:display="path"/>', '&&': '&amp;',
};
/** Nagłówek w zapisie Excela (&L…&C…&R…) -> trzy części nagłówka ODF. */
function region(src: string): string {
  const parts: Record<string, string> = {}; let at = 'C';
  // Czcionki i pogrubienia w nagłówku nie mają tu odpowiednika; zostaje treść i pola.
  for (const x of src.replace(/&&|&"[^"]*"|&K(?:[0-9A-Fa-f]{6}|\d\d[+-]\d{3})|&[BIUSEXYG]|&\d+/g, (m) => (m === '&&' ? m : '')).split(/(&[LCRPNDTAFZ&])/)) {
    if (/^&[LCR]$/.test(x)) at = x[1];
    else if (x) parts[at] = (parts[at] ?? '') + (FIELDS[x] ?? esc(x));
  }
  const p = (s: string) => s.split(/\r\n?|\n/).map((l) => `<text:p>${l}</text:p>`).join('');
  return (['L', 'C', 'R'] as const).map((k) => { const n = { L: 'left', C: 'center', R: 'right' }[k]; return `<style:region-${n}>${p(parts[k] ?? '')}</style:region-${n}>`; }).join('');
}
export const masterName = (i: number) => 'pakerPage' + i;
/** Style stron dla arkuszy, które mają ustawiony układ. */
export function pageStyles(sheets: Sheet[]): { layouts: string; masters: string } {
  let layouts = '', masters = '';
  sheets.forEach((sh, i) => {
    const p = sh.page; if (!p) return;
    const m = p.margins ?? MARGINS, [, w0, h0] = PAPERS.find((x) => x[0] === (p.paper ?? 9)) ?? PAPERS[0], [w, h] = p.landscape ? [h0, w0] : [w0, h0];
    const show = ['objects', 'charts', 'drawings', 'zero-values', ...(p.grid ? ['grid'] : []), ...(p.headings ? ['headers'] : [])].join(' ');
    // Excel mierzy margines od krawędzi do treści, a ODF od krawędzi do nagłówka.
    const top = p.header ? Math.min(m.header, m.top) : m.top, bottom = p.footer ? Math.min(m.footer, m.bottom) : m.bottom;
    const fit = p.fitW !== undefined || p.fitH !== undefined;
    const props = `fo:page-width="${(w / 10).toFixed(2)}cm" fo:page-height="${(h / 10).toFixed(2)}cm" style:num-format="1" style:print-orientation="${p.landscape ? 'landscape' : 'portrait'}" fo:margin-top="${cm(top)}" fo:margin-bottom="${cm(bottom)}" fo:margin-left="${cm(m.left)}" fo:margin-right="${cm(m.right)}" style:print="${show}"` +
      (p.centerH || p.centerV ? ` style:table-centering="${p.centerH && p.centerV ? 'both' : p.centerH ? 'horizontal' : 'vertical'}"` : '') +
      (fit ? ` style:scale-to-X="${p.fitW ?? 1}" style:scale-to-Y="${p.fitH ?? 1}"` : p.scale ? ` style:scale-to="${p.scale}%"` : '');
    const zone = (k: 'header' | 'footer', size: number) => (p[k] ? `<style:${k}-style><style:header-footer-properties fo:min-height="${cm(Math.max(0, size))}" fo:margin-left="0cm" fo:margin-right="0cm" fo:margin-${k === 'header' ? 'bottom' : 'top'}="0cm"/></style:${k}-style>` : `<style:${k}-style/>`);
    layouts += `<style:page-layout style:name="pakerLayout${i}"><style:page-layout-properties ${props}/>${zone('header', m.top - top)}${zone('footer', m.bottom - bottom)}</style:page-layout>`;
    const hf = (k: 'header' | 'footer') => (p[k] ? `<style:${k}>${region(p[k]!)}</style:${k}>` : `<style:${k} style:display="false"/>`) + `<style:${k}-left style:display="false"/>`;
    masters += `<style:master-page style:name="${masterName(i)}" style:page-layout-name="pakerLayout${i}">${hf('header')}${hf('footer')}</style:master-page>`;
  });
  return { layouts: layouts && `<office:automatic-styles>${layouts}</office:automatic-styles>`, masters: masters && `<office:master-styles>${masters}</office:master-styles>` };
}

const inches = (v: string | null | undefined): number | undefined => {
  const m = /^(-?\d*\.?\d+)(cm|mm|in|pt|pc|px)$/.exec(v?.trim() ?? ''); if (!m) return undefined;
  const n = Number(m[1]) / { cm: 2.54, mm: 25.4, in: 1, pt: 72, pc: 6, px: 96 }[m[2] as 'cm'];
  return Number.isFinite(n) && n >= 0 && n < 50 ? Math.round(n * 1000) / 1000 : undefined;
};
function textBack(el: Element): string {
  const walk = (n: Node): string => {
    let s = '';
    for (const x of Array.from(n.childNodes)) {
      if (x.nodeType === 3) { s += (x.nodeValue ?? '').replace(/&/g, '&&'); continue; }
      if (x.nodeType !== 1 || (x as Element).namespaceURI !== TEXT) continue;
      const e = x as Element, k = e.localName;
      s += k === 'page-number' ? '&P' : k === 'page-count' ? '&N' : k === 'date' ? '&D' : k === 'time' ? '&T' : k === 'sheet-name' ? '&A'
        : k === 'file-name' ? (e.getAttributeNS(TEXT, 'display') === 'path' ? '&Z' : '&F') : k === 'title' ? '&F' : k === 's' ? ' '.repeat(Math.min(100, Number(e.getAttributeNS(TEXT, 'c')) || 1)) : k === 'tab' ? '\t' : k === 'line-break' ? '\n' : walk(e);
    }
    return s;
  };
  return Array.from(el.children).filter((e) => e.namespaceURI === TEXT && e.localName === 'p').map(walk).join('\n');
}
/** Czyta układ strony o podanej nazwie strony wzorcowej. */
export function readPage(docs: Document[], master: string): PageSetup | undefined {
  const find = (tag: string, name: string) => { for (const d of docs) for (const e of Array.from(d.getElementsByTagNameNS(STYLE, tag))) if (e.getAttributeNS(STYLE, 'name') === name) return e; return undefined; };
  const mp = find('master-page', master), pl = mp && find('page-layout', mp.getAttributeNS(STYLE, 'page-layout-name') ?? ''), pr = local(pl, 'page-layout-properties');
  if (!mp || !pr) return undefined;
  const a = (n: string, ns = FO) => pr.getAttributeNS(ns, n) || null, p: PageSetup = {};
  const w = inches(a('page-width')), h = inches(a('page-height')), side = a('print-orientation', STYLE);
  p.landscape = side ? side === 'landscape' : !!w && !!h && w > h;
  if (w && h) { const lo = Math.min(w, h) * 25.4, hi = Math.max(w, h) * 25.4, hit = PAPERS.find((x) => Math.abs(x[1] - lo) < 1.5 && Math.abs(x[2] - hi) < 1.5); if (hit) p.paper = hit[0]; }
  const zone = (k: 'header' | 'footer') => {
    const el = local(mp, k); if (!el || /^(false|0)$/.test(el.getAttributeNS(STYLE, 'display') ?? '')) return { text: '', size: 0 };
    const parts = (['left', 'center', 'right'] as const).map((n) => { const r = local(el, 'region-' + n); return r ? textBack(r) : ''; }), whole = textBack(el);
    const hp = local(local(pl, k + '-style'), 'header-footer-properties');
    const size = (inches(hp?.getAttributeNS(FO, 'min-height')) ?? inches(hp?.getAttributeNS(SVG, 'height')) ?? 0) + (inches(hp?.getAttributeNS(FO, k === 'header' ? 'margin-bottom' : 'margin-top')) ?? 0);
    return { text: parts.some(Boolean) ? parts.map((t, i) => (t ? '&' + 'LCR'[i] + t : '')).join('') : whole ? '&C' + whole : '', size };
  };
  const hd = zone('header'), ft = zone('footer'), all = inches(a('margin'));
  if (hd.text) p.header = hd.text; if (ft.text) p.footer = ft.text;
  const mg = (n: string) => inches(a('margin-' + n)) ?? all, top = mg('top'), bottom = mg('bottom'), left = mg('left'), right = mg('right');
  if ([top, bottom, left, right].some((v) => v !== undefined)) {
    const r3 = (v: number) => Math.round(v * 1000) / 1000;
    p.margins = { left: left ?? MARGINS.left, right: right ?? MARGINS.right, top: r3((top ?? MARGINS.top) + hd.size), bottom: r3((bottom ?? MARGINS.bottom) + ft.size), header: hd.text ? top ?? MARGINS.header : MARGINS.header, footer: ft.text ? bottom ?? MARGINS.footer : MARGINS.footer };
  }
  const int = (v: string | null) => (v !== null && /^\d{1,5}$/.test(v) ? Number(v) : undefined);
  const x = int(a('scale-to-X', STYLE) ?? a('scale-to-X', LOEXT)), y = int(a('scale-to-Y', STYLE) ?? a('scale-to-Y', LOEXT)), pages = int(a('scale-to-pages', STYLE));
  if (x !== undefined || y !== undefined) { p.fitW = x ?? 0; p.fitH = y ?? 0; }
  else if (pages) { p.fitW = 0; p.fitH = pages; }
  else { const s = int(a('scale-to', STYLE)?.replace(/%$/, '') ?? null); if (s && s !== 100 && s >= 10 && s <= 400) p.scale = s; }
  const c = a('table-centering', STYLE); if (c === 'both' || c === 'horizontal') p.centerH = true; if (c === 'both' || c === 'vertical') p.centerV = true;
  const shown = (a('print', STYLE) ?? '').split(/\s+/); if (shown.includes('grid')) p.grid = true; if (shown.includes('headers')) p.headings = true;
  return p;
}

/** Adres łącza: strona, poczta, plik albo miejsce w skoroszycie (#Arkusz.A1). */
export function linkHref(l: Link): string {
  const m = l.loc && /^(?:(?:'((?:[^']|'')+)'|([^!]+))!)?\$?([A-Za-z]{1,3})\$?(\d+)(?::\$?([A-Za-z]{1,3})\$?(\d+))?$/.exec(l.loc);
  const loc = !l.loc ? '' : !m ? l.loc : (m[1] ? `'${m[1]}'.` : m[2] ? m[2] + '.' : '') + m[3] + m[4] + (m[5] ? ':' + m[5] + m[6] : '');
  return (l.url ?? '') + (loc ? '#' + loc : '');
}
export function linkFrom(el: Element): { url?: string; loc?: string; tip?: string } | undefined {
  const a = Array.from(el.getElementsByTagNameNS(TEXT, 'a'))[0], href = a?.getAttributeNS(XLINK, 'href')?.trim(); if (!a || !href) return undefined;
  const tip = a.getAttributeNS(OFFICE, 'title') || undefined;
  if (href[0] !== '#') return { url: href, ...(tip ? { tip } : {}) };
  let loc = href.slice(1); try { loc = decodeURIComponent(loc); } catch { /* zwykły znak % */ }
  const m = /^\$?(?:'((?:[^']|'')+)'|([^.'!]+))\.\$?([A-Za-z]{1,3})\$?(\d+)(?::(?:[^.]*\.)?\$?([A-Za-z]{1,3})\$?(\d+))?$/.exec(loc);
  if (m && parseAddr(m[3] + m[4])) { const p = parseAddr(m[3] + m[4])!, q = m[5] ? parseAddr(m[5] + m[6]) : null, name = m[1] ?? m[2]; loc = (/^[\p{L}_][\p{L}\p{N}_]*$/u.test(name) ? name : `'${name}'`) + '!' + addr(p.r, p.c) + (q ? ':' + addr(q.r, q.c) : ''); }
  return { loc, ...(tip ? { tip } : {}) };
}
/** Otacza treść akapitów komórki łączem; pusta komórka dostaje pusty akapit z łączem. */
export function linked(cell: string, l: Link): string {
  const open = `<text:a xlink:href="${esc(linkHref(l))}" xlink:type="simple"${l.tip ? ` office:title="${esc(l.tip)}"` : ''}>`;
  // LibreOffice pomija treść akapitu (a z nią łącze), gdy komórka ma osobno zapisaną wartość tekstową.
  cell = cell.replace(/^(<[^>]*?office:value-type="string") office:string-value="[^"]*"(?![^>]*calcext:value-type="error")/, '$1');
  if (cell.endsWith('/>') && !cell.includes('</')) return cell.slice(0, -2) + `><text:p>${open}</text:a></text:p></table:table-cell>`;
  if (!cell.includes('<text:p>')) return cell.replace(/>/, `><text:p>${open}</text:a></text:p>`);
  return cell.replace(/<text:p>([\s\S]*?)<\/text:p>/g, `<text:p>${open.replace(/\$/g, '$$$$')}$1</text:a></text:p>`);
}
