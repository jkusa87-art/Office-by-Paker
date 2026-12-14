// Import i eksport ODS (OpenDocument Spreadsheet, ISO/IEC 26300).
import JSZip from 'jszip';
import { Cell, Sheet, Style, Workbook, key, newSheet } from './model';
import { Err, Evaluator, isErr, mapRefs } from './formula';
import { parseFmt, dateToSerial } from './format';
import { esc } from '../io/util';

const NS = {
  office: 'urn:oasis:names:tc:opendocument:xmlns:office:1.0',
  style: 'urn:oasis:names:tc:opendocument:xmlns:style:1.0',
  text: 'urn:oasis:names:tc:opendocument:xmlns:text:1.0',
  table: 'urn:oasis:names:tc:opendocument:xmlns:table:1.0',
  fo: 'urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0',
  number: 'urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0',
};
const NS_DECL = [
  `xmlns:office="${NS.office}"`, `xmlns:style="${NS.style}"`, `xmlns:text="${NS.text}"`, `xmlns:table="${NS.table}"`,
  `xmlns:fo="${NS.fo}"`, `xmlns:number="${NS.number}"`, 'xmlns:dc="http://purl.org/dc/elements/1.1/"',
  'xmlns:meta="urn:oasis:names:tc:opendocument:xmlns:meta:1.0"', 'xmlns:of="urn:oasis:names:tc:opendocument:xmlns:of:1.2"',
].join(' ');

function mapOutsideStrings(s: string, fn: (part: string) => string): string {
  return s.split(/("(?:[^"]|"")*")/).map((p, i) => (i % 2 ? p : fn(p))).join('');
}

// ---------- konwersja formuł ----------
export function odfToExcel(f: string): string {
  f = f.replace(/^(of:|oooc:|ooow:)?=/, '');
  return mapOutsideStrings(f, (part) =>
    part
      .replace(/\[(\$?(?:'[^']+'|[^.\]:'\s]+)?)\.(\$?[A-Za-z]+\$?\d+)(?::(?:\$?(?:'[^']+'|[^.\]:'\s]+)?)?\.?(\$?[A-Za-z]+\$?\d+))?\]/g,
        (_m, sheet: string, a: string, b?: string) => {
          const sn = sheet.replace(/^\$/, '');
          const pre = sn ? (/^'/.test(sn) ? sn : /[^\p{L}\p{N}_]/u.test(sn) ? `'${sn}'` : sn) + '!' : '';
          return pre + a + (b ? ':' + b : '');
        })
      .replace(/;/g, ','),
  );
}
export function excelToOdf(f: string): string {
  const mapped = mapRefs(f, (sheet, c1, r1, c2, r2) => {
    const sp = sheet ? (/[^\p{L}\p{N}_]/u.test(sheet) ? `$'${sheet}'` : `$${sheet}`) : '';
    return `[${sp}.${c1}${r1}${c2 ? `:.${c2}${r2}` : ''}]`;
  });
  return 'of:=' + mapOutsideStrings(mapped, (p) => p.replace(/,/g, ';'));
}

// ---------- pomocnicze ----------
const A = (el: Element, ns: string, n: string) => el.getAttributeNS(ns, n);
function kids(el: Element): Element[] {
  const out: Element[] = [];
  for (let c = el.firstElementChild; c; c = c.nextElementSibling) out.push(c);
  return out;
}
const cmToPx = (v: string | null): number | null => {
  const m = /^([\d.]+)(cm|mm|in|pt)$/.exec(v ?? '');
  if (!m) return null;
  const n = parseFloat(m[1]);
  return Math.round(m[2] === 'cm' ? (n * 96) / 2.54 : m[2] === 'mm' ? (n * 96) / 25.4 : m[2] === 'in' ? n * 96 : (n * 96) / 72);
};

function dataStyleToFmt(el: Element): string {
  const parts: string[] = [];
  const lit = (t: string) => (t ? `"${t.replace(/"/g, '')}"` : '');
  for (const c of kids(el)) {
    if (c.namespaceURI !== NS.number) continue;
    const long = A(c, NS.number, 'style') === 'long';
    switch (c.localName) {
      case 'number': {
        const dec = parseInt(A(c, NS.number, 'decimal-places') ?? '0', 10) || 0;
        const grp = A(c, NS.number, 'grouping') === 'true';
        parts.push((grp ? '#,##0' : '0') + (dec ? '.' + '0'.repeat(dec) : ''));
        break;
      }
      case 'text': parts.push(lit(c.textContent ?? '')); break;
      case 'currency-symbol': parts.push(lit(c.textContent ?? '')); break;
      case 'day': parts.push(long ? 'dd' : 'd'); break;
      case 'month': parts.push(long ? 'mm' : 'm'); break;
      case 'year': parts.push(long ? 'yyyy' : 'yy'); break;
      case 'hours': parts.push('hh'); break;
      case 'minutes': parts.push('mm'); break;
      case 'seconds': parts.push('ss'); break;
      default: break;
    }
  }
  let code = parts.join('');
  if (el.localName === 'percentage-style' && !code.includes('%')) code += '%';
  return code.replace(/%"%"/g, '%').replace(/"%"/g, '%');
}

export async function importOds(data: ArrayBuffer | Uint8Array): Promise<Workbook> {
  const zip = await JSZip.loadAsync(data);
  const xml = await zip.file('content.xml')?.async('string');
  if (!xml) throw new Error('To nie jest poprawny plik ODS (brak content.xml).');
  const doc = new DOMParser().parseFromString(xml, 'application/xml');

  const stylesStr = await zip.file('styles.xml')?.async('string');
  const stylesDoc = stylesStr ? new DOMParser().parseFromString(stylesStr, 'application/xml') : null;
  const docs = stylesDoc ? [stylesDoc, doc] : [doc]; // LibreOffice trzyma style danych w styles.xml
  const dataFmts = new Map<string, string>();
  for (const d of docs) {
    for (const tag of ['number-style', 'percentage-style', 'currency-style', 'date-style', 'time-style']) {
      for (const e of Array.from(d.getElementsByTagNameNS(NS.number, tag))) {
        const n = A(e, NS.style, 'name');
        if (n) dataFmts.set(n, dataStyleToFmt(e));
      }
    }
  }
  const cellStyles = new Map<string, Style>();
  const colWidth = new Map<string, number>();
  for (const st of docs.flatMap((d) => Array.from(d.getElementsByTagNameNS(NS.style, 'style')))) {
    const name = A(st, NS.style, 'name');
    if (!name) continue;
    const fam = A(st, NS.style, 'family');
    if (fam === 'table-column') {
      const p = kids(st).find((k) => k.localName === 'table-column-properties');
      const w = cmToPx(p ? A(p, NS.style, 'column-width') : null);
      if (w) colWidth.set(name, w);
    } else if (fam === 'table-cell') {
      const s: Style = {};
      for (const p of kids(st)) {
        if (p.localName === 'text-properties') {
          const w = A(p, NS.fo, 'font-weight'); if (w === 'bold') s.b = true;
          if (A(p, NS.fo, 'font-style') === 'italic') s.i = true;
          const u = A(p, NS.style, 'text-underline-style'); if (u && u !== 'none') s.u = true;
          const c = A(p, NS.fo, 'color'); if (c && /^#[0-9a-f]{6}$/i.test(c)) s.color = c.toLowerCase();
        } else if (p.localName === 'table-cell-properties') {
          const bg = A(p, NS.fo, 'background-color'); if (bg && /^#[0-9a-f]{6}$/i.test(bg)) s.bg = bg.toLowerCase();
        } else if (p.localName === 'paragraph-properties') {
          const al = A(p, NS.fo, 'text-align');
          if (al === 'center') s.align = 'center'; else if (al === 'end' || al === 'right') s.align = 'right'; else if (al === 'start' || al === 'left') s.align = 'left';
        }
      }
      const ds = A(st, NS.style, 'data-style-name');
      if (ds && dataFmts.get(ds)) s.fmt = dataFmts.get(ds);
      cellStyles.set(name, s);
    }
  }

  const textOf = (cell: Element): string => {
    const ps = Array.from(cell.children).filter((c) => c.localName === 'p');
    const flat = (n: Node): string => {
      let s = '';
      for (let x = n.firstChild; x; x = x.nextSibling) {
        if (x.nodeType === 3) s += x.nodeValue;
        else if (x.nodeType === 1) {
          const e = x as Element;
          if (e.localName === 's') s += ' '.repeat(parseInt(A(e, NS.text, 'c') ?? '1', 10) || 1);
          else if (e.localName === 'tab') s += '\t';
          else if (e.localName === 'line-break') s += '\n';
          else s += flat(e);
        }
      }
      return s;
    };
    return ps.map(flat).join('\n');
  };

  const wb: Workbook = { sheets: [] };
  for (const t of Array.from(doc.getElementsByTagNameNS(NS.table, 'table'))) {
    if (t.parentElement?.localName === 'table-cell') continue;
    const sh: Sheet = newSheet(A(t, NS.table, 'name') ?? `Arkusz${wb.sheets.length + 1}`);
    wb.sheets.push(sh);
    let col = 0;
    const walkCols = (parent: Element) => {
      for (const c of kids(parent)) {
        if (c.localName === 'table-column') {
          const rep = Math.min(parseInt(A(c, NS.table, 'number-columns-repeated') ?? '1', 10) || 1, 200);
          const w = colWidth.get(A(c, NS.table, 'style-name') ?? '');
          for (let i = 0; i < rep; i++) { if (w) sh.colW[col] = w; col++; }
        } else if (c.localName === 'table-column-group' || c.localName === 'table-header-columns' || c.localName === 'table-columns') walkCols(c);
      }
    };
    walkCols(t);

    let r = 0;
    const walkRows = (parent: Element) => {
      for (const row of kids(parent)) {
        if (row.localName === 'table-row-group' || row.localName === 'table-header-rows' || row.localName === 'table-rows') { walkRows(row); continue; }
        if (row.localName !== 'table-row') continue;
        const rowRep = Math.min(parseInt(A(row, NS.table, 'number-rows-repeated') ?? '1', 10) || 1, 1000);
        const cells: { c: number; cell: Cell; rs: number; cs: number }[] = [];
        let c = 0;
        for (const ce of kids(row)) {
          if (ce.localName === 'covered-table-cell') { c += parseInt(A(ce, NS.table, 'number-columns-repeated') ?? '1', 10) || 1; continue; }
          if (ce.localName !== 'table-cell') continue;
          const rep = Math.min(parseInt(A(ce, NS.table, 'number-columns-repeated') ?? '1', 10) || 1, 200);
          const vt = A(ce, NS.office, 'value-type');
          const formula = A(ce, NS.table, 'formula');
          const style = cellStyles.get(A(ce, NS.table, 'style-name') ?? '');
          const cell: Cell = {};
          if (style && Object.keys(style).length) cell.s = { ...style };
          if (vt === 'float' || vt === 'currency') cell.v = Number(A(ce, NS.office, 'value'));
          else if (vt === 'percentage') { cell.v = Number(A(ce, NS.office, 'value')); cell.s = { ...cell.s, fmt: cell.s?.fmt ?? '0%' }; }
          else if (vt === 'boolean') cell.v = A(ce, NS.office, 'boolean-value') === 'true';
          else if (vt === 'date') {
            const d = A(ce, NS.office, 'date-value') ?? '';
            const ms = Date.parse(d.length === 10 ? d + 'T00:00:00Z' : d + 'Z');
            if (!Number.isNaN(ms)) { cell.v = dateToSerial(new Date(ms)); cell.s = { ...cell.s, fmt: cell.s?.fmt ?? 'dd.mm.yyyy' }; }
          } else if (vt === 'string') cell.v = A(ce, NS.office, 'string-value') ?? textOf(ce);
          else if (!vt) { const tx = textOf(ce); if (tx) cell.v = tx; }
          if (formula) cell.f = odfToExcel(formula);
          const has = cell.v !== undefined || cell.f !== undefined || cell.s;
          const cs = parseInt(A(ce, NS.table, 'number-columns-spanned') ?? '1', 10) || 1;
          const rs = parseInt(A(ce, NS.table, 'number-rows-spanned') ?? '1', 10) || 1;
          if (has) {
            const n = cell.v === undefined && cell.f === undefined ? Math.min(rep, 1) : rep;
            for (let i = 0; i < n; i++) cells.push({ c: c + i, cell: { ...cell, s: cell.s ? { ...cell.s } : undefined }, rs, cs });
          }
          c += rep;
        }
        const reps = cells.length ? rowRep : 1;
        for (let k = 0; k < reps; k++) {
          for (const x of cells) {
            sh.cells[key(r + k, x.c)] = { ...x.cell };
            if ((x.cs > 1 || x.rs > 1) && k === 0) sh.merges.push({ r1: r, c1: x.c, r2: r + x.rs - 1, c2: x.c + x.cs - 1 });
          }
        }
        r += rowRep;
      }
    };
    walkRows(t);
  }
  if (!wb.sheets.length) wb.sheets.push(newSheet('Arkusz1'));
  return wb;
}

// ======================= eksport =======================
function dateFmtToOdf(code: string): string {
  const out: string[] = [];
  const re = /yyyy|yy|mm|m|dd|d|hh|ss|[^ymdhs]+/gi;
  let prev = '';
  for (const tok of code.match(re) ?? []) {
    const t = tok.toLowerCase();
    if (t === 'yyyy') out.push('<number:year number:style="long"/>');
    else if (t === 'yy') out.push('<number:year/>');
    else if (t === 'dd') out.push('<number:day number:style="long"/>');
    else if (t === 'd') out.push('<number:day/>');
    else if (t === 'hh') out.push('<number:hours number:style="long"/>');
    else if (t === 'ss') out.push('<number:seconds number:style="long"/>');
    else if (t === 'mm' || t === 'm') {
      out.push(prev.includes(':') || out.some((x) => x.startsWith('<number:hours')) && !prev ? '<number:minutes number:style="long"/>' : `<number:month${t === 'mm' ? ' number:style="long"' : ''}/>`);
    } else out.push(`<number:text>${esc(tok)}</number:text>`);
    prev = tok;
  }
  return out.join('');
}

export async function exportOds(wb: Workbook): Promise<Uint8Array> {
  const ev = new Evaluator(wb);
  const cellStyleXml: string[] = [], dataStyleXml: string[] = [], colStyleXml: string[] = [];
  const styleIds = new Map<string, string>();
  const dataIds = new Map<string, string>();
  const colIds = new Map<number, string>();

  const dataStyle = (fmt: string): string => {
    let id = dataIds.get(fmt);
    if (id) return id;
    id = `N${dataIds.size + 1}`;
    dataIds.set(fmt, id);
    const f = parseFmt(fmt);
    if (f.kind === 'date') {
      dataStyleXml.push(`<number:date-style style:name="${id}">${dateFmtToOdf(f.date)}</number:date-style>`);
    } else {
      const num = `<number:number number:decimal-places="${f.dec}" number:min-integer-digits="1"${f.thousands ? ' number:grouping="true"' : ''}/>`;
      const pre = f.prefix ? `<number:text>${esc(f.prefix)}</number:text>` : '';
      const suf = f.suffix ? `<number:text>${esc(f.suffix)}</number:text>` : '';
      dataStyleXml.push(f.pct
        ? `<number:percentage-style style:name="${id}">${pre}${num}<number:text>%</number:text>${suf}</number:percentage-style>`
        : `<number:number-style style:name="${id}">${pre}${num}${suf}</number:number-style>`);
    }
    return id;
  };
  const cellStyle = (s?: Style): string | null => {
    if (!s || !Object.keys(s).length) return null;
    const k = JSON.stringify(s);
    let id = styleIds.get(k);
    if (id) return id;
    id = `ce${styleIds.size + 1}`;
    styleIds.set(k, id);
    const ds = s.fmt && s.fmt !== 'General' ? ` style:data-style-name="${dataStyle(s.fmt)}"` : '';
    const tp = [s.b ? 'fo:font-weight="bold"' : '', s.i ? 'fo:font-style="italic"' : '', s.u ? 'style:text-underline-style="solid" style:text-underline-width="auto" style:text-underline-color="font-color"' : '', s.color ? `fo:color="${s.color}"` : ''].filter(Boolean).join(' ');
    cellStyleXml.push(
      `<style:style style:name="${id}" style:family="table-cell" style:parent-style-name="Default"${ds}>` +
      (s.bg ? `<style:table-cell-properties fo:background-color="${s.bg}"/>` : '') +
      (s.align ? `<style:paragraph-properties fo:text-align="${s.align === 'right' ? 'end' : s.align === 'left' ? 'start' : 'center'}"/>` : '') +
      (tp ? `<style:text-properties ${tp}/>` : '') + `</style:style>`);
    return id;
  };
  const colStyle = (w: number): string => {
    let id = colIds.get(w);
    if (id) return id;
    id = `co${colIds.size + 1}`;
    colIds.set(w, id);
    colStyleXml.push(`<style:style style:name="${id}" style:family="table-column"><style:table-column-properties style:column-width="${((w * 2.54) / 96).toFixed(3)}cm" fo:break-before="auto"/></style:style>`);
    return id;
  };

  const tables = wb.sheets.map((sh, si) => {
    let maxR = -1, maxC = -1;
    for (const k of Object.keys(sh.cells)) { const [r, c] = k.split(',').map(Number); maxR = Math.max(maxR, r); maxC = Math.max(maxC, c); }
    for (const m of sh.merges) { maxR = Math.max(maxR, m.r2); maxC = Math.max(maxC, m.c2); }
    for (const c of Object.keys(sh.colW)) maxC = Math.max(maxC, Number(c));
    const covered = new Set<string>();
    const master = new Map<string, { rs: number; cs: number }>();
    for (const m of sh.merges) {
      master.set(key(m.r1, m.c1), { rs: m.r2 - m.r1 + 1, cs: m.c2 - m.c1 + 1 });
      for (let r = m.r1; r <= m.r2; r++) for (let c = m.c1; c <= m.c2; c++) if (r !== m.r1 || c !== m.c1) covered.add(key(r, c));
    }
    let x = `<table:table table:name="${esc(sh.name)}">`;
    for (let c = 0; c <= maxC; c++) x += `<table:table-column${sh.colW[c] ? ` table:style-name="${colStyle(sh.colW[c])}"` : ''}/>`;
    for (let r = 0; r <= maxR; r++) {
      x += '<table:table-row>';
      let gap = 0;
      const flushGap = () => { if (gap) { x += `<table:table-cell${gap > 1 ? ` table:number-columns-repeated="${gap}"` : ''}/>`; gap = 0; } };
      for (let c = 0; c <= maxC; c++) {
        const k = key(r, c);
        if (covered.has(k)) { flushGap(); x += '<table:covered-table-cell/>'; continue; }
        const cell = sh.cells[k];
        if (!cell) { gap++; continue; }
        flushGap();
        const st = cellStyle(cell.s);
        const sp = master.get(k);
        const attrs = (st ? ` table:style-name="${st}"` : '') + (sp ? `${sp.cs > 1 ? ` table:number-columns-spanned="${sp.cs}"` : ''}${sp.rs > 1 ? ` table:number-rows-spanned="${sp.rs}"` : ''}` : '');
        const f = cell.f !== undefined ? ` table:formula="${esc(excelToOdf(cell.f))}"` : '';
        const v = cell.f !== undefined ? ev.value(si, r, c) : cell.v ?? null;
        const pct = cell.s?.fmt && parseFmt(cell.s.fmt).pct;
        if (v === null) x += `<table:table-cell${attrs}${f}/>`;
        else if (isErr(v)) x += `<table:table-cell${attrs}${f} office:value-type="string" office:string-value=""><text:p>${esc((v as Err).code)}</text:p></table:table-cell>`;
        else if (typeof v === 'number') x += `<table:table-cell${attrs}${f} office:value-type="${pct ? 'percentage' : 'float'}" office:value="${v}"><text:p>${v}</text:p></table:table-cell>`;
        else if (typeof v === 'boolean') x += `<table:table-cell${attrs}${f} office:value-type="boolean" office:boolean-value="${v}"><text:p>${v ? 'TRUE' : 'FALSE'}</text:p></table:table-cell>`;
        else x += `<table:table-cell${attrs}${f} office:value-type="string" office:string-value="${esc(v)}"><text:p>${esc(v).replace(/\n/g, '</text:p><text:p>')}</text:p></table:table-cell>`;
      }
      flushGap();
      x += '</table:table-row>';
    }
    return x + '</table:table>';
  });

  const content = `<?xml version="1.0" encoding="UTF-8"?><office:document-content ${NS_DECL} office:version="1.3"><office:font-face-decls/>` +
    `<office:automatic-styles>${colStyleXml.join('')}${dataStyleXml.join('')}${cellStyleXml.join('')}</office:automatic-styles>` +
    `<office:body><office:spreadsheet>${tables.join('')}</office:spreadsheet></office:body></office:document-content>`;
  const styles = `<?xml version="1.0" encoding="UTF-8"?><office:document-styles ${NS_DECL} office:version="1.3"><office:styles>` +
    `<style:default-style style:family="table-cell"><style:text-properties style:font-name="Calibri" fo:font-family="Calibri" fo:font-size="11pt"/></style:default-style>` +
    `<style:style style:name="Default" style:family="table-cell"/></office:styles></office:document-styles>`;
  const manifest = `<?xml version="1.0" encoding="UTF-8"?><manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.3">` +
    `<manifest:file-entry manifest:full-path="/" manifest:version="1.3" manifest:media-type="application/vnd.oasis.opendocument.spreadsheet"/>` +
    `<manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/><manifest:file-entry manifest:full-path="styles.xml" manifest:media-type="text/xml"/></manifest:manifest>`;
  const zip = new JSZip();
  zip.file('mimetype', 'application/vnd.oasis.opendocument.spreadsheet', { compression: 'STORE' });
  zip.file('META-INF/manifest.xml', manifest);
  zip.file('content.xml', content);
  zip.file('styles.xml', styles);
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE', mimeType: 'application/vnd.oasis.opendocument.spreadsheet' });
}
