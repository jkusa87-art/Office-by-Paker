// XLSX: fragmentatory i osie czasu. Nie wyświetlamy ich, ale przy zapisie wracają do pliku.
// Odwołują się do numerów arkuszy, tabel i kolumn, które przy zapisie nadajemy od nowa – tu je poprawiamy.
import type PakerZip from '../io/paker-zip.mjs';
import type { Sheet, SlicerExt, Workbook } from './model';
import { readRels, writeParts, type ForeignObj, type ForeignRel } from './xlsx-foreign';
import { keepPart, partText } from './xlsx-extra';

const R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
// rozszerzenia skoroszytu: pamięci fragmentatorów i osi czasu oraz ich własne pamięci tabel przestawnych
const BOOK = ['{BBE1A952-AA13-448e-AADC-164F8A28A991}', '{46BE6895-7355-4a93-B00E-2C351335B9C9}', '{79F54976-1DA5-4618-B147-4CDE4B953A38}', '{D0CA8CA8-9F24-4464-BF8E-62219DCF47F9}', '{A2CB5862-8E78-49c6-8D9D-AF26E26ADB89}', '{841E416B-1EF1-43b6-AB56-02D37102CBD5}'];
// rozszerzenia arkusza: fragmentatory tabel przestawnych, fragmentatory tabel, osie czasu
const SHEET = ['{A8765BA9-456A-4dab-B4F3-ACF838C121DE}', '{3A4CF648-6AED-40f4-86FF-DC5316D8AED3}', '{7E03D99C-DC04-49d9-9315-930204A7B6E9}'];
const parse = (s: string) => new DOMParser().parseFromString(s, 'application/xml');
const ser = (n: Node) => new XMLSerializer().serializeToString(n);
const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const all = (e: Element | Document, ...names: string[]) => Array.from(e.getElementsByTagName('*')).filter((x) => names.includes(x.localName));
const text = (d: Document) => HEAD + ser(d.documentElement);
const isCache = (type: string) => /\/(slicerCache|timelineCache)$/.test(type);

async function readExts(zip: PakerZip, root: Element, rels: ForeignRel[], uris: string[], wb: Workbook, type: (p: string) => string): Promise<SlicerExt[]> {
  const out: SlicerExt[] = [], list = Array.from(root.children).find((e) => e.localName === 'extLst');
  for (const ext of Array.from(list?.children ?? [])) {
    if (!uris.some((u) => u.toLowerCase() === (ext.getAttribute('uri') ?? '').toLowerCase())) continue;
    const used: SlicerExt['rels'] = {};
    for (const e of Array.from(ext.getElementsByTagName('*'))) {
      const id = e.getAttributeNS(R_NS, 'id'), to = id && rels.find((r) => r.id === id && !r.external); if (!to) continue;
      await keepPart(zip, to.target, wb, type);
      if (wb.parts?.[to.target]) used[id] = { path: to.target, type: to.type };
    }
    if (Object.keys(used).length) out.push({ xml: ser(ext), rels: used });
  }
  return out;
}
export async function readBookSlicers(zip: PakerZip, root: Element, wb: Workbook, type: (p: string) => string) {
  const list = await readExts(zip, root, await readRels(zip, 'xl/workbook.xml'), BOOK, wb, type);
  if (list.some((e) => Object.values(e.rels).some((r) => isCache(r.type)))) wb.slicers = list;
}
export async function readSheetSlicers(zip: PakerZip, path: string, root: Element, sh: Sheet, wb: Workbook, type: (p: string) => string) {
  const rels = await readRels(zip, path);
  if (!rels.some((r) => /\/(slicer|timeline)$/.test(r.type))) return;
  const list = wb.slicers ? await readExts(zip, root, rels, SHEET, wb, type) : [];
  if (list.length) sh.slicers = list;
  // Bez pamięci albo z zewnętrzną bazą danych nie da się ich odtworzyć.
  const olap = (wb.slicers ?? []).some((e) => Object.values(e.rels).some((r) => isCache(r.type) && all(parse(partText(wb.parts![r.path])), 'olap').length));
  if ((!list.length || olap) && !wb.lost?.includes('fragmentatory')) (wb.lost ??= []).push('fragmentatory');
}

/** Nazwa fragmentatora albo osi czasu w zachowanym rysunku. */
export function slicerShape(xml: string): string | undefined {
  if (!/slicer/i.test(xml)) return undefined;
  const e = all(parse(xml), 'slicer', 'timeslicer').find((x) => x.hasAttribute('name')); return e?.getAttribute('name') ?? undefined;
}

export interface SlicerPlan {
  shape: (f: ForeignObj) => boolean; deadNames: Set<string>; pivotCaches: string[];
  sheetExt: (si: number, linkRels: string[]) => string; book: (cacheIds: Map<string, string>) => { rels: string; xml: string }; write: (zip: PakerZip, ct: string[]) => void;
}
/** Ustala, które fragmentatory mają jeszcze swoją tabelę i rysunek, i przygotowuje je do zapisu. */
export function planSlicers(wb: Workbook): SlicerPlan | undefined {
  if (!wb.slicers?.length && !wb.sheets.some((s) => s.foreign?.some((f) => slicerShape(f.xml) !== undefined))) return undefined;
  const parts = wb.parts ?? {}, files = new Map<string, string>(), caches = new Map<string, { path: string; table: boolean }>(), deadNames = new Set<string>();
  const tables = wb.sheets.flatMap((s) => s.tables ?? []);
  for (const r of (wb.slicers ?? []).flatMap((e) => Object.values(e.rels))) {
    if (!isCache(r.type) || !parts[r.path]) continue;
    const doc = parse(partText(parts[r.path])), name = doc.documentElement.getAttribute('name') ?? ''; if (!name) continue;
    deadNames.add(name);
    if (all(doc, 'olap').length) continue;
    const pivots = all(doc, 'pivotTable'), table = all(doc, 'tableSlicerCache')[0]; let live = true, edited = false;
    if (table) {
      const ti = tables.findIndex((t) => t.srcId !== undefined && String(t.srcId) === table.getAttribute('tableId')), t = tables[ti];
      const col = t && Object.entries(t.colId ?? {}).find(([i, id]) => String(id) === table.getAttribute('column') && t.cols[Number(i)] !== undefined);
      if (!col) live = false;
      else { table.setAttribute('tableId', String(ti + 1)); table.setAttribute('column', String(Number(col[0]) + 1)); doc.documentElement.setAttribute('sourceName', t.cols[Number(col[0])]); edited = true; }
    } else if (pivots.length) {
      for (const p of pivots) {
        const si = wb.sheets.findIndex((s) => s.tabId !== undefined && s.tabId === p.getAttribute('tabId'));
        const here = si >= 0 && wb.sheets[si].pivots?.some((x) => parts[x.path] && parse(partText(parts[x.path])).documentElement.getAttribute('name') === p.getAttribute('name'));
        if (here) p.setAttribute('tabId', String(si + 1)); else p.remove();
      }
      edited = true; live = all(doc, 'pivotTable').length > 0;
    }
    if (live) { caches.set(name, { path: r.path, table: !!table }); files.set(r.path, edited ? text(doc) : partText(parts[r.path])); }
  }
  // Fragmentator bez rysunku albo rysunek bez fragmentatora psuje plik, więc zapisujemy tylko pełne pary.
  const shown = new Set<string>(), usedCaches = new Set<string>();
  for (const sh of wb.sheets) {
    const drawn = new Set((sh.foreign ?? []).map((f) => slicerShape(f.xml)).filter((n): n is string => n !== undefined));
    for (const r of (sh.slicers ?? []).flatMap((e) => Object.values(e.rels))) {
      if (!parts[r.path]) continue;
      const doc = parse(partText(parts[r.path])), items = Array.from(doc.documentElement.children).filter((e) => e.localName === 'slicer' || e.localName === 'timeline');
      let left = 0;
      for (const e of items) {
        const name = e.getAttribute('name') ?? '', cache = e.getAttribute('cache') ?? '';
        if (caches.has(cache) && drawn.has(name)) { left++; shown.add(name); usedCaches.add(cache); } else e.remove();
      }
      if (left) files.set(r.path, left === items.length ? partText(parts[r.path]) : text(doc));
    }
  }
  for (const [name, c] of [...caches]) if (usedCaches.has(name)) deadNames.delete(name); else { caches.delete(name); files.delete(c.path); }
  const withPivot = [...caches.values()].some((c) => !c.table);
  const rewrite = (list: SlicerExt[], id: (r: { path: string; type: string }) => string | undefined) => list.map((x) => {
    const ext = parse(x.xml).documentElement; let left = 0;
    for (const e of Array.from(ext.getElementsByTagName('*'))) {
      const old = e.getAttributeNS(R_NS, 'id'); if (old === null) continue;
      const to = x.rels[old] && id(x.rels[old]); if (to) { e.setAttributeNS(R_NS, e.getAttributeNodeNS(R_NS, 'id')!.name, to); left++; } else e.remove();
    }
    // przedrostek „r” jest zadeklarowany w korzeniu arkusza i skoroszytu; inne programy szukają właśnie jego
    return left ? ser(ext).replace(new RegExp(`\\sxmlns:[\\w.-]+="${R_NS}"`, 'g'), '').replace(/\s[\w.-]+:id="(rId[FC]\d+)"/g, ' r:id="$1"') : '';
  }).join('');
  const rel = (id: string, r: { path: string; type: string }) => `<Relationship Id="${id}" Type="${esc(r.type)}" Target="/${esc(r.path)}"/>`;
  const pivotPaths = withPivot ? [...new Set((wb.slicers ?? []).flatMap((e) => Object.values(e.rels)).filter((r) => r.type.endsWith('/pivotCacheDefinition') && parts[r.path]).map((r) => r.path))] : [];
  return {
    shape: (f) => { const n = slicerShape(f.xml); return n === undefined || shown.has(n); }, deadNames, pivotCaches: pivotPaths,
    sheetExt(si, linkRels) {
      let n = 0; return rewrite(wb.sheets[si].slicers ?? [], (r) => { if (!files.has(r.path)) return undefined; const id = `rIdF${++n}`; linkRels.push(rel(id, r)); return id; });
    },
    book(cacheIds) {
      let rels = '', n = 0; const ids = new Map(cacheIds);
      const xml = rewrite(wb.slicers ?? [], (r) => {
        if (!files.has(r.path) && !pivotPaths.includes(r.path)) return undefined;
        let id = ids.get(r.path); if (!id) { id = `rIdF${++n}`; ids.set(r.path, id); rels += rel(id, r); } return id;
      });
      return { rels, xml };
    },
    write(zip, ct) {
      const list = [...files].map(([path, data]) => ({ ...parts[path], data: btoa(Array.from(new TextEncoder().encode(data), (b) => String.fromCharCode(b)).join('')) }));
      writeParts(zip, list, (p) => p, ct);
    },
  };
}
