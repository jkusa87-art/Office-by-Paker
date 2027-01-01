// Obiekty rysunku, których nie umiemy wyświetlić (inne typy wykresów, kształty):
// przy odczycie XLSX zapamiętujemy je w całości, a przy zapisie odkładamy z powrotem.
import type PakerZip from '../io/paker-zip.mjs';
import type { Sheet } from './model';

export interface ForeignRel { id: string; type: string; target: string; external?: boolean }
export interface ForeignPart { path: string; type: string; data: string; rels: ForeignRel[] }
export interface ForeignObj { label: string; xml: string; ns: Record<string, string>; rels: ForeignRel[]; parts: ForeignPart[]; x: number; y: number; w: number; h: number }

const R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PR_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const parse = (s: string) => new DOMParser().parseFromString(s, 'application/xml');
const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const all = (el: Element) => [el, ...Array.from(el.getElementsByTagName('*'))];

const toB64 = (b: Uint8Array) => { let s = ''; for (let i = 0; i < b.length; i += 0x8000) s += String.fromCharCode(...b.subarray(i, i + 0x8000)); return btoa(s); };
const fromB64 = (s: string) => Uint8Array.from(atob(s), (c) => c.charCodeAt(0));

const relsPath = (p: string) => p.replace(/([^/]+)$/, '_rels/$1.rels');
const resolve = (from: string, target: string) => {
  if (target.startsWith('/')) return target.slice(1);
  const parts = from.split('/').slice(0, -1);
  for (const t of target.split('/')) { if (t === '..') parts.pop(); else if (t !== '.') parts.push(t); }
  return parts.join('/');
};

export async function readRels(zip: PakerZip, path: string): Promise<ForeignRel[]> {
  const x = await zip.file(relsPath(path))?.async('string');
  if (!x) return [];
  return Array.from(parse(x).getElementsByTagName('Relationship')).map((r) => {
    const external = r.getAttribute('TargetMode') === 'External', t = r.getAttribute('Target') ?? '';
    return { id: r.getAttribute('Id') ?? '', type: r.getAttribute('Type') ?? '', target: external ? t : resolve(path, t), ...(external ? { external } : {}) };
  });
}

/** Typ zawartości części archiwum według [Content_Types].xml. */
export async function partType(zip: PakerZip): Promise<(p: string) => string> {
  const ctXml = parse((await zip.file('[Content_Types].xml')?.async('string')) ?? '<Types/>');
  const over = new Map(Array.from(ctXml.getElementsByTagName('Override')).map((o) => [o.getAttribute('PartName'), o.getAttribute('ContentType')]));
  const def = new Map(Array.from(ctXml.getElementsByTagName('Default')).map((d) => [d.getAttribute('Extension')?.toLowerCase(), d.getAttribute('ContentType')]));
  return (p) => over.get('/' + p) ?? def.get(p.split('.').pop()?.toLowerCase()) ?? 'application/octet-stream';
}
/** Zapisuje części archiwum pod podanymi nazwami razem z ich relacjami. */
export function writeParts(zip: PakerZip, parts: ForeignPart[], name: (p: string) => string, ctParts: string[], extra = new Map<string, string[]>()) {
  const kept = new Map(parts.map((p) => [p.path, name(p.path)]));
  for (const p of parts) {
    const path = kept.get(p.path)!, more = extra.get(p.path) ?? [];
    zip.file(path, fromB64(p.data));
    if (p.rels.length || more.length) zip.file(relsPath(path), `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${PR_NS}">${p.rels.map((r) => `<Relationship Id="${esc(r.id)}" Type="${esc(r.type)}" Target="${esc(r.external ? r.target : '/' + (kept.get(r.target) ?? r.target))}"${r.external ? ' TargetMode="External"' : ''}/>`).join('')}${more.join('')}</Relationships>`);
    ctParts.push(`<Override PartName="/${esc(path)}" ContentType="${esc(p.type)}"/>`);
  }
}

/** Zbiera kotwicę rysunku razem ze wszystkimi częściami archiwum, do których prowadzi. */
export async function captureAnchor(zip: PakerZip, anchor: Element, drawRels: ForeignRel[], label: string, box: { x: number; y: number; w: number; h: number }): Promise<ForeignObj> {
  const used = new Set(all(anchor).flatMap((e) => Array.from(e.attributes).filter((a) => a.namespaceURI === R_NS).map((a) => a.value)));
  const wanted = drawRels.filter((r) => used.has(r.id));
  // Odwołania do części, których nie ma w pliku, pomijamy: inaczej Office uznałby zapisany plik za uszkodzony.
  const rels = wanted.filter((r) => r.external || zip.file(r.target));
  const typeOf = await partType(zip);
  const parts: ForeignPart[] = [], seen = new Set<string>();
  const queue = rels.filter((r) => !r.external).map((r) => r.target);
  while (queue.length) {
    const path = queue.shift()!;
    const file = zip.file(path);
    if (seen.has(path) || !file) continue;
    seen.add(path);
    const sub = await readRels(zip, path);
    parts.push({ path, type: typeOf(path), data: toB64(await file.async('uint8array')), rels: sub });
    queue.push(...sub.filter((r) => !r.external).map((r) => r.target));
  }
  const ns: Record<string, string> = {};
  for (const a of Array.from(anchor.ownerDocument.documentElement.attributes)) if (a.name.startsWith('xmlns:') || a.name === 'mc:Ignorable') ns[a.name] = a.value;
  const kept = new Set(rels.map((r) => r.id)), copy = anchor.cloneNode(true) as Element;
  for (const e of all(copy)) for (const a of Array.from(e.attributes)) if (a.namespaceURI === R_NS && a.value && !kept.has(a.value)) e.removeAttributeNode(a);
  return { label, xml: new XMLSerializer().serializeToString(copy), ns, rels, parts, ...box };
}

/** Po zmianie nazwy arkusza poprawia odwołania w formułach zachowanych wykresów. */
export function renameRefs(xml: string, renames: Map<string, string>): string {
  const names = new Map([...renames].map(([old,next])=>[old.toLowerCase(),next]));
  const unescapeXmlText = (text:string) => text.replace(/&(?:#x([0-9a-f]+)|#(\d+)|(amp|lt|gt|quot|apos));/gi,
    (raw,hex:string|undefined,dec:string|undefined,named:string|undefined)=>{
      if(named)return ({amp:'&',lt:'<',gt:'>',quot:'"',apos:"'"} as Record<string,string>)[named.toLowerCase()] ?? raw;
      const code=hex!==undefined?parseInt(hex,16):Number(dec);
      return Number.isInteger(code)&&code>0&&code<=0x10ffff&&!(code>=0xd800&&code<=0xdfff) ? String.fromCodePoint(code) : raw;
    });
  return xml.replace(/(<(?:[\w.-]+:)?f(?=[\s>])[^>]*>)([^<]*)(<\/)/g, (_m, open: string, encoded: string, close: string) => {
    const formula = unescapeXmlText(encoded);
    const out = formula.replace(/"(?:[^"]|"")*"|('(?:[^']|'')+'|[\p{L}_][\p{L}\p{N}_.]*)!/gu,
      (ref: string, name: string | undefined, offset: number) => {
        if(!name||(offset&&/[\p{L}\p{N}_.\]]/u.test(formula[offset-1])))return ref;
        const plain = name.replace(/^'|'$/g, '').replace(/''/g, "'");
        const next = names.get(plain.toLowerCase());
        return next === undefined ? ref : "'" + next.replace(/'/g,"''") + "'!";
      });
    // Preserve the original XML representation when nothing was changed.
    return open + (out===formula?encoded:esc(out)) + close;
  });
}

export interface ForeignCounter { n: number }

/** Dopisuje zachowane obiekty do archiwum; zwraca kotwice, relacje rysunku i potrzebne przestrzenie nazw. */
export function writeForeign(zip: PakerZip, list: ForeignObj[], counter: ForeignCounter, ctParts: string[], renames: Map<string, string>) {
  const anchors: string[] = [], rels: string[] = [], ns: Record<string, string> = {};
  let shapeId = 1000 + counter.n * 100;
  const relXml = (r: ForeignRel, id: string, target: string) => `<Relationship Id="${id}" Type="${esc(r.type)}" Target="${esc(target)}"${r.external ? ' TargetMode="External"' : ''}/>`;
  for (const obj of list) {
    const k = ++counter.n;
    Object.assign(ns, obj.ns);
    const renamed = new Map(obj.parts.map((p) => [p.path, p.path.replace(/(?:kept\d+_)*([^/]+)$/, `kept${k}_$1`)]));
    const target = (r: ForeignRel) => (r.external ? r.target : '/' + (renamed.get(r.target) ?? r.target));
    for (const p of obj.parts) {
      const path = renamed.get(p.path)!, bytes = fromB64(p.data);
      zip.file(path, renames.size && path.endsWith('.xml') ? renameRefs(new TextDecoder().decode(bytes), renames) : bytes);
      if (p.rels.length) zip.file(relsPath(path), `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${PR_NS}">${p.rels.map((r) => relXml(r, r.id, target(r))).join('')}</Relationships>`);
      ctParts.push(`<Override PartName="/${esc(path)}" ContentType="${esc(p.type)}"/>`);
    }
    const doc = parse(obj.xml);
    const ids = new Map(obj.rels.map((r, i) => [r.id, `rIdK${k}_${i + 1}`]));
    obj.rels.forEach((r) => rels.push(relXml(r, ids.get(r.id)!, target(r))));
    const shapes = new Map<string, string>(); // Choice i Fallback dzielą ten sam identyfikator
    for (const e of all(doc.documentElement)) {
      for (const a of Array.from(e.attributes)) if (a.namespaceURI === R_NS && ids.has(a.value)) a.value = ids.get(a.value)!;
      if (e.localName === 'cNvPr') { const old = e.getAttribute('id') ?? ''; if (!shapes.has(old)) shapes.set(old, String(++shapeId)); e.setAttribute('id', shapes.get(old)!); }
    }
    anchors.push(new XMLSerializer().serializeToString(doc.documentElement));
  }
  return { anchors, rels, ns };
}

const CHART_NAMES: Record<string, string> = {
  areaChart: 'obszarowy', area3DChart: 'obszarowy 3D', scatterChart: 'punktowy XY', doughnutChart: 'pierścieniowy', radarChart: 'radarowy',
  bubbleChart: 'bąbelkowy', barChart: 'słupkowy (poziomy lub skumulowany)', bar3DChart: 'kolumnowy 3D', lineChart: 'liniowy (skumulowany)', line3DChart: 'liniowy 3D',
  pie3DChart: 'kołowy 3D', ofPieChart: 'kołowy z wycinkiem', stockChart: 'giełdowy', surfaceChart: 'powierzchniowy', surface3DChart: 'powierzchniowy 3D',
  boxWhisker: 'pudełkowy', funnel: 'lejkowy', paretoLine: 'Pareto', sunburst: 'słonecznikowy', treemap: 'mapa drzewa', waterfall: 'kaskadowy', regionMap: 'mapa', clusteredColumn: 'histogram',
};
export function chartLabel(doc: Document): string {
  const els = all(doc.documentElement);
  const layouts = els.filter((e) => e.localName === 'series').map((e) => e.getAttribute('layoutId') ?? '');
  const kinds = layouts.includes('paretoLine') ? ['paretoLine'] : layouts.length ? [layouts[0]!] : els.filter((e) => /Chart$/.test(e.localName) && e.parentElement?.localName === 'plotArea').map((e) => e.localName);
  if (kinds.length > 1) return 'Wykres złożony';
  return `Wykres ${CHART_NAMES[kinds[0] ?? ''] ?? 'nieobsługiwany'}`;
}

export const hasForeign = (sheets: Sheet[]) => sheets.some((s) => s.foreign?.length);
