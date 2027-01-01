// Wzorce i układy slajdów z pliku PPTX: trzymamy je w całości i odkładamy przy zapisie, żeby żaden układ nie zginął.
import type PakerZip from '../io/paker-zip.mjs';
import { readRels, partType, writeParts, type ForeignPart, type ForeignRel } from '../sheets/xlsx-foreign';
import { newId, type Deck, type El, type Slide } from './model';
import { remapEnds } from './links';

export interface Layout { path: string; name: string; type: string; master: string; /** gotowy slajd z polami tego układu */ slide?: Slide }
export interface Template { parts: ForeignPart[]; masters: { path: string; id: string }[]; layouts: Layout[]; main: string; masterKey: string }
/** Stan slajdu po odczycie: dopóki nic się nie zmieni, zapisujemy oryginalne tło i widoczność wzorca. */
export interface SlideSource { hide?: boolean; hideXml?: boolean; bg?: string; bgXml?: string; laid?: number }

const P = 'http://schemas.openxmlformats.org/presentationml/2006/main', A = 'http://schemas.openxmlformats.org/drawingml/2006/main', R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const enc = (s: string) => { const b = new TextEncoder().encode(s); let o = ''; for (let i = 0; i < b.length; i += 0x8000) o += String.fromCharCode(...b.subarray(i, i + 0x8000)); return btoa(o); };
const dec = (s: string) => new TextDecoder().decode(Uint8Array.from(atob(s), (c) => c.charCodeAt(0)));
export const partText = (p: ForeignPart) => dec(p.data);
const parse = (s: string) => new DOMParser().parseFromString(s, 'application/xml');
const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const has = (r: ForeignRel, kind: string) => r.type.endsWith('/' + kind);

/** Skrót wyglądu obiektu z układu – po nim poznajemy, czy ktoś go zmienił na slajdzie. */
export function elKey(el: El): string {
  const { id: _i, lay: _l, grp: _g, sp: _s, ends: _e, ...rest } = el; void _i; void _e; void _l; void _g; void _s;
  const s = JSON.stringify(rest); let h = 5381;
  for (let i = 0; i < s.length; i++) h = ((h * 33) ^ s.charCodeAt(i)) >>> 0;
  return h.toString(36) + s.length.toString(36);
}
export const masterKey = (deck: Deck) => (deck.master ? deck.master.els.map(elKey).join() + '|' + (deck.master.bg ?? '') : '');

export async function readTemplate(zip: PakerZip, masters: { path: string; id: string }[]): Promise<Template | undefined> {
  const known = masters.filter((m) => zip.file(m.path)); if (!known.length) return undefined;
  const parts: ForeignPart[] = [], seen = new Set<string>(), queue = known.map((m) => m.path), typeOf = await partType(zip);
  const layouts: Layout[] = [];
  while (queue.length) {
    const path = queue.shift()!, file = zip.file(path);
    if (seen.has(path) || !file) continue;
    seen.add(path);
    const rels = await readRels(zip, path), type = typeOf(path), data = await file.async('base64');
    parts.push({ path, type, data, rels });
    queue.push(...rels.filter((r) => !r.external).map((r) => r.target));
  }
  for (const m of known) {
    const part = parts.find((p) => p.path === m.path)!, doc = parse(partText(part));
    const order = Array.from(doc.getElementsByTagNameNS(P, 'sldLayoutId')).map((e) => e.getAttributeNS(R, 'id'));
    const own = part.rels.filter((r) => has(r, 'slideLayout')).sort((a, b) => order.indexOf(a.id) - order.indexOf(b.id));
    for (const r of own) {
      const l = parts.find((p) => p.path === r.target); if (!l || layouts.some((x) => x.path === l.path)) continue;
      const root = parse(partText(l)).documentElement;
      layouts.push({ path: l.path, master: m.path, type: root.getAttribute('type') ?? '', name: root.getElementsByTagNameNS(P, 'cSld')[0]?.getAttribute('name')?.trim() || 'Układ ' + (layouts.length + 1) });
    }
  }
  return layouts.length ? { parts, masters: known, layouts, main: known[0].path, masterKey: '' } : undefined;
}

/** Slajd próbny z polami układu – odczytuje go ten sam kod co zwykłe slajdy, więc dziedziczy położenie i czcionki. */
export function probeXml(t: Template, layout: Layout, label: (kind: string) => string): string {
  const doc = parse(partText(t.parts.find((p) => p.path === layout.path)!));
  const shapes = Array.from(doc.getElementsByTagNameNS(P, 'sp')).flatMap((sp, i) => {
    const ph = sp.getElementsByTagNameNS(P, 'ph')[0], type = ph?.getAttribute('type') ?? 'obj';
    if (!ph || /^(dt|ftr|sldNum|hdr|pic|media|chart|tbl|dgm|clipArt|sldImg)$/.test(type)) return [];
    const attrs = ['type', 'idx', 'sz', 'orient'].map((n) => (ph.hasAttribute(n) ? ` ${n}="${esc(ph.getAttribute(n)!)}"` : '')).join('');
    return `<p:sp><p:nvSpPr><p:cNvPr id="${i + 2}" name="${esc(sp.getElementsByTagNameNS(P, 'cNvPr')[0]?.getAttribute('name') || 'Pole ' + (i + 1))}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph${attrs}/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>${esc(label(type))}</a:t></a:r></a:p></p:txBody></p:sp>`;
  });
  return `<p:sld xmlns:a="${A}" xmlns:r="${R}" xmlns:p="${P}"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>${shapes.join('')}</p:spTree></p:cSld></p:sld>`;
}

/** Slajd do wstawienia z wybranego układu. */
export function slideFrom(layout: Layout): Slide {
  const s: Slide = layout.slide ? JSON.parse(JSON.stringify(layout.slide)) : { els: [] };
  const ids = new Map<string, string>(); for (const e of s.els) { const id = newId(); ids.set(e.id, id); e.id = id; }
  remapEnds(s.els, ids);
  s.layout = layout.path; return s;
}
const role = (el: El) => { const t = el.ph?.type ?? 'obj'; return t === 'ctrTitle' ? 'title' : t === 'title' || t === 'dt' || t === 'ftr' || t === 'sldNum' ? t : 'body'; };
/** Zmienia układ istniejącego slajdu: pola przechodzą na nowe miejsca, treść i własne obiekty zostają. */
export function applyLayout(slide: Slide, layout: Layout): void {
  const next = slideFrom(layout), fresh = next.els.filter((e) => !e.lay), used = new Set<El>();
  const own = slide.els.filter((e) => !e.lay);
  for (const e of own) {
    if (!e.ph) continue;
    const to = fresh.find((f) => !used.has(f) && role(f) === role(e)); if (!to) { if (!/^(dt|ftr|sldNum)$/.test(e.ph.type ?? '')) delete e.ph; continue; }
    used.add(to); Object.assign(e, { x: to.x, y: to.y, w: to.w, h: to.h, ph: to.ph, anchor: to.anchor });
  }
  slide.els = [...next.els.filter((e) => e.lay), ...own, ...fresh.filter((f) => !used.has(f) && !own.some((e) => role(e) === 'title' && role(f) === 'title'))];
  slide.layout = layout.path; slide.src = next.src; slide.bg = next.bg; slide.hideMaster = next.hideMaster;
  if (next.bgImg) slide.bgImg = next.bgImg; else delete slide.bgImg;
}

export interface TemplateOut { layoutOf(slide: Slide): string; masterIds: string; masterRels: { id: string; target: string }[]; ct: string[] }
/** Odkłada wzorce, układy i motywy do archiwum. `redraw` podaje nowe obiekty wzorca, gdy użytkownik go zmienił. */
export function writeTemplate(zip: PakerZip, deck: Deck, redraw: (rels: string[]) => { shapes: string; bg: string }): TemplateOut {
  const t = deck.tpl!, parts = t.parts.map((p) => ({ ...p, rels: [...p.rels] }));
  const at = (path: string) => parts.find((p) => p.path === path)!;
  const layouts = [...t.layouts], ct: string[] = [];
  const main = at(t.main);
  if (deck.slides.some((s) => !layouts.some((l) => l.path === s.layout)) && !layouts.some((l) => l.type === 'blank' && l.master === t.main && l.name === 'Pusty')) {
    // Slajdy dodane w programie potrzebują pustego układu.
    let n = 1; while (parts.some((p) => p.path === `ppt/slideLayouts/slideLayout${n}.xml`)) n++;
    const path = `ppt/slideLayouts/slideLayout${n}.xml`, rid = 'rIdPusty';
    parts.push({ path, type: 'application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml', rels: [{ id: 'rId1', type: R + '/slideMaster', target: t.main }],
      data: enc(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sldLayout xmlns:a="${A}" xmlns:r="${R}" xmlns:p="${P}" type="blank" preserve="1"><p:cSld name="Pusty"><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>`) });
    const ids = [...parts.filter((p) => t.masters.some((m) => m.path === p.path)).flatMap((p) => Array.from(partText(p).matchAll(/<p:sldLayoutId\b[^>]*?\sid="(\d+)"/g), (m) => Number(m[1]))), ...t.masters.map((m) => Number(m.id) || 0), 2147483647];
    let xml = partText(main); const entry = `<p:sldLayoutId id="${Math.max(...ids) + 1}" r:id="${rid}"/>`;
    xml = xml.includes('</p:sldLayoutIdLst>') ? xml.replace('</p:sldLayoutIdLst>', entry + '</p:sldLayoutIdLst>') : xml;
    main.data = enc(xml); main.rels.push({ id: rid, type: R + '/slideLayout', target: path });
    layouts.push({ path, name: 'Pusty', type: 'blank', master: t.main });
  }
  const rawRels = new Map<string, string[]>();
  if (masterKey(deck) !== t.masterKey) {
    // Zmieniony wzorzec: zostają symbole zastępcze i style, a ozdoby i tło bierzemy z edytora.
    const extra: string[] = main.rels.map((r) => r.id), added: string[] = [], out = redraw(added), doc = parse(partText(main)); void extra;
    const c = doc.getElementsByTagNameNS(P, 'cSld')[0], tree = c?.getElementsByTagNameNS(P, 'spTree')[0];
    if (tree) {
      for (const e of Array.from(tree.children)) if (!/^(nvGrpSpPr|grpSpPr|extLst)$/.test(e.localName) && !e.getElementsByTagNameNS(P, 'ph').length) e.remove();
      const frag = (x: string) => Array.from(parse(`<x xmlns:a="${A}" xmlns:r="${R}" xmlns:p="${P}">${x}</x>`).documentElement.children).map((e) => doc.importNode(e, true));
      const anchor = Array.from(tree.children).find((e) => !/^(nvGrpSpPr|grpSpPr)$/.test(e.localName)) ?? null;
      for (const e of frag(out.shapes)) tree.insertBefore(e, anchor);
      Array.from(c.children).find((e) => e.localName === 'bg')?.remove();
      for (const e of frag(out.bg || '<p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>')) c.insertBefore(e, tree);
      // Identyfikatory nowych obiektów nie mogą powtarzać tych, które zostały.
      Array.from(tree.getElementsByTagNameNS(P, 'cNvPr')).forEach((e, i) => e.setAttribute('id', String(i + 1)));
      main.data = enc(new XMLSerializer().serializeToString(doc)); rawRels.set(main.path, added);
    }
  }
  // Slajdy mają własne pliki ppt/media i ppt/charts, więc zasoby wzorców dostają osobne nazwy.
  const name = (p: string) => (/^ppt\/(slideMasters|slideLayouts|theme)\//.test(p) ? p : p.replace(/(?:uklad_)*([^/]+)$/, 'uklad_$1'));
  writeParts(zip, parts, name, ct, rawRels);
  const blank = layouts.find((l) => l.type === 'blank' && l.name === 'Pusty') ?? layouts[0];
  return {
    layoutOf: (s) => (layouts.some((l) => l.path === s.layout) ? s.layout! : blank.path), ct,
    masterIds: t.masters.map((m, i) => `<p:sldMasterId id="${m.id}" r:id="rIdM${i + 1}"/>`).join(''),
    masterRels: t.masters.map((m, i) => ({ id: `rIdM${i + 1}`, target: '/' + m.path })),
  };
}
