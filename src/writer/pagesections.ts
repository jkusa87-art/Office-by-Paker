// Strony pionowe i poziome w jednym dokumencie: fragment z własnym ułożeniem kartki zaczyna się i kończy na nowej stronie.
import { Node, type Editor } from '@tiptap/core';
import { Fragment, type Node as PMNode } from '@tiptap/pm/model';
import { NodeSelection, TextSelection } from '@tiptap/pm/state';
import { cmToPx, pageH, pageW, sectionPage, validDims, type PageSetup } from '../io/page';
import { columnCuts, columnSize, measureBlocks, paginate, paperScale, rowSpace, wrapsColumns } from './pagination';
import { insertPageBreak } from './nodes';

export const WriterDocument = Node.create({ name: 'doc', topNode: true, content: '(block | pageSection)+' });

export const PageSection = Node.create({
  name: 'pageSection', content: 'block+', defining: true, isolating: true,
  addAttributes() { return { land: { default: true, rendered: false }, dims: { default: null, rendered: false } }; },
  parseHTML() { return [{ tag: 'div[data-page-sect]', getAttrs: (el) => {
    const e = el as HTMLElement;
    return { land: e.getAttribute('data-orient') !== 'portrait', dims: validDims(e.getAttribute('data-dims')) };
  } }]; },
  renderHTML({ node }) { return ['div', { 'data-page-sect': '', 'data-orient': node.attrs.land ? 'landscape' : 'portrait', ...(node.attrs.dims ? { 'data-dims': node.attrs.dims } : {}), class: 'page-sect' }, 0]; },
});

const isSection = (n: PMNode | null | undefined) => n?.type.name === 'pageSection';
const plainBreak = (n: PMNode | null | undefined) => n?.type.name === 'pageBreak' && !n.attrs.title;

/** Ułożenie strony, na której stoi kursor. */
export function sectionAt(editor: Editor): PMNode | null {
  const { $from } = editor.state.selection;
  const n = $from.depth ? $from.node(1) : $from.nodeAfter;
  return isSection(n) ? n! : null;
}

/** Zaznaczone akapity (albo blok z kursorem) na stronach pionowych lub poziomych; `baseLand` to ułożenie reszty dokumentu. */
export function setOrientation(editor: Editor, land: boolean, baseLand: boolean): boolean {
  if (!editor.isEditable || editor.isDestroyed) return false;
  const { state } = editor, { doc, schema } = state, { $from, $to } = state.selection;
  const first = Math.min($from.index(0), doc.childCount - 1);
  let last = $to.depth ? $to.index(0) : Math.max(first, $to.index(0) - 1);
  if (last > first && $to.depth === 1 && $to.parent.isTextblock && $to.parentOffset === 0) last--;
  let from = 0; for (let i = 0; i < first; i++) from += doc.child(i).nodeSize;
  const picked: PMNode[] = []; let to = from;
  for (let i = first; i <= last; i++) { picked.push(doc.child(i)); to += doc.child(i).nodeSize; }
  const anchor = state.selection.from;
  // Kursor w jednym takim fragmencie zmienia cały fragment.
  if (picked.length === 1 && isSection(picked[0])) {
    const n = picked[0]!; if (n.attrs.land === land) return false;
    const tr = state.tr;
    if (land === baseLand) { tr.replaceWith(from, to, n.content); tr.setSelection(TextSelection.near(tr.doc.resolve(Math.max(0, anchor - 1)))); }
    else tr.setNodeMarkup(from, undefined, { land, dims: null });
    editor.view.dispatch(tr.scrollIntoView()); return true;
  }
  const flat = picked.flatMap((n) => { if (!isSection(n)) return [n]; const inner: PMNode[] = []; n.content.forEach((c) => { inner.push(c); }); return inner; });
  if (land === baseLand) {
    if (!picked.some(isSection)) return false;
    editor.view.dispatch(state.tr.replaceWith(from, to, flat).scrollIntoView()); return true;
  }
  // Strona tytułowa z podziałem ma własne zasady, więc do fragmentu nie wchodzi.
  if (flat.some((n) => n.type.name === 'pageBreak' && n.attrs.title)) return false;
  while (plainBreak(flat[0])) flat.shift();
  while (plainBreak(flat[flat.length - 1])) flat.pop();
  if (!flat.length) return false;
  // Zwykły podział tuż obok jest zbędny: nowe ułożenie i tak zaczyna stronę.
  if (first > 0 && plainBreak(doc.child(first - 1))) from -= doc.child(first - 1).nodeSize;
  if (last + 1 < doc.childCount && plainBreak(doc.child(last + 1))) to += doc.child(last + 1).nodeSize;
  const node = schema.nodes.pageSection!.create({ land, dims: null }, Fragment.fromArray(flat));
  const tr = state.tr.replaceWith(from, to, node);
  tr.setSelection(TextSelection.near(tr.doc.resolve(Math.min(tr.doc.content.size, Math.max(from + 2, anchor + 1)))));
  editor.view.dispatch(tr.scrollIntoView()); return true;
}

/** Nowa pusta strona w wybranym ułożeniu, za bieżącym blokiem. */
export function insertOrientedPage(editor: Editor, land: boolean, baseLand: boolean): boolean {
  if (!editor.isEditable || editor.isDestroyed) return false;
  const here = sectionAt(editor);
  if ((here ? here.attrs.land : baseLand) === land) return insertPageBreak(editor);
  const { state } = editor, { selection, schema, tr } = state, { $from } = selection;
  const pos = $from.depth ? $from.after(1) : selection instanceof NodeSelection ? selection.to : tr.doc.content.size;
  const next = tr.doc.resolve(pos).nodeAfter, empty = () => schema.nodes.paragraph!.create();
  let target = pos + 1;
  if (land === baseLand) {
    // Za fragmentem stoi już strona w ułożeniu dokumentu: dalszy tekst zaczyna następną.
    const more = next && !isSection(next) && !(next === tr.doc.lastChild && next.type.name === 'paragraph' && !next.content.size);
    if (!next || isSection(next) || more) tr.insert(pos, more ? [empty(), schema.nodes.pageBreak!.create()] : [empty()]);
  } else {
    const from = $from.depth === 1 && $from.parent.type.name === 'paragraph' && !$from.parent.content.size && tr.doc.childCount > 1 ? $from.before(1) : pos;
    const to = plainBreak(next) ? pos + next!.nodeSize : pos;
    tr.replaceWith(from, to, schema.nodes.pageSection!.create({ land, dims: null }, [empty()]));
    target = from + 2;
  }
  tr.setSelection(TextSelection.near(tr.doc.resolve(target))).scrollIntoView();
  editor.view.dispatch(tr); editor.view.focus(); return true;
}

export const sectionElements = (doc: HTMLElement) => Array.from(doc.children).filter((el): el is HTMLElement => el.hasAttribute('data-page-sect'));
const pageOf = (el: HTMLElement, page: PageSetup) => sectionPage(page, { land: el.getAttribute('data-orient') !== 'portrait', dims: el.getAttribute('data-dims') });

/** Druk: każde ułożenie ma własną nazwaną stronę, a nagłówek i stopka przechodzą ze strony podstawowej. */
export function sectionPrintCss(doc: HTMLElement, page: PageSetup, margins: (p: PageSetup) => string): string {
  const seen = new Map<string, string>();
  for (const el of sectionElements(doc)) {
    const orient = el.getAttribute('data-orient') ?? 'landscape', dims = validDims(el.getAttribute('data-dims')), key = orient + '|' + (dims ?? '');
    if (seen.has(key)) continue;
    const p = pageOf(el, page), name = 'obp-sect' + (seen.size + 1);
    seen.set(key, `@page ${name} { size:${pageW(p)}cm ${pageH(p)}cm; ${margins(p)} } .doc > .page-sect[data-orient="${orient}"]${dims ? `[data-dims="${dims}"]` : ':not([data-dims])'}, .print-sections > section > .page-sect[data-orient="${orient}"]${dims ? `[data-dims="${dims}"]` : ':not([data-dims])'} { page:${name}; }`);
  }
  return [...seen.values()].join(' ');
}

const GAP = 18; // odstęp między kartkami o różnym ułożeniu, w pikselach
export interface Paper { page: PageSetup; top: number; bottom: number; left: number; lines: [number, number][]; /** Początki kolejnych stron tej kartki, licząc od jej góry. */ pages: number[] }
export interface SheetLayout { width: number; padding: [number, number, number, number]; height: number; cuts: { top: number; turn: boolean }[]; papers: Paper[]; rules: string[] }

const sidePads = (width: number, p: PageSetup): [number, number] => {
  const edge = (width - cmToPx(pageW(p))) / 2; return [edge + cmToPx(p.ml), edge + cmToPx(p.mr)];
};
/** Szerokość widoku i marginesy strony z kursorem (dla linijki). */
export function mixedGeometry(doc: HTMLElement, page: PageSetup, here: { land: boolean; dims: string | null } | null) {
  const width = Math.max(cmToPx(pageW(page)), ...sectionElements(doc).map((el) => cmToPx(pageW(pageOf(el, page)))));
  const pad = sidePads(width, page), own = here ? sidePads(width, sectionPage(page, here)) : pad;
  return { width, pad, own };
}

/** Układa kartki o różnym ułożeniu jedna pod drugą. Treść zostaje bez zmian: odstępy i marginesy to same reguły CSS. */
export function layoutSections(doc: HTMLElement, sheet: HTMLElement, style: HTMLStyleElement, page: PageSetup): SheetLayout {
  const scope = '#sheet .doc', children = Array.from(doc.children) as HTMLElement[];
  const { width, pad: base } = mixedGeometry(doc, page, null);
  const runs: { el: HTMLElement | null; from: number; to: number; page: PageSetup }[] = [];
  children.forEach((el, i) => {
    if (el.hasAttribute('data-page-sect')) runs.push({ el, from: i, to: i + 1, page: pageOf(el, page) });
    else if (runs.length && !runs[runs.length - 1]!.el) runs[runs.length - 1]!.to = i + 1;
    else runs.push({ el: null, from: i, to: i + 1, page });
  });
  const mt0 = cmToPx(runs[0]!.page.mt), lastPage = runs[runs.length - 1]!.page;
  sheet.style.width = width + 'px'; sheet.style.setProperty('--paper-width', width + 'px');
  sheet.style.padding = `${mt0}px ${base[1]}px ${cmToPx(lastPage.mb)}px ${base[0]}px`;
  const rules = runs.filter((r) => r.el).map((r) => { const own = sidePads(width, r.page); return `${scope} > :nth-child(${r.from + 1}){margin-left:${own[0] - base[0]}px;margin-right:${own[1] - base[1]}px}`; });
  const apply = (all: string[]) => { style.textContent = `@media screen { ${all.join('')} }`; };
  // Ręczny podział tuż przy zmianie ułożenia nie tworzy pustej kartki.
  const spans = runs.map((r, k) => {
    let a = r.from, z = r.to;
    if (r.el) return { from: a, to: z };
    const manual = (i: number) => children[i]!.hasAttribute('data-page-break');
    if (k) while (a < z - 1 && manual(a)) a++;
    if (runs[k + 1]) while (z > a + 1 && manual(z - 1)) z--;
    return { from: a, to: z };
  });
  // W dokumencie z kolumnami zwykłe strony układają się w kolumnach, a fragmenty z własnym ułożeniem stoją między nimi.
  const columns = new Map<number, number[]>(); let rows = 0;
  if (page.cols > 1) {
    const plain = runs.flatMap((r, k) => (r.el ? [] : [k])), H = cmToPx(pageH(page)) - cmToPx(page.mt) - cmToPx(page.mb);
    rows = wrapsColumns() ? columnSize(H) : 0;
    columnCuts(doc, H, rules, apply, plain.map((k) => spans[k]!)).forEach((c, i) => columns.set(plain[i]!, c));
  }
  apply(rules);
  const top = measureBlocks(doc, sheet), cuts: SheetLayout['cuts'] = [], papers: Paper[] = [], added: string[] = [];
  // `start`: gdzie treść ma stać na kartce, `flow0`: gdzie stoi w układzie przeglądarki; różnicę wyrównuje samo przesunięcie.
  let start = 0, flow0 = 0;
  const aligned: { rule: number; el: HTMLElement; child: number; space: number; shift: number }[] = [];
  runs.forEach((r, k) => {
    const mt = cmToPx(r.page.mt), mb = cmToPx(r.page.mb), H = Math.max(1, cmToPx(pageH(r.page)) - mt - mb), next = runs[k + 1];
    const flow = r.el ? top[r.from]!.top : k ? top[r.from - 1]!.bottom : 0;
    const all = r.el ? measureBlocks(r.el, sheet) : top.slice(r.from, r.to), offset = r.el ? 0 : r.from;
    const a = r.el ? 0 : spans[k]!.from - offset, z = r.el ? all.length : spans[k]!.to - offset;
    const blocks = all.slice(a, z).map((b) => ({ ...b, top: b.top - flow, bottom: b.bottom - flow, starts: b.starts && ((h: number) => b.starts!(h).map((y) => y - flow)) }));
    const inColumns = columns.get(k), got = inColumns ? { cuts: inColumns, gaps: [] } : paginate(blocks, H);
    for (const { index, size } of got.gaps) {
      const b = blocks[index]!, path = r.el ? `${scope} > :nth-child(${r.from + 1}) > :nth-child(${index + a + 1})` : `${scope} > :nth-child(${offset + index + a + 1})`;
      added.push(b.manual ? `${path}{height:${size + b.bottom - b.top}px}` : `${path}{padding-top:${size}px}`);
    }
    const grown = got.gaps.reduce((s, g) => s + g.size, 0), paperTop = start - mt, bottom = start + (got.cuts[got.cuts.length - 1] ?? 0) + H + mb;
    if (k) cuts.push({ top: mt0 + paperTop, turn: true });
    for (const c of got.cuts) cuts.push({ top: mt0 + start + c, turn: false });
    const used = Math.max(0, ...blocks.map((b) => b.bottom));
    const lines = inColumns ? [0, ...inColumns].map((c): [number, number] => [mt0 + start + c, mt0 + start + Math.min(c + H, Math.max(c, used))]) : [];
    papers.push({ page: r.page, top: mt0 + paperTop, bottom: mt0 + bottom, left: (width - cmToPx(pageW(r.page))) / 2, lines, pages: [0, ...got.cuts] });
    const shift = start - flow0;
    if (Math.abs(shift) > 0.01) added.push(`${scope} > :nth-child(n+${r.from + 1}):nth-child(-n+${r.to}){position:relative;top:${shift}px}`);
    if (!next) { if (shift < 0) added.push(`${scope}{margin-bottom:${shift}px}`); return; }
    const pad = r.el ? parseFloat(getComputedStyle(r.el).paddingBottom) || 0 : 0;
    const begin = bottom + GAP + cmToPx(next.page.mt), end = start + grown + (r.el ? top[r.from]!.bottom - pad : top[next.from]!.top) - flow;
    const flowEnd = end - shift, space = r.el && !next.el && rows ? rowSpace(flowEnd, rows) : Math.max(0, begin - end);
    if (r.el && !next.el && rows) aligned.push({ rule: added.length, el: r.el, child: r.from + 1, space, shift });
    added.push(r.el ? `${scope} > :nth-child(${r.from + 1}){padding-bottom:${space}px}` : `${scope} > :nth-child(${next.from + 1}){padding-top:${space}px}`);
    start = Math.max(begin, end); flow0 = flowEnd + space;
  });
  apply([...rules, ...added]);
  // Ułamki piksela w pomiarach potrafią zostawić przed kolumnami resztkę poprzedniego rzędu, więc odstęp poprawia rzeczywiste położenie.
  for (const { rule, el, child, space, shift } of aligned) {
    const y = (el.getBoundingClientRect().bottom - doc.getBoundingClientRect().top) / paperScale(doc) - shift, off = Math.round(y / rows) * rows + 0.1 - y;
    if (Math.abs(off) < 0.02) continue;
    added[rule] = `${scope} > :nth-child(${child}){padding-bottom:${Math.max(0, space + off)}px}`; apply([...rules, ...added]);
  }
  return { width, padding: [mt0, base[1], cmToPx(lastPage.mb), base[0]], height: papers[papers.length - 1]!.bottom, cuts, papers, rules };
}
