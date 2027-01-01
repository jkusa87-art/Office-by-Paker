// Kształty z tekstem, wykresy, formanty (listy wyboru, pola wyboru, daty) i zachowane obiekty w edytorze dokumentu.
import { Extension, Mark, Node, type Editor } from '@tiptap/core';
import { NodeSelection, Plugin, TextSelection } from '@tiptap/pm/state';
import type { Node as PMNode } from '@tiptap/pm/model';
import type { EditorView } from '@tiptap/pm/view';
import { T } from '../i18n';
import { chartSvg, type ChartType } from '../sheets/chart';
import { chartToText, parseChartData } from '../sheets/chart-text';
import { EXTRA_SHAPES } from '../slides/shapes';
import { showCtxMenu, type CtxEntry } from '../ctxpopup';
import { dialog, toast } from '../ui';
import { esc } from '../io/util';
import { paperScale } from './pagination';
import { borderLineCss, controlInfo, controlWith, newControl, safeParaBorder, shapeSvg, type ChartNode, type ControlKind, type KeptNode, type ParaBorder, type ShapeData } from '../io/word-objects';

const json = <V>(raw: string | null): V | null => { try { const v = JSON.parse(raw ?? ''); return v && typeof v === 'object' ? v as V : null; } catch { return null; } };
const color = (c: unknown) => (typeof c === 'string' && /^#[0-9a-f]{6}$/i.test(c) ? c : undefined);
const num = (v: unknown, d: number, lo: number, hi: number) => (typeof v === 'number' && Number.isFinite(v) ? Math.min(hi, Math.max(lo, v)) : d);

// ---------- kształt
function shapeCss(s: ShapeData): { outer: string; inner: string } {
  const w = num(s.w, 200, 8, 3000), h = num(s.h, 80, 1, 3000), free = s.wrap === 'front' || s.wrap === 'behind';
  const turn = s.rot ? `;transform:rotate(${num(s.rot, 0, 0, 360)}deg)` : '';
  const outer = free ? 'position:relative;height:0;overflow:visible' : s.wrap === 'left' || s.wrap === 'right' ? 'height:0;overflow:visible' : `display:flex;justify-content:${s.align === 'center' ? 'center' : s.align === 'right' ? 'flex-end' : 'flex-start'};margin:4px 0`;
  const inner = `position:${free ? 'absolute' : 'relative'};width:${w}px;max-width:${free ? 'none' : '100%'};min-height:${h}px;box-sizing:border-box${turn}` +
    (free ? `;left:${num(s.x, 0, -3000, 3000)}px;top:${num(s.y, 0, -3000, 3000)}px;z-index:${s.wrap === 'behind' ? -1 : 3}` : s.wrap === 'left' ? ';float:left;margin:4px 12px 4px 0' : s.wrap === 'right' ? ';float:right;margin:4px 0 4px 12px' : '');
  return { outer, inner };
}
function shapeBg(s: ShapeData): string {
  const fill = color(s.fill) ?? 'none', line = color(s.line) ?? 'none', w = num(s.lineW, 0.75, 0, 60) * 96 / 72, dash = s.dash === 'dot' ? ` stroke-dasharray="${w} ${w * 1.5}"` : s.dash ? ` stroke-dasharray="${w * 4} ${w * 2}"` : '';
  const paint = `fill="${fill}" stroke="${line}" stroke-width="${w}"${dash} vector-effect="non-scaling-stroke"`, path = shapeSvg(s);
  const flip = s.fh || s.fv ? ` style="transform:scale(${s.fh ? -1 : 1},${s.fv ? -1 : 1})"` : '';
  const body = path && /^[MLCZ\d\s.,-]+$/.test(path) ? `<path d="${path}" ${paint}/>` : s.prst === 'ellipse' ? `<ellipse cx="50" cy="50" rx="50" ry="50" ${paint}/>` : `<rect width="100" height="100" ${s.prst === 'roundRect' ? 'rx="8" ry="12" ' : ''}${paint}/>`;
  return `<svg class="ws-bg" viewBox="0 0 100 100" preserveAspectRatio="none" aria-hidden="true"${flip}>${body}</svg>`;
}
const bodyCss = (s: ShapeData) => { const p = s.pad ?? [4.8, 9.6, 4.8, 9.6]; return `min-height:${num(s.h, 80, 1, 3000)}px;padding:${p.map((x) => num(x, 5, 0, 300) + 'px').join(' ')};box-sizing:border-box;display:flex;flex-direction:column;justify-content:${s.anchor === 'ctr' ? 'center' : s.anchor === 'b' ? 'flex-end' : 'flex-start'}${color(s.ink) ? ';color:' + s.ink : ''}`; };

export const WordShape = Node.create({
  name: 'wordShape', group: 'block', content: 'block+', defining: true, isolating: true, selectable: true, draggable: false,
  addAttributes() { return { s: { default: { prst: 'rect', w: 200, h: 80, wrap: 'none' }, rendered: false } }; },
  parseHTML() { return [{ tag: 'div[data-shape]', priority: 1000, contentElement: (el) => (el as HTMLElement).querySelector<HTMLElement>(':scope > [data-shape-in] > [data-shape-body]') ?? el as HTMLElement, getAttrs: (el) => { const s = json<ShapeData>((el as HTMLElement).getAttribute('data-shape')); return s ? { s: { ...s, w: num(s.w, 200, 1, 5000), h: num(s.h, 80, 1, 5000) } } : false; } }]; },
  renderHTML({ node }) {
    // Wydruk i HTML nie mają widoku edytora, więc obrys idzie do stylu: prostokąt i elipsa jako CSS, reszta jako obraz tła.
    const s = node.attrs.s as ShapeData, css = shapeCss(s), drawn = shapeSvg(s) || s.fh || s.fv;
    if (drawn) { const svg = shapeBg(s).replace('<svg class="ws-bg" viewBox="0 0 100 100"', '<svg xmlns="http://www.w3.org/2000/svg" viewBox="-1 -1 102 102"'); return ['div', { 'data-shape': JSON.stringify(s), style: css.outer }, ['div', { 'data-shape-in': '', style: `${css.inner};background:url('data:image/svg+xml,${encodeURIComponent(svg).replace(/'/g, '%27')}') 0 0/100% 100% no-repeat` }, ['div', { 'data-shape-body': '', style: bodyCss(s) }, 0]]]; }
    const edge = color(s.line) ? `;border:${num(s.lineW, 0.75, 0, 60)}pt ${s.dash === 'dot' ? 'dotted' : s.dash ? 'dashed' : 'solid'} ${s.line}` : '';
    return ['div', { 'data-shape': JSON.stringify(s), style: css.outer }, ['div', { 'data-shape-in': '', style: css.inner + (color(s.fill) ? `;background:${s.fill}` : '') + edge + (s.prst === 'ellipse' ? ';border-radius:50%' : '') }, ['div', { 'data-shape-body': '', style: bodyCss(s) }, 0]]];
  },
  addNodeView() {
    return ({ node, editor, getPos }) => {
      let cur = node;
      const dom = document.createElement('div'), box = document.createElement('div'), body = document.createElement('div'), tools = document.createElement('div');
      dom.className = 'wshape'; box.className = 'ws-box'; body.className = 'ws-body'; tools.className = 'ws-tools'; tools.contentEditable = 'false';
      tools.innerHTML = `<button type="button" data-ws="move" title="${esc(T('Przesuń'))}">✥</button><button type="button" data-ws="menu" title="${esc(T('Ustawienia kształtu'))}">⚙</button>`;
      const grip = document.createElement('i'); grip.className = 'ws-grip'; grip.dataset.ws = 'size'; grip.contentEditable = 'false'; grip.title = T('Zmień rozmiar');
      const paint = () => {
        const s = cur.attrs.s as ShapeData, css = shapeCss(s);
        dom.dataset.shape = '1'; dom.dataset.wrap = s.wrap; dom.style.cssText = css.outer; box.style.cssText = css.inner; body.style.cssText = bodyCss(s);
        box.querySelector('svg')?.remove(); box.insertAdjacentHTML('afterbegin', shapeBg(s)); if (s.alt) box.setAttribute('aria-label', s.alt); else box.removeAttribute('aria-label');
      };
      box.append(body, tools, grip); dom.append(box); paint();
      const at = () => { const p = typeof getPos === 'function' ? getPos() : undefined; return typeof p === 'number' ? p : null; };
      const patch = (p: Partial<ShapeData>) => { const pos = at(); if (pos === null || !editor.isEditable) return; editor.view.dispatch(editor.state.tr.setNodeMarkup(pos, undefined, { s: { ...(cur.attrs.s as ShapeData), ...p } })); };
      const press = (e: PointerEvent) => {
        const what = (e.target as HTMLElement).dataset.ws, pos = at(); if (!what || pos === null || !editor.isEditable || e.button !== 0) return;
        e.preventDefault(); e.stopPropagation();
        editor.view.dispatch(editor.state.tr.setSelection(NodeSelection.create(editor.state.doc, pos)));
        if (what === 'menu') { const r = tools.getBoundingClientRect(); shapeMenu(editor, r.left, r.bottom); return; }
        const s = cur.attrs.s as ShapeData, k = paperScale(box) || 1, x0 = e.clientX, y0 = e.clientY; let next: Partial<ShapeData> = {};
        const move = (ev: PointerEvent) => {
          const dx = (ev.clientX - x0) / k, dy = (ev.clientY - y0) / k;
          if (what === 'size') { next = { w: Math.round(Math.max(16, s.w + dx * (s.wrap === 'right' || s.align === 'right' ? -1 : 1))), h: Math.round(Math.max(8, s.h + dy)) }; box.style.width = next.w + 'px'; box.style.minHeight = body.style.minHeight = next.h + 'px'; }
          else if (s.wrap === 'front' || s.wrap === 'behind') { next = { x: Math.round((s.x ?? 0) + dx), y: Math.round((s.y ?? 0) + dy) }; box.style.left = next.x + 'px'; box.style.top = next.y + 'px'; }
          else if (Math.abs(dx) > 40) next = { wrap: dx > 0 ? 'right' : 'left', align: undefined };
        };
        const up = () => { document.removeEventListener('pointermove', move); document.removeEventListener('pointerup', up); document.removeEventListener('pointercancel', up); if (Object.keys(next).length) patch(next); else paint(); };
        document.addEventListener('pointermove', move); document.addEventListener('pointerup', up); document.addEventListener('pointercancel', up);
      };
      tools.addEventListener('pointerdown', press); grip.addEventListener('pointerdown', press);
      // Bez tego przeglądarka zaczyna przeciągać zaznaczony obiekt i przerywa zmianę rozmiaru.
      for (const el of [tools, grip]) for (const ev of ['mousedown', 'dragstart']) el.addEventListener(ev, (e) => e.preventDefault());
      return {
        dom, contentDOM: body,
        update: (n: PMNode) => { if (n.type !== cur.type) return false; const same = n.attrs.s === cur.attrs.s; cur = n; if (!same) paint(); return true; },
        selectNode: () => dom.classList.add('on'), deselectNode: () => dom.classList.remove('on'),
        ignoreMutation: (m: { type: string; target: globalThis.Node }) => m.type !== 'selection' && (!body.contains(m.target) || (m.target === body && m.type === 'attributes')),
        stopEvent: (e: Event) => tools.contains(e.target as globalThis.Node) || e.target === grip,
      };
    };
  },
  addKeyboardShortcuts() {
    return {
      // Esc zaznacza cały kształt, drugi raz wychodzi pod niego.
      Escape: () => { const { $from } = this.editor.state.selection; for (let d = $from.depth; d > 0; d--) if ($from.node(d).type.name === 'wordShape') return this.editor.commands.setNodeSelection($from.before(d)); return false; },
    };
  },
});
/** Zaznaczony kształt albo ten, w którym stoi kursor. */
export function currentShape(editor: Editor): { pos: number; node: PMNode } | null {
  const sel = editor.state.selection; if (sel instanceof NodeSelection && sel.node.type.name === 'wordShape') return { pos: sel.from, node: sel.node };
  for (let d = sel.$from.depth; d > 0; d--) if (sel.$from.node(d).type.name === 'wordShape') return { pos: sel.$from.before(d), node: sel.$from.node(d) };
  return null;
}
export function patchShape(editor: Editor, p: Partial<ShapeData>): boolean {
  const c = currentShape(editor); if (!c || !editor.isEditable) return false;
  const tr = editor.state.tr.setNodeMarkup(c.pos, undefined, { s: { ...c.node.attrs.s, ...p } });
  if (editor.state.selection instanceof NodeSelection) tr.setSelection(NodeSelection.create(tr.doc, c.pos));
  editor.view.dispatch(tr); return true;
}
const WRAPS: [string, Partial<ShapeData>][] = [
  ['We własnym wierszu, z lewej', { wrap: 'none', align: undefined }], ['We własnym wierszu, na środku', { wrap: 'none', align: 'center' }], ['We własnym wierszu, z prawej', { wrap: 'none', align: 'right' }],
  ['Z lewej, tekst opływa', { wrap: 'left', align: undefined }], ['Z prawej, tekst opływa', { wrap: 'right', align: undefined }], ['Przed tekstem', { wrap: 'front', align: undefined }], ['Za tekstem', { wrap: 'behind', align: undefined }],
];
export function shapeMenu(editor: Editor, x: number, y: number) {
  const c = currentShape(editor); if (!c) return; const s = c.node.attrs.s as ShapeData, root = editor.view.dom.closest<HTMLElement>('.writer')?.parentElement ?? document.body;
  const items: CtxEntry[] = [
    ['Wygląd kształtu…', () => void shapeSettings(editor, root)], '-',
    ...WRAPS.map(([label, p]): CtxEntry => [(p.wrap === s.wrap && p.align === s.align ? '✓ ' : '') + T(label), () => patchShape(editor, p)]), '-',
    ['Usuń kształt', () => { const now = currentShape(editor); if (now) editor.view.dispatch(editor.state.tr.delete(now.pos, now.pos + now.node.nodeSize)); }],
  ];
  showCtxMenu(x, y, items);
}
const ANCHORS: [string, ShapeData['anchor']][] = [['Do góry', undefined], ['Na środku', 'ctr'], ['Do dołu', 'b']];
export async function shapeSettings(editor: Editor, root: HTMLElement) {
  const c = currentShape(editor); if (!c) return; const s = c.node.attrs.s as ShapeData, cm = (px: number) => String(Math.round(px * 2.54 / 96 * 100) / 100).replace('.', ',');
  const r = await dialog(root, 'Kształt', [
    { label: 'Szerokość (cm)', value: cm(s.w) }, { label: 'Wysokość (cm)', value: cm(s.h) }, { label: 'Wypełnienie (#RRGGBB, puste = brak)', value: s.fill ?? '' }, { label: 'Linia (#RRGGBB, puste = brak)', value: s.line ?? '' },
    { label: 'Grubość linii (pt)', value: String(s.lineW ?? 0.75).replace('.', ',') }, { label: 'Tekst w pionie', value: ANCHORS.find((a) => a[1] === s.anchor)?.[0] ?? 'Do góry', options: ANCHORS.map((a) => a[0]) }, { label: 'Obrót (stopnie)', value: String(s.rot ?? 0) }, { label: 'Opis dla czytników ekranu', value: s.alt ?? '' },
  ]);
  if (!r || editor.isDestroyed || !editor.isEditable) return;
  const now = editor.state.doc.nodeAt(c.pos); if (now?.type.name !== 'wordShape') return;
  const n = (v: string) => Number(v.trim().replace(',', '.')), w = n(r[0]) * 96 / 2.54, h = n(r[1]) * 96 / 2.54, lw = n(r[4]), rot = ((n(r[6]) % 360) + 360) % 360, ok = (v: string) => !v.trim() || /^#[0-9a-f]{6}$/i.test(v.trim());
  if (!(w >= 8 && w <= 3000 && h >= 1 && h <= 3000) || !(lw >= 0 && lw <= 60) || !Number.isFinite(rot) || !ok(r[2]) || !ok(r[3])) { toast(root, 'Sprawdź wymiary, kolory (#RRGGBB) i grubość linii.'); return; }
  editor.view.dispatch(editor.state.tr.setNodeMarkup(c.pos, undefined, { s: { ...(now.attrs.s as ShapeData), w: Math.round(w), h: Math.round(h), fill: r[2].trim().toLowerCase() || undefined, line: r[3].trim().toLowerCase() || undefined, lineW: lw, anchor: ANCHORS.find((a) => a[0] === r[5])?.[1], rot: rot || undefined, alt: r[7].trim() || undefined } }));
}
/** Wstawia blok pod bieżącym akapitem najwyższego poziomu (albo w komórce tabeli). */
function insertBlock(editor: Editor, node: PMNode): boolean {
  if (!editor.isEditable || editor.isDestroyed) return false;
  const { $from } = editor.state.selection; let d = $from.depth;
  while (d > 1 && !/^(doc|tableCell|tableHeader|columns|pageSection)$/.test($from.node(d - 1).type.name)) d--;
  for (let k = d; k > 0; k--) if ($from.node(k).type.name === 'wordShape') { d = k; break; } // kształtów nie zagnieżdżamy
  const here = d > 0 ? $from.node(d) : null, pos = d > 0 ? $from.after(d) : editor.state.selection.to, tr = editor.state.tr;
  // Pusty akapit zastępujemy, żeby nie zostawiać zbędnej linii.
  const empty = here?.type.name === 'paragraph' && !here.content.size, start = empty ? $from.before(d) : pos;
  if (empty) tr.replaceWith(start, pos, node); else tr.insert(pos, node);
  const after = tr.doc.resolve(start + node.nodeSize); if (!after.nodeAfter) tr.insert(start + node.nodeSize, editor.schema.nodes.paragraph.create());
  tr.setSelection(TextSelection.near(tr.doc.resolve(start + 2))).scrollIntoView(); editor.view.dispatch(tr); editor.view.focus(); return true;
}
const BASIC: [string, string][] = [['rect', 'Prostokąt'], ['roundRect', 'Zaokrąglony prostokąt'], ['ellipse', 'Elipsa'], ['triangle', 'Trójkąt'], ['diamond', 'Romb'], ['rightArrow', 'Strzałka w prawo'], ['leftArrow', 'Strzałka w lewo'], ['star5', 'Gwiazda'], ['hexagon', 'Sześciokąt'], ['parallelogram', 'Równoległobok'], ['line', 'Linia']];
export const SHAPE_LIST: [string, string][] = [...BASIC, ...EXTRA_SHAPES.filter(([k]) => !BASIC.some((b) => b[0] === k))];
export const insertTextBox = (editor: Editor) => insertBlock(editor, editor.schema.nodes.wordShape.create({ s: { prst: 'rect', w: 280, h: 90, wrap: 'none', box: true, fill: '#ffffff', line: '#4a5568', lineW: 0.75, grow: true } satisfies ShapeData }, editor.schema.nodes.paragraph.create()));
export function insertShape(editor: Editor, prst: string) {
  if (!SHAPE_LIST.some((x) => x[0] === prst)) return false;
  const line = prst === 'line';
  return insertBlock(editor, editor.schema.nodes.wordShape.create({ s: { prst, w: line ? 240 : 180, h: line ? 2 : 110, wrap: 'none', ...(line ? {} : { fill: '#4472c4', ink: '#ffffff', anchor: 'ctr' as const }), line: line ? '#333333' : '#2f528f', lineW: line ? 1.5 : 1 } satisfies ShapeData }, editor.schema.nodes.paragraph.create(line ? null : { textAlign: 'center' })));
}

// ---------- wykres
const chartUri = (n: ChartNode) => 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(chartSvg({ type: n.ch.type, title: n.ch.title, hole: n.ch.hole }, { cats: n.ch.cats, series: n.ch.series }, n.w, n.h));
const validChart = (n: ChartNode | null): n is ChartNode => !!n && Array.isArray(n.ch?.cats) && Array.isArray(n.ch?.series) && n.ch.series.every((s) => Array.isArray(s?.vals));
export const DocChart = Node.create({
  name: 'docChart', group: 'inline', inline: true, atom: true, selectable: true, draggable: true,
  addAttributes() { return { c: { default: null, rendered: false } }; },
  parseHTML() { return [{ tag: 'span[data-chart]', priority: 1000, getAttrs: (el) => { const c = json<ChartNode>((el as HTMLElement).getAttribute('data-chart')); return validChart(c) ? { c: { ...c, w: num(c.w, 480, 60, 3000), h: num(c.h, 290, 40, 3000) } } : false; } }]; },
  renderHTML({ node }) { const c = node.attrs.c as ChartNode; return ['span', { 'data-chart': JSON.stringify(c), class: 'dchart' }, ['img', { src: chartUri(c), width: c.w, height: c.h, alt: c.ch.title || T('Wykres') }]]; },
  addNodeView() {
    return ({ node }) => {
      const c = node.attrs.c as ChartNode, dom = document.createElement('span'); dom.className = 'dchart'; dom.contentEditable = 'false'; dom.title = T('Wykres – kliknij dwukrotnie, aby edytować');
      dom.style.width = c.w + 'px'; dom.setAttribute('role', 'img'); dom.setAttribute('aria-label', c.ch.title || T('Wykres'));
      dom.innerHTML = chartSvg({ type: c.ch.type, title: c.ch.title, hole: c.ch.hole }, { cats: c.ch.cats, series: c.ch.series }, c.w, c.h); return { dom };
    };
  },
});
const CHARTS: [string, ChartType][] = [['Kolumnowy', 'column'], ['Liniowy', 'line'], ['Kołowy', 'pie'], ['Słupkowy (poziomy)', 'bar'], ['Warstwowy', 'area'], ['Punktowy (XY)', 'scatter'], ['Złożony (kolumny i linia)', 'combo']];
export async function editDocChart(editor: Editor, root: HTMLElement, maxW: number) {
  const sel = editor.state.selection, old = sel instanceof NodeSelection && sel.node.type.name === 'docChart' ? sel.node.attrs.c as ChartNode : null, doc = editor.state.doc;
  const ch = old?.ch ?? { type: 'column' as ChartType, title: 'Wykres', cats: ['Q1', 'Q2', 'Q3', 'Q4'], series: [{ name: 'Sprzedaż', vals: [12, 19, 8, 15] }, { name: 'Koszty', vals: [7, 11, 6, 9] }] };
  const r = await dialog(root, 'Wykres', [{ label: 'Typ', value: CHARTS.find((t) => t[1] === ch.type)![0], options: CHARTS.map((t) => t[0]) }, { label: 'Tytuł', value: ch.title }, { label: 'Dane (1. wiersz: nagłówki; potem: etykieta; wartość; …)', value: chartToText(ch), type: 'textarea' }, { label: 'Szerokość (cm)', value: String(Math.round((old?.w ?? Math.min(maxW, 480)) * 2.54 / 9.6) / 10).replace('.', ',') }]);
  if (!r || editor.isDestroyed || !editor.isEditable || editor.state.doc !== doc) return;
  let data: ReturnType<typeof parseChartData>; try { data = parseChartData(r[2]); } catch (e) { toast(root, 'Niepoprawne dane wykresu: ' + (e as Error).message); return; }
  const type = CHARTS.find((t) => t[0] === r[0])?.[1] ?? 'column', w = Math.round(num(Number(r[3].replace(',', '.')) * 96 / 2.54, old?.w ?? 480, 60, Math.max(60, maxW)));
  // Rodzaj i oś serii wykresu złożonego przechodzą na serie o tej samej kolejności.
  const series = data.series.map((s, i) => (type === 'combo' && ch.series[i]?.kind ? { ...s, kind: ch.series[i].kind, ...(ch.series[i].sec ? { sec: true } : {}) } : s));
  const c: ChartNode = { ch: { type, title: r[1], ...(old?.ch.hole && type === 'pie' ? { hole: true } : {}), ...data, series }, w, h: Math.round(w * (old ? old.h / old.w : 0.6)), ...(old?.keep ? { keep: old.keep, key: old.key } : {}) };
  if (old) { const pos = sel.from, tr = editor.state.tr.setNodeMarkup(pos, undefined, { c }); editor.view.dispatch(tr.setSelection(NodeSelection.create(tr.doc, pos))); }
  else editor.chain().focus().insertContent({ type: 'docChart', attrs: { c } }).run();
}

// ---------- obiekt zachowany w całości
export const DocObject = Node.create({
  name: 'docObject', group: 'inline', inline: true, atom: true, selectable: true, draggable: true,
  addAttributes() { return { o: { default: null, rendered: false } }; },
  parseHTML() { return [{ tag: 'span[data-object]', priority: 1000, getAttrs: (el) => { const o = json<KeptNode>((el as HTMLElement).getAttribute('data-object')); return o?.keep?.xml && Array.isArray(o.keep.parts) ? { o } : false; } }]; },
  renderHTML({ node }) {
    const o = node.attrs.o as KeptNode, w = num(o.w, 200, 16, 3000), h = num(o.h, 100, 16, 3000), pic = typeof o.img === 'string' && o.img.startsWith('data:image/') ? o.img : null;
    return ['span', { 'data-object': JSON.stringify(o), class: 'dobj' + (pic ? '' : ' plain'), title: `${T(o.label)} – ${T('zostanie zachowany w pliku')}`, style: `width:${w}px;height:${h}px` }, ...(pic ? [['img', { src: pic, alt: T(o.label), style: 'width:100%;height:100%' }]] : [T(o.label)])] as never;
  },
});

// ---------- formanty
export const Control = Mark.create({
  name: 'control', inclusive: true, excludes: '', priority: 2000,
  addAttributes() { return { pr: { default: '' }, cid: { default: '' } }; },
  parseHTML() { return [{ tag: 'span[data-sdt]', getAttrs: (el) => ({ pr: (el as HTMLElement).getAttribute('data-sdt') ?? '', cid: (el as HTMLElement).getAttribute('data-cid') || newCid() }) }]; },
  renderHTML({ mark }) { const i = info(mark.attrs.pr); return ['span', { 'data-sdt': mark.attrs.pr, 'data-cid': mark.attrs.cid, 'data-kind': i.kind, class: 'ctl', ...(i.title ? { title: i.title } : {}) }, 0]; },
});
const infos = new Map<string, ReturnType<typeof controlInfo>>();
function info(pr: string) { let i = infos.get(pr); if (!i) { try { i = controlInfo(pr); } catch { i = { kind: 'text', items: [], title: '' }; } if (infos.size > 500) infos.clear(); infos.set(pr, i); } return i; }
let cids = 0; const newCid = () => 'n' + Date.now().toString(36) + (++cids).toString(36);
interface Found { from: number; to: number; pr: string; cid: string }
export function controlAt(doc: PMNode, pos: number): Found | null {
  const $p = doc.resolve(pos), par = $p.parent; if (!par.isTextblock) return null;
  const mark = [$p.nodeAfter, $p.nodeBefore].map((n) => n?.marks.find((m) => m.type.name === 'control')).find(Boolean); if (!mark) return null;
  let from = -1, to = -1; const base = $p.start();
  par.forEach((n, off) => { if (n.marks.some((m) => m.type.name === 'control' && m.attrs.cid === mark.attrs.cid)) { if (from < 0) from = base + off; to = base + off + n.nodeSize; } });
  return from < 0 ? null : { from, to, pr: mark.attrs.pr, cid: mark.attrs.cid };
}
function fill(view: EditorView, f: Found, text: string, o: Parameters<typeof controlWith>[1] = {}) {
  const now = controlAt(view.state.doc, f.from); if (!now || now.cid !== f.cid) return;
  const type = view.state.schema.marks.control, first = view.state.doc.nodeAt(now.from), marks = (first?.marks ?? []).filter((m) => m.type !== type).concat(type.create({ pr: controlWith(now.pr, o), cid: now.cid }));
  view.dispatch(view.state.tr.replaceWith(now.from, now.to, view.state.schema.text(text || '\u2002\u2002\u2002', marks)).setMeta('control', true));
}
function openControl(view: EditorView, f: Found, x: number, y: number): boolean {
  const i = info(f.pr); if (!view.editable) return false;
  if (i.kind === 'checkbox') { const text = view.state.doc.textBetween(f.from, f.to), on = !(text.includes(i.on!) || (i.checked && !text.includes(i.off!))); fill(view, f, on ? i.on! : i.off!, { checked: on }); return true; }
  if (i.kind === 'dropdown' || i.kind === 'combo') { showCtxMenu(x, y, [...i.items.map((it): CtxEntry => [it.t, () => fill(view, f, it.t)]), '-', ['Zmień listę…', () => void editItems(view, f)]]); return true; }
  if (i.kind === 'date') {
    const root = view.dom.closest<HTMLElement>('.writer')?.parentElement ?? document.body, m = /(\d{1,2})\.(\d{1,2})\.(\d{4})/.exec(view.state.doc.textBetween(f.from, f.to));
    void dialog(root, i.title || 'Data', [{ label: 'Data', type: 'date', value: m ? `${m[3]}-${m[2].padStart(2, '0')}-${m[1].padStart(2, '0')}` : new Date().toLocaleDateString('sv-SE') }]).then((r) => { if (r?.[0] && !view.isDestroyed) fill(view, f, dateText(r[0], i.fmt), { date: r[0] }); }); return true;
  }
  return false;
}
/** Data w zapisie formantu, np. dd.MM.yyyy albo d MMMM yyyy. */
export function dateText(iso: string, fmt = 'dd.MM.yyyy'): string {
  const d = new Date(iso + 'T00:00:00'), p = (o: Intl.DateTimeFormatOptions) => d.toLocaleDateString('pl-PL', o);
  if (Number.isNaN(d.getTime())) return iso;
  return fmt.replace(/'([^']*)'|dddd|ddd|dd|d|MMMM|MMM|MM|M|yyyy|yy/g, (k, q) => q ?? ({ dddd: p({ weekday: 'long' }), ddd: p({ weekday: 'short' }), dd: String(d.getDate()).padStart(2, '0'), d: String(d.getDate()), MMMM: p({ day: 'numeric', month: 'long' }).replace(/^\d+\s*/, ''), MMM: p({ month: 'short' }), MM: String(d.getMonth() + 1).padStart(2, '0'), M: String(d.getMonth() + 1), yyyy: String(d.getFullYear()), yy: String(d.getFullYear()).slice(-2) } as Record<string, string>)[k]);
}
async function editItems(view: EditorView, f: Found) {
  const root = view.dom.closest<HTMLElement>('.writer')?.parentElement ?? document.body, r = await dialog(root, 'Lista wyboru', [{ label: 'Pozycje listy, każda w osobnym wierszu', type: 'textarea', value: info(f.pr).items.map((x) => x.t).join('\n') }]);
  const items = [...new Set((r?.[0] ?? '').split(/\r?\n/).map((x) => x.trim()).filter(Boolean))].slice(0, 500); if (!r || view.isDestroyed || !items.length) return;
  const text = view.state.doc.textBetween(f.from, f.to); fill(view, f, items.includes(text) ? text : items[0], { items });
}
export async function insertControl(editor: Editor, root: HTMLElement, kind: ControlKind) {
  const doc = editor.state.doc; let title = '', items: string[] = [];
  if (kind === 'dropdown' || kind === 'combo') {
    const r = await dialog(root, 'Lista wyboru', [{ label: 'Nazwa pola', value: '' }, { label: 'Pozycje listy, każda w osobnym wierszu', type: 'textarea', value: 'Tak\nNie' }]); if (!r) return;
    title = r[0].trim(); items = [...new Set(r[1].split(/\r?\n/).map((x) => x.trim()).filter(Boolean))].slice(0, 500); if (!items.length) { toast(root, 'Wpisz co najmniej jedną pozycję listy.'); return; }
  }
  if (editor.isDestroyed || !editor.isEditable || editor.state.doc !== doc) return;
  const text = kind === 'dropdown' || kind === 'combo' ? items[0] : kind === 'checkbox' ? '☐' : kind === 'date' ? new Date().toLocaleDateString('pl-PL', { day: '2-digit', month: '2-digit', year: 'numeric' }) : T('Wpisz tekst');
  const { state } = editor, type = state.schema.marks.control, tr = state.tr.replaceSelectionWith(state.schema.text(text, [type.create({ pr: newControl(kind, title, items), cid: newCid() })]), false);
  tr.insertText(' ', tr.selection.to); tr.removeMark(tr.selection.to - 1, tr.selection.to, type); tr.setStoredMarks([]); editor.view.dispatch(tr.scrollIntoView()); editor.view.focus();
}
/** Klik w formant otwiera listę, kalendarz albo przełącza pole wyboru. */
export const Controls = Extension.create({
  name: 'controls',
  addProseMirrorPlugins() {
    return [new Plugin({
      props: {
        handleClick(view, pos, e) { const el = (e.target as HTMLElement).closest?.<HTMLElement>('.ctl'); if (!el || !view.dom.contains(el)) return false; const f = controlAt(view.state.doc, pos); return !!f && openControl(view, f, e.clientX, e.clientY + 8); },
        handleDoubleClickOn(view, _p, node) { if (node.type.name !== 'docChart') return false; view.dom.dispatchEvent(new CustomEvent('paker:chart', { bubbles: true })); return true; },
        handleKeyDown(view, e) {
          if (!(e.altKey && e.key === 'ArrowDown') && !(e.key === ' ' && !e.ctrlKey)) return false;
          const s = view.state.selection, f = s.empty ? controlAt(view.state.doc, s.from) : null; if (!f || (e.key === ' ' && info(f.pr).kind !== 'checkbox')) return false;
          const r = view.coordsAtPos(f.from); e.preventDefault(); return openControl(view, f, r.left, r.bottom);
        },
      },
      // Tekst listy i daty zmienia się przez wybór, więc po ręcznej edycji zostaje formant z nową treścią, a podpowiedź przestaje być podpowiedzią.
      appendTransaction(trs, _old, state) {
        if (!trs.some((t) => t.docChanged) || trs.some((t) => t.getMeta('control'))) return null;
        const f = state.selection.empty ? controlAt(state.doc, state.selection.from) : null; if (!f || !f.pr.includes('showingPlcHdr')) return null;
        const type = state.schema.marks.control; return state.tr.removeMark(f.from, f.to, type).addMark(f.from, f.to, type.create({ pr: controlWith(f.pr), cid: f.cid }));
      },
    })];
  },
});

// ---------- ramki akapitu
export const ParaFrames = Extension.create({
  name: 'paraFrames',
  addGlobalAttributes() {
    return [{ types: ['paragraph', 'heading'], attributes: {
      pbd: {
        default: null, keepOnSplit: true, parseHTML: (el: HTMLElement) => { const b = safeParaBorder(el.getAttribute('data-pbd')); return b ? JSON.stringify(b) : null; },
        renderHTML: (a: Record<string, unknown>) => {
          const b = safeParaBorder(a.pbd); if (!b) return {};
          return { 'data-pbd': JSON.stringify(b), style: (['top', 'left', 'bottom', 'right'] as const).filter((k) => b[k]).map((k) => `border-${k}:${borderLineCss(b[k]!)};padding-${k}:${b[k]!.space}pt`).join(';') };
        },
      },
      pframe: {
        default: null, keepOnSplit: true, parseHTML: (el: HTMLElement) => { const v = el.getAttribute('data-frame'); return v && /^(?:[a-zA-Z]+=[\w.-]+ ?)+$/.test(v) ? v.trim() : null; },
        renderHTML: (a: Record<string, unknown>) => {
          if (typeof a.pframe !== 'string') return {}; const v = Object.fromEntries(a.pframe.split(' ').map((x) => x.split('='))), w = Number(v.w) / 15;
          if (v.dropCap && v.dropCap !== 'none') return { 'data-frame': a.pframe, style: 'float:left;margin:0 6px 0 0;padding:0' };
          return { 'data-frame': a.pframe, style: w > 0 ? `width:${Math.round(w)}px${v.wrap === 'around' || !v.wrap ? `;float:${v.xAlign === 'right' || Number(v.x) > 4500 ? 'right' : 'left'}` : ''}` : '' };
        },
      },
    } }];
  },
});
const LINES: [string, string][] = [['Ciągła', 'single'], ['Podwójna', 'double'], ['Kreskowana', 'dashed'], ['Kropkowana', 'dotted']];
const EDGES: [string, (keyof ParaBorder)[]][] = [['Brak', []], ['Ramka dookoła', ['top', 'left', 'bottom', 'right']], ['Linia u góry', ['top']], ['Linia u dołu', ['bottom']], ['Linia u góry i dołu', ['top', 'bottom']], ['Linia z lewej', ['left']]];
/** undefined = bez zmian, null = bez obramowania. */
export async function askParagraphBorder(root: HTMLElement, cur: unknown): Promise<string | null | undefined> {
  const now = safeParaBorder(cur), any = now && Object.values(now)[0], sides = now ? Object.keys(now).filter((k) => k !== 'between') : [];
  const r = await dialog(root, 'Obramowanie akapitu', [
    { label: 'Położenie', value: EDGES.find((e) => e[1].length === sides.length && e[1].every((k) => sides.includes(k)))?.[0] ?? (now ? 'Ramka dookoła' : 'Brak'), options: EDGES.map((e) => e[0]) },
    { label: 'Linia', value: LINES.find((l) => l[1] === any?.style)?.[0] ?? 'Ciągła', options: LINES.map((l) => l[0]) }, { label: 'Grubość (pt)', value: String((any?.size ?? 4) / 8).replace('.', ',') }, { label: 'Kolor', type: 'color', value: any && any.color !== 'auto' ? '#' + any.color.toLowerCase() : '#000000' },
  ]);
  if (!r) return undefined;
  const pick = EDGES.find((e) => e[0] === r[0])?.[1] ?? [], size = Math.round(Number(r[2].replace(',', '.')) * 8);
  if (!(size >= 1 && size <= 96)) { toast(root, 'Grubość linii musi być liczbą od 0,125 do 12 pt.'); return undefined; }
  const edge = { style: LINES.find((l) => l[0] === r[1])?.[1] ?? 'single', size, color: r[3].slice(1).toUpperCase(), space: 4 };
  return pick.length ? JSON.stringify(Object.fromEntries(pick.map((k) => [k, { ...edge, space: k === 'top' || k === 'bottom' ? 1 : 4 }]))) : null;
}
