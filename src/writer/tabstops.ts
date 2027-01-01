import { Extension } from '@tiptap/core';
import { Plugin, PluginKey } from '@tiptap/pm/state';
import { Decoration, DecorationSet, type EditorView } from '@tiptap/pm/view';
import { parseTabs, type TabStop } from '../io/tabs-lists';
import { paperScale } from './pagination';

/** Szerokość tabulatora zaczynającego się w `x`, gdy za nim stoi tekst o szerokości `after` (wszystko w px). */
export function tabWidth(stops: TabStop[], x: number, after: number, beforeDot: number, limit: number): { width: number; leader?: string } {
  const px = (cm: number) => cm / 2.54 * 96;
  for (const s of stops) {
    // Na wąskim ekranie pozycja za krawędzią przesuwa się na krawędź.
    const at = Math.min(px(s.pos), Math.max(limit, 0) || px(s.pos));
    if (at <= x + 0.5) continue;
    const width = at - x - (s.kind === 'right' ? after : s.kind === 'center' ? after / 2 : s.kind === 'decimal' ? beforeDot : 0);
    // Piksel zapasu: na wydruku te same litery bywają minimalnie szersze i ostatnie słowo spadłoby do nowego wiersza.
    return { width: Math.max(2, width - (s.kind === 'left' ? 0 : 1)), ...(s.leader ? { leader: s.leader } : {}) };
  }
  const step = px(1.27), next = (Math.floor((x + 0.5) / step) + 1) * step;
  return { width: Math.max(2, next - x) };
}

const key = new PluginKey<{ set: DecorationSet }>('tabStops');

/** Szerokość tekstu między pozycjami dokumentu, bez wpływu zawijania. */
function textWidth(view: EditorView, from: number, to: number, scale: number): number {
  if (to <= from) return 0;
  try {
    const a = view.domAtPos(from, 1), b = view.domAtPos(to, -1), range = document.createRange();
    range.setStart(a.node, a.offset); range.setEnd(b.node, b.offset);
    let sum = 0, last: DOMRect | null = null;
    for (const r of Array.from(range.getClientRects())) {
      if (last && Math.abs(r.left - last.left) < 0.5 && Math.abs(r.width - last.width) < 0.5 && Math.abs(r.top - last.top) < r.height) continue; // ten sam tekst opisany dwa razy
      sum += r.width; last = r;
    }
    return sum / scale;
  } catch { return 0; }
}

interface Mark { from: number; width: number; leader?: string; fit?: number; start?: number } // fit: koniec akapitu, który mieści się w swoich wierszach
function measure(view: EditorView): Mark[] {
  const out: Mark[] = [], scale = paperScale(view.dom) || 1;
  view.state.doc.descendants((node, pos) => {
    if (!node.isTextblock) return true;
    const stops = parseTabs(node.attrs.tabs); if (!stops.length || !node.textContent.includes('\t')) return false;
    const el = view.nodeDOM(pos); if (!(el instanceof HTMLElement) || !el.offsetWidth) return false;
    const css = getComputedStyle(el), left = parseFloat(css.marginLeft) || 0, limit = left + el.clientWidth;
    // Miejsca tabulatorów i końców wierszy w kolejności; tekst między nimi mierzymy raz.
    const marks: { at: number; kind: 'tab' | 'br' | 'end' }[] = [];
    node.forEach((child, offset) => {
      const start = pos + 1 + offset;
      if (child.isText) for (let i = child.text!.indexOf('\t'); i >= 0; i = child.text!.indexOf('\t', i + 1)) marks.push({ at: start + i, kind: 'tab' });
      else if (child.type.name === 'hardBreak') marks.push({ at: start, kind: 'br' });
    });
    marks.push({ at: pos + 1 + node.content.size, kind: 'end' });
    let x = left + (parseFloat(css.textIndent) || 0), from = pos + 1, fits = true; const firstMark = out.length;
    marks.forEach((m, i) => {
      x += textWidth(view, from, m.at, scale); from = m.at + 1;
      if (x > limit + 3) fits = false;
      if (m.kind === 'br') { x = left; return; }
      if (m.kind !== 'tab') return;
      const next = marks[i + 1]!, text = view.state.doc.textBetween(m.at + 1, next.at, '', ' '), dot = text.search(/[.,]/);
      const t = tabWidth(stops, x, textWidth(view, m.at + 1, next.at, scale), textWidth(view, m.at + 1, dot < 0 ? next.at : m.at + 1 + dot, scale), limit);
      out.push({ from: m.at, width: Math.round(t.width * 100) / 100, ...(t.leader ? { leader: t.leader } : {}) }); x += t.width;
    });
    if (fits && out[firstMark]) Object.assign(out[firstMark]!, { fit: pos + node.nodeSize, start: pos });
    return false;
  });
  return out;
}

/** Tabulatory akapitu: wyrównanie do lewej, środka i prawej oraz kropki prowadzące. Dokumentu nie zmieniają. */
export const TabStops = Extension.create({
  name: 'tabStops',
  addProseMirrorPlugins() {
    return [new Plugin<{ set: DecorationSet }>({
      key,
      state: {
        init: () => ({ set: DecorationSet.empty }),
        apply: (tr, old) => (tr.docChanged ? { set: old.set.map(tr.mapping, tr.doc) } : old),
      },
      props: { decorations(state) { return key.getState(state)?.set; } },
      view: (view) => {
        let raf = 0, shown = '[]', alive = true;
        const run = () => {
          raf = 0; if (!alive || view.isDestroyed) return;
          const list = measure(view), sig = JSON.stringify(list); const now = key.getState(view.state);
          if (!now || (sig === shown && now.set.find().length === list.length + list.filter((t) => t.fit).length)) return;
          shown = sig;
          // Bez transakcji: sam wygląd nie może oznaczyć dokumentu jako zmienionego ani trafić do cofania.
          now.set = DecorationSet.create(view.state.doc, list.flatMap((t) => [
            Decoration.inline(t.from, t.from + 1, { class: 'tabx' + (t.leader ? ' tabx-' + t.leader : ''), style: `width:${t.width}px` }),
            ...(t.fit ? [Decoration.node(t.start!, t.fit, { class: 'tab-fit' })] : [])]));
          view.updateState(view.state);
        };
        const plan = () => { if (!raf && typeof requestAnimationFrame === 'function') raf = requestAnimationFrame(run); };
        const size = typeof ResizeObserver === 'function' ? new ResizeObserver(plan) : null; size?.observe(view.dom);
        (document as { fonts?: FontFaceSet }).fonts?.ready?.then(plan).catch(() => { /* bez czcionek sieciowych */ });
        plan();
        return { update: (_v, prev) => { if (prev.doc !== view.state.doc) plan(); }, destroy: () => { alive = false; if (raf) cancelAnimationFrame(raf); size?.disconnect(); } };
      },
    })];
  },
});
