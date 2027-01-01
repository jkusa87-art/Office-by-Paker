// Narzędzia arkusza na komputerze: autofiltr z listą, tabele Excela, łącza, układ strony i dodatkowe reguły formatowania.
import type { DataTable, FilterCol, FilterOp, Link, PageSetup, Sheet, Style, Workbook } from './model';
import { addr, filterValue, getCell, key, MAX_COLS, MAX_ROWS, parseAddr, parseInput, setCell } from './model';
import { esc } from '../io/util';
import { toast } from '../ui';
import type { Evaluator } from './formula';
import { formatValue } from './format';
import { applyFilters, filterAreas, passes, shiftCols, type FilterArea } from './autofilter';
import { dataBottom, dataTop, nextTableName, renameTable, renameTableColumn, syncTables, tableAt, tableLook, tableToRange, uniqueColumn, validTableName } from './tables';
import { extraLabel, extraLook, makeRule, type CellLook, type NewRule } from './extraRules';
import { inRect, shiftRect, type Rect } from './rules';
import { adjustExtraFormulas } from './xlsx-extra';
import { goalSeek, suggestInput } from './goalseek';

export interface ToolCtx {
  root: HTMLElement; wrap: HTMLElement; wb: () => Workbook; si: () => number; sheet: () => Sheet; ev: () => Evaluator;
  range: () => Rect; active: () => { r: number; c: number }; go: (si: number, r: number, c: number) => void;
  change: (fn: () => void, force?: boolean) => void; alive: () => boolean;
  modal: (html: string) => { bg: HTMLElement; close: () => void; g: <T extends HTMLElement>(id: string) => T };
}

// ---------- wygląd komórki z tabeli, reguł i łącza
export interface Decor { look: CellLook; line?: string; link?: Link; filter?: { on: boolean; c: number } }
export function decorator(sh: Sheet, ev: Evaluator, si: number, accents?: string[]) {
  const extra = sh.cfx?.length ? extraLook(sh, ev, si) : undefined, areas = filterAreas(sh);
  const heads = new Map<string, { on: boolean; c: number }>();
  for (const a of areas) for (let c = a.c1; c <= a.c2; c++) heads.set(key(a.r1, c), { on: !!a.cols[c - a.c1], c });
  if (sh.filter) heads.set(key(sh.filter.r1, sh.filter.c), { on: true, c: sh.filter.c });
  if (!extra && !heads.size && !sh.tables?.length && !sh.links?.length) return undefined;
  return (r: number, c: number, v: unknown, rule?: { color?: string; bg?: string; b?: boolean; p?: number }): Decor => {
    const t = sh.tables?.length ? tableAt(sh, r, c) : undefined, tl = t && tableLook(t, r, c, accents);
    const look: CellLook = extra ? extra(r, c, v, rule && { p: rule.p, look: { color: rule.color, bg: rule.bg, b: rule.b } }) : rule ? { color: rule.color, bg: rule.bg, b: rule.b } : {};
    const own = sh.cells[key(r, c)]?.s;
    if (tl) { if (!own?.bg) look.bg ??= tl.bg; if (!own?.color) look.color ??= tl.color; look.b ??= tl.b; }
    const link = sh.links?.find((x) => inRect(x, r, c));
    return { look, line: tl?.line, link, filter: heads.get(key(r, c)) };
  };
}
/** Style CSS dla paska danych, przekreślenia, wcięcia i obrotu. */
export function extraCss(s: Style | undefined, d: Decor | undefined, zebra = true): string[] {
  const st: string[] = [], l = d?.look;
  const deco = [s?.u || l?.u || d?.link ? 'underline' : '', s?.strike || l?.strike ? 'line-through' : ''].filter(Boolean).join(' '); if (deco) st.push(`text-decoration:${deco}`);
  if (l?.i) st.push('font-style:italic');
  if (l?.bar) st.push(`background-image:linear-gradient(90deg,transparent ${(l.bar.from * 100).toFixed(1)}%,${l.bar.color}99 ${(l.bar.from * 100).toFixed(1)}%,${l.bar.color}99 ${(l.bar.to * 100).toFixed(1)}%,transparent ${(l.bar.to * 100).toFixed(1)}%)`);
  if (s?.indent) st.push(`padding-${s.align === 'right' ? 'right' : 'left'}:${5 + s.indent * 9}px`);
  if (s?.rot === 90 || s?.rot === 255) st.push('writing-mode:vertical-rl' + (s.rot === 90 ? ';transform:rotate(180deg)' : ';text-orientation:upright')); else if (s?.rot === 180) st.push('writing-mode:vertical-rl');
  if (zebra && d?.line && !s?.bd) st.push(`border-bottom-color:${d.line}`);
  return st;
}
export const iconHtml = (d: Decor | undefined) => (d?.look.icon ? `<i class="cf-ic" style="color:${d.look.icon.color}">${esc(d.look.icon.ch)}</i>` : '');

// ---------- zmiany struktury arkusza
export function shiftExtras(wb: Workbook, sh: Sheet, axis: 'row' | 'col', index: number, delta: number) {
  const move = <T extends Rect>(g: T): T[] => { const n = shiftRect(g, axis, index, delta); return n ? [{ ...g, ...n }] : []; };
  const one = (v: number): number | null => (delta < 0 && v >= index && v < index - delta ? null : v >= index ? v + delta : v);
  const origin = (o: { r: number; c: number }) => ({ r: axis === 'row' ? Math.max(0, one(o.r) ?? index) : o.r, c: axis === 'col' ? Math.max(0, one(o.c) ?? index) : o.c });
  const mapKeys = (m: Record<number, number>) => { const out: Record<number, number> = {}; for (const [k, v] of Object.entries(m)) { const n = one(Number(k)); if (n !== null) out[n] = v; } return out; };
  if (sh.links) sh.links = sh.links.flatMap(move);
  if (sh.cfx) sh.cfx = sh.cfx.flatMap((g) => { const rects = g.rects.flatMap(move); return rects.length ? [{ ...g, rects, o: origin(g.o) }] : []; });
  if (sh.cf14) sh.cf14 = sh.cf14.flatMap((g) => { const rects = g.rects.flatMap(move); return rects.length ? [{ ...g, rects }] : []; });
  if (sh.dvx) sh.dvx = sh.dvx.flatMap((g) => move(g).map((n) => ({ ...n, o: origin(g.o) })));
  if (axis === 'row' && sh.rowO) sh.rowO = mapKeys(sh.rowO); if (axis === 'col' && sh.colO) sh.colO = mapKeys(sh.colO);
  if (sh.page) {
    const p = sh.page, tk = axis === 'row' ? 'titleRows' : 'titleCols', bk = axis === 'row' ? 'rowBreaks' : 'colBreaks', z = p[tk];
    if (z) { const n = shiftRect({ r1: z[0], r2: z[1], c1: 0, c2: 0 }, 'row', index, delta); if (n) p[tk] = [n.r1, n.r2]; else delete p[tk]; }
    if (p[bk]) p[bk] = p[bk]!.flatMap((b) => one(b) ?? []);
  }
  if (sh.af) { const n = shiftRect(sh.af, axis, index, delta); if (n && n.r2 > n.r1 && !(axis === 'row' && delta < 0 && sh.af.r1 >= index && sh.af.r1 < index - delta)) sh.af = { ...n, cols: axis === 'col' ? shiftCols(sh.af.cols, sh.af.c1, index, delta) : sh.af.cols }; else delete sh.af; }
  if (sh.pivots) sh.pivots = sh.pivots.flatMap((p) => { const n = shiftRect(p, axis, index, delta); return n && n.r2 - n.r1 === p.r2 - p.r1 && n.c2 - n.c1 === p.c2 - p.c1 ? [{ ...p, ...n }] : []; });
  for (const t of [...(sh.tables ?? [])]) {
    const n = shiftRect(t, axis, index, delta);
    const headerGone = axis === 'row' && delta < 0 && !t.noHeader && t.r1 >= index && t.r1 < index - delta;
    if (!n || headerGone || n.r2 <= n.r1) { tableToRange(wb, sh, t); continue; }
    if (axis === 'col') {
      if (delta < 0) for (let c = Math.min(t.c2, index - delta - 1); c >= Math.max(t.c1, index); c--) {
        const i = c - t.c1; renameTableColumn(wb, sh, t, i, null); t.cols.splice(i, 1);
      }
      if (t.filter) t.filter = shiftCols(t.filter, t.c1, index, delta); if (t.colx) t.colx = shiftCols(t.colx, t.c1, index, delta); if (t.colId) t.colId = shiftCols(t.colId, t.c1, index, delta);
      if (delta > 0 && index > t.c1 && index <= t.c2) for (let k = 0; k < delta; k++) {
        const name = uniqueColumn('Kolumna', t.cols); t.cols.splice(index - t.c1 + k, 0, name); if (!t.noHeader) sh.cells[key(n.r1, index + k)] = { v: name };
      }
    } else if (delta < 0 && t.totals && t.r2 >= index && t.r2 < index - delta) delete t.totals;
    Object.assign(t, { r1: n.r1, c1: n.c1, r2: n.r2, c2: n.c2 });
  }
  adjustExtraFormulas(wb, sh.name, axis, index, delta);
}
/** Utrzymuje zgodność po każdej zmianie: nagłówki tabel i listy wyboru pobierane z zakresu. */
export function settle(wb: Workbook, ev: Evaluator) {
  for (const [si, sh] of wb.sheets.entries()) for (const d of sh.dv ?? []) if (d.src !== undefined) {
    const v = ev.evaluate(d.src, si, d.r1, d.c1), list = (Array.isArray(v) ? v.flat() : [v]).slice(0, 2000);
    d.items = list.filter((x) => x !== null && x !== '' && typeof x !== 'object').map((x) => filterValue(x));
  }
}
/** Powiększa tabelę, gdy wpis pojawia się tuż pod nią albo obok nagłówka. */
export function growTable(sh: Sheet, r: number, c: number) {
  for (const t of sh.tables ?? []) {
    const free = (rr: number, cc: number) => { const x = sh.cells[key(rr, cc)]; return !x || (x.v === undefined && x.f === undefined); };
    if (!t.totals && r === t.r2 + 1 && c >= t.c1 && c <= t.c2 && !tableAt(sh, r, c)) {
      if (Array.from({ length: t.c2 - t.c1 + 1 }, (_, i) => t.c1 + i).every((x) => x === c || free(r, x))) { t.r2 = r; if (sh.af && sh.af.r2 === r - 1) sh.af.r2 = r; }
    } else if (!t.noHeader && r === t.r1 && c === t.c2 + 1 && !tableAt(sh, r, c)) {
      const x = sh.cells[key(r, c)]; if (x?.v === undefined) continue; t.c2 = c; t.cols.push(uniqueColumn(String(x.v), t.cols));
    }
  }
}

export function sheetTools(x: ToolCtx) {
  const { root, modal } = x;
  let pop: HTMLElement | null = null;
  const closePop = () => { pop?.remove(); pop = null; document.removeEventListener('mousedown', away, true); };
  const away = (e: Event) => { if (!pop?.contains(e.target as Node)) closePop(); };
  x.wrap.addEventListener('scroll', closePop); window.addEventListener('paker:leave', closePop, { once: true });
  const val = (r: number, c: number) => x.ev().value(x.si(), r, c);
  const shown = (r: number, c: number) => formatValue(val(r, c), getCell(x.sheet(), r, c)?.s?.fmt);
  /** Spójny blok danych wokół aktywnej komórki (jak Ctrl+A w Excelu). */
  function block(): Rect {
    const g = x.range(); if (g.r1 !== g.r2 || g.c1 !== g.c2) return g;
    const sh = x.sheet(), used = (r: number, c: number) => { const e = sh.cells[key(r, c)]; return !!e && (e.v !== undefined || e.f !== undefined); };
    const b = { ...g }; let grew = true;
    while (grew) {
      grew = false;
      const row = (r: number) => { for (let c = Math.max(0, b.c1 - 1); c <= b.c2 + 1; c++) if (used(r, c)) return true; return false; };
      const col = (c: number) => { for (let r = Math.max(0, b.r1 - 1); r <= b.r2 + 1; r++) if (used(r, c)) return true; return false; };
      while (b.r1 > 0 && row(b.r1 - 1)) { b.r1--; grew = true; } while (b.r2 < MAX_ROWS - 1 && row(b.r2 + 1)) { b.r2++; grew = true; }
      while (b.c1 > 0 && col(b.c1 - 1)) { b.c1--; grew = true; } while (b.c2 < MAX_COLS - 1 && col(b.c2 + 1)) { b.c2++; grew = true; }
    }
    return b;
  }

  // ---------- autofiltr
  function toggleFilter() {
    const sh = x.sheet(), a = x.active(), t = tableAt(sh, a.r, a.c);
    if (t && !t.noHeader) { x.change(() => { if (t.filter) delete t.filter; else t.filter = {}; applyFilters(sh, val); }); return; }
    if (sh.af || sh.filter) { x.change(() => { delete sh.af; delete sh.filter; applyFilters(sh, val); }); toast(root, 'Wyłączono filtr.'); return; }
    const b = block(); if (b.r2 <= b.r1) { toast(root, 'Zaznacz komórkę w danych z nagłówkiem i co najmniej jednym wierszem.'); return; }
    x.change(() => { sh.af = { ...b, cols: {} }; }); toast(root, 'Włączono filtr. Kliknij strzałkę w nagłówku kolumny.');
  }
  /** Dawny filtr jednej wartości zamienia na pełny zakres z przyciskami. */
  function upgrade(sh: Sheet) {
    const f = sh.filter; if (!f || sh.af) return;
    let c1 = f.c, c2 = f.c; const head = (c: number) => { const e = sh.cells[key(f.r1, c)]; return e?.v !== undefined || e?.f !== undefined; };
    while (c1 > 0 && head(c1 - 1)) c1--; while (c2 < MAX_COLS - 1 && head(c2 + 1)) c2++;
    sh.af = { r1: f.r1, r2: f.r2, c1, c2, cols: { [f.c - c1]: f.value === '' ? { vals: [], blank: true } : { vals: [f.value] } } }; delete sh.filter;
  }
  const areaAt = (sh: Sheet, r: number, c: number): FilterArea | undefined => filterAreas(sh).find((a) => a.r1 === r && c >= a.c1 && c <= a.c2);
  function setFilter(r: number, c: number, f: FilterCol | undefined) {
    const sh = x.sheet();
    x.change(() => { upgrade(sh); const a = areaAt(sh, r, c); if (!a) return; if (f) a.cols[c - a.c1] = f; else delete a.cols[c - a.c1]; applyFilters(sh, val); });
    const n = Object.keys(sh.filterHidden ?? {}).length; toast(root, n ? `Filtr ukrył wiersze: ${n}.` : 'Widoczne są wszystkie wiersze.');
  }
  const CONDS: [FilterOp, string][] = [['contains', 'zawiera'], ['notcontains', 'nie zawiera'], ['begins', 'zaczyna się od'], ['ends', 'kończy się na'], ['eq', 'jest równe'], ['ne', 'jest różne od'], ['gt', 'większe niż'], ['ge', 'większe lub równe'], ['lt', 'mniejsze niż'], ['le', 'mniejsze lub równe']];
  /** Wybór z listy rozwijanej komórki: pary [wartość, napis]. */
  function pickList(items: [string, string][], at: DOMRect, pick: (value: string) => void) {
    closePop();
    const box = document.createElement('div'); pop = box; box.className = 'af-pop dl-pop'; box.setAttribute('role', 'listbox'); box.setAttribute('aria-label', 'Wybierz z listy');
    box.innerHTML = items.length ? items.map(([, l], i) => `<button type="button" role="option" data-notr data-i="${i}">${esc(l)}</button>`).join('') : '<p>Lista jest pusta.</p>';
    root.appendChild(box);
    const w = box.offsetWidth, h = box.offsetHeight;
    box.style.left = Math.max(4, Math.min(at.left, innerWidth - w - 4)) + 'px';
    box.style.top = (at.bottom + h > innerHeight - 4 ? Math.max(4, at.top - h) : at.bottom) + 'px';
    box.addEventListener('click', (e) => { const b = (e.target as HTMLElement).closest<HTMLElement>('[data-i]'); if (b) { closePop(); pick(items[Number(b.dataset.i)][0]); } });
    box.addEventListener('keydown', (e) => {
      e.stopPropagation(); const all = Array.from(box.querySelectorAll('button')), i = all.indexOf(document.activeElement as HTMLButtonElement);
      if (e.key === 'Escape' || e.key === 'Tab') { e.preventDefault(); closePop(); x.wrap.focus(); }
      else if (e.key === 'ArrowDown' || e.key === 'ArrowUp') { e.preventDefault(); all[(i + (e.key === 'ArrowDown' ? 1 : all.length - 1)) % all.length]?.focus(); }
    });
    setTimeout(() => { if (pop === box) document.addEventListener('mousedown', away, true); }, 0);
    box.querySelector('button')?.focus({ preventScroll: true });
  }
  function openFilter(r: number, c: number, at: DOMRect) {
    closePop(); const sh = x.sheet(); let a = areaAt(sh, r, c);
    if (!a && sh.filter?.r1 === r && sh.filter.c === c) { const copy = { ...sh, tables: undefined } as Sheet; upgrade(copy); a = areaAt(copy, r, c); }
    if (!a) return;
    const cur = a.cols[c - a.c1], others = Object.entries(a.cols).filter(([i, f]) => Number(i) !== c - a!.c1 && !f.xml), seen = new Map<string, string>(); let blanks = false;
    for (let i = a.top; i <= a.bottom; i++) {
      if (sh.hidden?.[i] || others.some(([k, f]) => !passes(f, val(i, a!.c1 + Number(k))))) continue;
      const v = filterValue(val(i, c)); if (v === '') { blanks = true; continue; } if (!seen.has(v.toLowerCase())) seen.set(v.toLowerCase(), v + '\u0000' + shown(i, c));
    }
    const list = [...seen.values()].map((s) => s.split('\u0000')).sort((p, q) => { const m = Number(p[0]), n = Number(q[0]); return Number.isFinite(m) && Number.isFinite(n) ? m - n : p[1].localeCompare(q[1], 'pl', { numeric: true }); });
    const on = (v: string) => !cur || !!cur.cond || !!cur.xml || !!cur.vals?.some((y) => y.toLowerCase() === v.toLowerCase());
    pop = document.createElement('form'); pop.className = 'af-pop'; pop.setAttribute('role', 'dialog'); pop.setAttribute('aria-label', 'Filtr kolumny');
    pop.innerHTML = `<div class="af-sort"><button type="button" data-s="a">Sortuj A → Z</button><button type="button" data-s="d">Sortuj Z → A</button></div>
      <div class="af-cond"><select aria-label="Warunek"><option value="">Warunek…</option>${CONDS.map(([k, l]) => `<option value="${k}"${cur?.cond?.[0].op === k ? ' selected' : ''}>${l}</option>`).join('')}</select><input type="text" aria-label="Wartość warunku" value="${esc(cur?.cond?.[0].v ?? '')}"></div>
      <input type="search" class="af-q" placeholder="Szukaj" aria-label="Szukaj wartości">
      <div class="af-list"><label class="af-all"><input type="checkbox" data-all> (Zaznacz wszystko)</label>${list.slice(0, 5000).map(([v, s]) => `<label><input type="checkbox" data-v="${esc(v)}"${on(v) ? ' checked' : ''}> <span>${esc(s)}</span></label>`).join('')}${blanks ? `<label><input type="checkbox" data-blank${!cur || cur.cond || cur.xml || cur.blank ? ' checked' : ''}> <span>(Puste)</span></label>` : ''}</div>
      <div class="row"><button type="button" class="btn small" data-clear>Wyczyść</button><span class="spacer"></span><button type="button" class="btn small" data-x>Anuluj</button><button class="btn small primary">OK</button></div>`;
    root.appendChild(pop);
    const box = pop, w = box.offsetWidth, h = box.offsetHeight;
    box.style.left = Math.max(4, Math.min(at.left, innerWidth - w - 4)) + 'px'; box.style.top = Math.max(4, at.bottom + h > innerHeight ? Math.max(4, innerHeight - h - 4) : at.bottom) + 'px';
    const boxes = () => Array.from(box.querySelectorAll<HTMLInputElement>('[data-v],[data-blank]')), all = box.querySelector<HTMLInputElement>('[data-all]')!;
    const visible = () => boxes().filter((b) => !b.parentElement!.hidden), syncAll = () => { const v = visible(), n = v.filter((b) => b.checked).length; all.checked = n > 0 && n === v.length; all.indeterminate = n > 0 && n < v.length; };
    syncAll();
    const sel = box.querySelector('select')!, inp = box.querySelector<HTMLInputElement>('.af-cond input')!, search = box.querySelector<HTMLInputElement>('.af-q')!;
    all.addEventListener('change', () => { visible().forEach((b) => { b.checked = all.checked; }); });
    box.addEventListener('change', (e) => { if (e.target !== all) syncAll(); });
    search.addEventListener('input', () => { const t = search.value.trim().toLowerCase(); boxes().forEach((b) => { const hit = b.parentElement!.textContent!.toLowerCase().includes(t); b.parentElement!.hidden = !hit; b.checked = t ? hit : on(b.dataset.v ?? ''); }); syncAll(); });
    box.addEventListener('click', (e) => {
      const t = e.target as HTMLElement;
      if (t.dataset.x !== undefined) closePop();
      else if (t.dataset.clear !== undefined) { closePop(); setFilter(r, c, undefined); }
      else if (t.dataset.s) { const desc = t.dataset.s === 'd', area = a!; closePop(); sortArea(area, c, desc); }
    });
    box.addEventListener('keydown', (e) => { if ((e as KeyboardEvent).key === 'Escape') { e.preventDefault(); closePop(); x.wrap.focus(); } e.stopPropagation(); });
    box.addEventListener('submit', (e) => {
      e.preventDefault(); const op = sel.value as FilterOp | '', v = inp.value; let f: FilterCol | undefined;
      if (op && v.trim()) f = cur?.cond && cur.cond.length > 1 ? { ...cur, cond: [{ op, v }, ...cur.cond.slice(1)] } : { cond: [{ op, v }] };
      else { const b = boxes(), picked = b.filter((y) => y.checked); if (!picked.length) { toast(root, 'Zaznacz co najmniej jedną wartość.'); return; } if (picked.length < b.length) f = { vals: picked.filter((y) => y.dataset.v !== undefined).map((y) => y.dataset.v!), ...(picked.some((y) => y.dataset.blank !== undefined) ? { blank: true } : {}) }; }
      closePop(); setFilter(r, c, f); x.wrap.focus();
    });
    document.addEventListener('mousedown', away, true); search.focus();
  }
  /** Sortuje wiersze danych zakresu z filtrem; formuły względne przenoszą się razem z wierszem. */
  function sortArea(a: FilterArea, c: number, desc: boolean) {
    const sh = x.sheet();
    if (sh.merges.some((m) => m.r1 <= a.bottom && m.r2 >= a.top && m.c1 <= a.c2 && m.c2 >= a.c1)) { toast(root, 'Nie można sortować zakresu ze scalonymi komórkami.'); return; }
    x.go(x.si(), a.top, c); sortRange({ r1: a.top, r2: a.bottom, c1: a.c1, c2: a.c2 }, c, desc);
    if (Object.keys(sh.filterHidden ?? {}).length || Object.keys(a.cols).length) { applyFilters(sh, val); x.change(() => applyFilters(sh, val)); }
  }
  let sortRange: (g: Rect, c: number, desc: boolean) => void = () => {};

  // ---------- tabele Excela
  const STYLES: [string, string][] = [['TableStyleMedium2', 'Niebieski'], ['TableStyleMedium3', 'Pomarańczowy'], ['TableStyleMedium4', 'Szary'], ['TableStyleMedium5', 'Żółty'], ['TableStyleMedium6', 'Błękitny'], ['TableStyleMedium7', 'Zielony'], ['TableStyleMedium1', 'Czarny'], ['TableStyleLight1', 'Jasny'], ['', 'Bez stylu']];
  function tableDialog() {
    const sh = x.sheet(), a = x.active(), t = tableAt(sh, a.r, a.c), wb = x.wb();
    if (!t) {
      const b = block(); if (b.r2 <= b.r1) { toast(root, 'Zaznacz dane z nagłówkiem i co najmniej jednym wierszem.'); return; }
      if (sh.tables?.some((o) => o.r1 <= b.r2 && o.r2 >= b.r1 && o.c1 <= b.c2 && o.c2 >= b.c1) || sh.merges.some((m) => m.r1 <= b.r2 && m.r2 >= b.r1 && m.c1 <= b.c2 && m.c2 >= b.c1)) { toast(root, 'Zakres nakłada się na inną tabelę albo scalone komórki.'); return; }
      x.change(() => {
        const cols: string[] = [];
        for (let c = b.c1; c <= b.c2; c++) { const v = filterValue(val(b.r1, c)).trim(); cols.push(uniqueColumn(v || `Kolumna${c - b.c1 + 1}`, cols)); const k = key(b.r1, c); sh.cells[k] = { ...sh.cells[k], v: cols[cols.length - 1], f: undefined }; delete sh.cells[k].f; }
        if (sh.af && sh.af.r1 <= b.r2 && sh.af.r2 >= b.r1) delete sh.af; delete sh.filter;
        (sh.tables ??= []).push({ ...b, name: nextTableName(wb), cols, style: 'TableStyleMedium2', stripes: true, filter: {} }); applyFilters(sh, val);
      });
      toast(root, `Utworzono tabelę „${sh.tables![sh.tables!.length - 1].name}”. Wpis pod tabelą sam ją powiększy.`); return;
    }
    const m = modal(`<h3>Tabela</h3><div class="grid2"><label>Nazwa<input id="tb-n" type="text" value="${esc(t.name)}"></label><label>Styl<select id="tb-s">${STYLES.concat(t.style && !STYLES.some(([v]) => v === t.style) ? [[t.style, t.style]] : []).map(([v, l]) => `<option value="${esc(v)}"${v === (t.style ?? '') ? ' selected' : ''}>${esc(l)}</option>`).join('')}</select></label></div>
      <label>Zakres<input id="tb-r" type="text" value="${addr(t.r1, t.c1)}:${addr(t.r2, t.c2)}"></label>
      <label class="chk"><input id="tb-z" type="checkbox"${t.stripes ? ' checked' : ''}> Paski co drugi wiersz</label><label class="chk"><input id="tb-t" type="checkbox"${t.totals ? ' checked' : ''}> Wiersz sumy</label><label class="chk"><input id="tb-f" type="checkbox"${t.filter ? ' checked' : ''}> Przyciski filtra</label>
      <div class="row"><button type="button" class="btn" id="tb-x">Zamień na zwykły zakres</button><span class="spacer"></span><button type="button" class="btn" data-x="cancel">Anuluj</button><button class="btn primary">OK</button></div>`);
    m.g('tb-x').addEventListener('click', () => { x.change(() => { tableToRange(wb, sh, t); applyFilters(sh, val); }); m.close(); });
    m.bg.querySelector('form')!.addEventListener('submit', (e) => {
      e.preventDefault(); if (!sh.tables?.includes(t)) { m.close(); return; }
      const name = m.g<HTMLInputElement>('tb-n').value.trim(), p = m.g<HTMLInputElement>('tb-r').value.trim().split(':').map((s) => parseAddr(s)), totals = m.g<HTMLInputElement>('tb-t').checked;
      if (name !== t.name && !validTableName(name, wb, t)) { toast(root, 'Nazwa tabeli jest zajęta albo zawiera niedozwolone znaki.'); return; }
      const [a1, b1] = p; if (!a1 || !b1 || a1.r !== t.r1 || b1.r <= a1.r || b1.c < a1.c || b1.c >= MAX_COLS || a1.c !== t.c1) { toast(root, 'Podaj zakres zaczynający się od tego samego nagłówka, np. ' + addr(t.r1, t.c1) + ':D20.'); return; }
      if (totals && !t.totals && Array.from({ length: t.c2 - t.c1 + 1 }, (_, i) => sh.cells[key(b1.r + 1, t.c1 + i)]).some((q) => q?.v !== undefined || q?.f !== undefined)) { toast(root, 'Wiersz pod tabelą nie jest pusty. Zwolnij go, aby dodać sumę.'); return; }
      x.change(() => {
        if (name !== t.name) renameTable(wb, t, name);
        t.style = m.g<HTMLSelectElement>('tb-s').value || undefined; if (m.g<HTMLInputElement>('tb-z').checked) t.stripes = true; else delete t.stripes;
        if (m.g<HTMLInputElement>('tb-f').checked) t.filter ??= {}; else delete t.filter;
        while (t.cols.length > b1.c - t.c1 + 1) { t.cols.pop(); delete t.colId?.[t.cols.length]; }
        for (let c = t.c1 + t.cols.length; c <= b1.c; c++) t.cols.push(uniqueColumn(filterValue(val(t.r1, c)).trim() || 'Kolumna', t.cols));
        t.r2 = b1.r; t.c2 = b1.c;
        if (totals && !t.totals) {
          t.totals = true; t.r2++; sh.cells[key(t.r2, t.c1)] = { ...sh.cells[key(t.r2, t.c1)], v: 'Suma' }; (t.colx ??= {})[0] = { attrs: { totalsRowLabel: 'Suma' }, xml: '' };
          for (let c = t.c2; c > t.c1; c--) if (Array.from({ length: Math.min(50, dataBottom(t) - dataTop(t) + 1) }, (_, i) => val(dataTop(t) + i, c)).some((v) => typeof v === 'number')) { sh.cells[key(t.r2, c)] = { ...sh.cells[key(t.r2, c)], f: `SUBTOTAL(109,${t.name}[${t.cols[c - t.c1].replace(/['\[\]#@]/g, "'$&")}])` }; t.colx[c - t.c1] = { attrs: { totalsRowFunction: 'sum' }, xml: '' }; break; }
        } else if (!totals && t.totals) { for (let c = t.c1; c <= t.c2; c++) delete sh.cells[key(t.r2, c)]; delete t.totals; t.r2--; for (const v of Object.values(t.colx ?? {})) for (const k of ['totalsRowLabel', 'totalsRowFunction']) delete v.attrs[k]; }
        syncTables(wb); applyFilters(sh, val);
      });
      m.close();
    });
  }

  // ---------- łącza
  const linkAt = (r: number, c: number) => x.sheet().links?.find((g) => inRect(g, r, c));
  function linkDialog() {
    const sh = x.sheet(), a = x.active(), old = linkAt(a.r, a.c), cell = getCell(sh, a.r, a.c);
    const m = modal(`<h3>Łącze — ${addr(a.r, a.c)}</h3><label>Tekst<input id="ln-t" type="text" value="${esc(filterValue(val(a.r, a.c)))}"${cell?.f !== undefined ? ' disabled' : ''}></label>
      <label>Adres strony, e-mail albo komórka (np. Arkusz2!A1)<input id="ln-u" type="text" value="${esc(old?.url ?? (old?.loc ? '#' + old.loc : ''))}"></label>
      <div class="row">${old ? '<button type="button" class="btn" id="ln-x">Usuń łącze</button>' : ''}<span class="spacer"></span><button type="button" class="btn" data-x="cancel">Anuluj</button><button class="btn primary">OK</button></div>`);
    m.g<HTMLInputElement>('ln-u').focus();
    if (old) m.g('ln-x').addEventListener('click', () => { x.change(() => { sh.links = sh.links!.filter((g) => g !== old); if (!sh.links.length) delete sh.links; }); m.close(); });
    m.bg.querySelector('form')!.addEventListener('submit', (e) => {
      e.preventDefault(); const raw = m.g<HTMLInputElement>('ln-u').value.trim(), text = m.g<HTMLInputElement>('ln-t').value; let link: Pick<Link, 'url' | 'loc'> | undefined;
      const inner = raw.replace(/^#/, ''), ref = /^(?:('(?:[^']|'')+'|[^'!]+)!)?\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?$/.exec(inner);
      if (ref) link = { loc: ref[1] ? inner : `'${sh.name.replace(/'/g, "''")}'!${inner}` };
      else if (/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(raw)) link = { url: 'mailto:' + raw };
      else if (/^(https?|mailto|ftp):/i.test(raw)) link = { url: raw };
      else if (/^[\w-]+(\.[\w-]+)+([/?#].*)?$/.test(raw)) link = { url: 'https://' + raw };
      if (!link) { toast(root, 'Podaj adres strony, e-mail albo komórkę, np. Arkusz2!A1.'); return; }
      x.change(() => { sh.links = [...(sh.links ?? []).filter((g) => g !== old), { r1: a.r, c1: a.c, r2: a.r, c2: a.c, ...link }]; if (cell?.f === undefined) sh.cells[key(a.r, a.c)] = { ...cell, v: text || raw }; });
      m.close();
    });
  }
  function openLink(link: Link) {
    if (link.url) { if (/^(https?|mailto|ftp):/i.test(link.url)) window.open(link.url, '_blank', 'noopener'); else toast(root, 'To łącze prowadzi do pliku: ' + link.url); return; }
    const m = /^(?:(.*)!)?\$?([A-Za-z]{1,3}\$?\d+)/.exec(link.loc ?? ''), p = m && parseAddr(m[2].replace('$', '')), name = m?.[1]?.replace(/^'|'$/g, '').replace(/''/g, "'");
    const named = x.wb().names?.find((n) => n.name.toLowerCase() === (link.loc ?? '').toLowerCase()); if (!p && named) { openLink({ ...link, loc: named.ref }); return; }
    const si = name ? x.wb().sheets.findIndex((s) => s.name.toLowerCase() === name.toLowerCase()) : x.si();
    if (p && si >= 0 && !x.wb().sheets[si].visibility) x.go(si, p.r, p.c); else toast(root, 'Nie znaleziono miejsca, do którego prowadzi łącze.');
  }
  /** Łącze komórki: zapisane w arkuszu albo wynikające z formuły HIPERŁĄCZE. */
  function cellLink(r: number, c: number): Link | undefined {
    const own = linkAt(r, c); if (own) return own;
    const f = getCell(x.sheet(), r, c)?.f; if (!f || !/^\s*HYPERLINK\s*\(/i.test(f)) return undefined;
    const v = x.ev().evaluate(f.replace(/^\s*HYPERLINK\s*\(/i, 'LINKTARGET__('), x.si(), r, c); const u = typeof v === 'string' ? v : '';
    return !u ? undefined : u[0] === '#' ? { r1: r, c1: c, r2: r, c2: c, loc: u.slice(1) } : { r1: r, c1: c, r2: r, c2: c, url: u };
  }

  // ---------- układ strony wydruku
  const PAPERS: [number, string][] = [[9, 'A4'], [8, 'A3'], [11, 'A5'], [1, 'Letter'], [5, 'Legal']];
  function pageDialog() {
    const sh = x.sheet(), p: PageSetup = sh.page ?? {}, cm = (v: number) => String(Math.round(v * 254) / 100).replace('.', ','), mg = p.margins ?? { left: 0.47, right: 0.47, top: 0.47, bottom: 0.47, header: 0.3, footer: 0.3 };
    const sec = (s: string | undefined, k: 'L' | 'C' | 'R') => { const m = new RegExp(`&${k}((?:(?!&[LCR])[\\s\\S])*)`).exec(s ?? ''); return m ? m[1] : k === 'C' && s && !/&[LCR]/.test(s) ? s : ''; };
    const hf = (id: string, s: string | undefined) => `<div class="grid3">${(['L', 'C', 'R'] as const).map((k) => `<label>${{ L: 'z lewej', C: 'na środku', R: 'z prawej' }[k]}<input id="${id}${k}" type="text" value="${esc(sec(s, k))}"></label>`).join('')}</div>`;
    const m = modal(`<h3>Układ strony — ${esc(sh.name)}</h3>
      <div class="grid3"><label>Orientacja<select id="pg-o"><option value="p">Pionowa</option><option value="l"${p.landscape !== false ? ' selected' : ''}>Pozioma</option></select></label>
      <label>Papier<select id="pg-p">${PAPERS.map(([v, l]) => `<option value="${v}"${v === (p.paper ?? 9) ? ' selected' : ''}>${l}</option>`).join('')}</select></label>
      <label>Skala<select id="pg-f"><option value="w">Dopasuj szerokość do strony</option><option value="1"${p.fitH === 1 ? ' selected' : ''}>Cały arkusz na jednej stronie</option><option value="n"${sh.page && p.fitW === undefined ? ' selected' : ''}>Bez dopasowania (${p.scale ?? 100}%)</option></select></label></div>
      <div class="lbl2">Marginesy (cm)</div><div class="grid4">${(['top', 'bottom', 'left', 'right'] as const).map((k) => `<label>${{ top: 'Górny', bottom: 'Dolny', left: 'Lewy', right: 'Prawy' }[k]}<input id="pg-${k}" type="text" inputmode="decimal" value="${cm(mg[k])}"></label>`).join('')}</div>
      <div class="lbl2">Nagłówek (&amp;P strona, &amp;N liczba stron, &amp;D data, &amp;A nazwa arkusza)</div>${hf('pg-h', p.header)}<div class="lbl2">Stopka</div>${hf('pg-s', p.footer)}
      <div class="grid2"><label>Powtarzaj wiersze u góry (np. 1 albo 1:2)<input id="pg-t" type="text" value="${p.titleRows ? (p.titleRows[0] === p.titleRows[1] ? p.titleRows[0] + 1 : `${p.titleRows[0] + 1}:${p.titleRows[1] + 1}`) : ''}"></label><label class="chk"><input id="pg-g" type="checkbox"${p.grid ? ' checked' : ''}> Drukuj linie siatki</label></div>
      <div class="row"><span class="spacer"></span><button type="button" class="btn" data-x="cancel">Anuluj</button><button class="btn primary">OK</button></div>`);
    m.bg.querySelector('form')!.addEventListener('submit', (e) => {
      e.preventDefault(); const v = (id: string) => m.g<HTMLInputElement>(id).value.trim(), num = (id: string) => { const n = Number(v(id).replace(',', '.')); return v(id) && Number.isFinite(n) && n >= 0 && n <= 12 ? n / 2.54 : null; };
      const [top, bottom, left, right] = ['pg-top', 'pg-bottom', 'pg-left', 'pg-right'].map(num); if (top === null || bottom === null || left === null || right === null) { toast(root, 'Margines musi być liczbą od 0 do 12 cm.'); return; }
      const t = /^(\d+)(?:\s*[:-]\s*(\d+))?$/.exec(v('pg-t')); if (v('pg-t') && !t) { toast(root, 'Podaj wiersze tytułu, np. 1 albo 1:2.'); return; }
      const join = (id: string) => (['L', 'C', 'R'] as const).map((k) => (m.g<HTMLInputElement>(id + k).value ? `&${k}${m.g<HTMLInputElement>(id + k).value}` : '')).join('') || undefined;
      x.change(() => {
        const n: PageSetup = { ...p, landscape: v('pg-o') === 'l', paper: Number(v('pg-p')), margins: { ...mg, top, bottom, left, right }, header: join('pg-h'), footer: join('pg-s') };
        delete n.fitW; delete n.fitH; if (v('pg-f') === 'w') { n.fitW = 1; n.fitH = 0; } else if (v('pg-f') === '1') { n.fitW = 1; n.fitH = 1; }
        if (m.g<HTMLInputElement>('pg-g').checked) n.grid = true; else delete n.grid;
        if (t && Number(t[1]) > 0) { const q1 = Number(t[1]) - 1, q2 = Number(t[2] ?? t[1]) - 1; n.titleRows = [Math.min(q1, q2), Math.max(q1, q2)]; } else delete n.titleRows;
        for (const k of ['header', 'footer'] as const) if (!n[k]) delete n[k];
        sh.page = n;
      });
      m.close();
    });
  }

  // ---------- szukaj wyniku
  function seekDialog() {
    const sh = x.sheet(), si = x.si(), a = x.active(); if (sh.protect) { toast(root, 'Arkusz jest chroniony.'); return; }
    const isF = getCell(sh, a.r, a.c)?.f !== undefined, hint = isF ? suggestInput(sh, a.r, a.c) : undefined, show = (v: number) => String(v).replace('.', ',');
    const m = modal(`<h3>Szukaj wyniku</h3><p class="cmt-e">Program dobierze liczbę w jednej komórce tak, aby formuła w drugiej dała podany wynik.</p>
      <label>Komórka z formułą<input id="gs-t" type="text" autocomplete="off" autocapitalize="characters" value="${isF ? addr(a.r, a.c) : ''}"></label>
      <label>Jaki ma być wynik<input id="gs-v" type="text" autocomplete="off"></label>
      <label>Komórka, którą można zmienić<input id="gs-c" type="text" autocomplete="off" autocapitalize="characters" value="${hint ? addr(hint.r, hint.c) : isF ? '' : addr(a.r, a.c)}"></label>
      <p id="gs-r" role="status" aria-live="polite" hidden></p>
      <div class="row"><span class="spacer"></span><button type="button" class="btn" data-x="cancel">Anuluj</button><button type="button" class="btn" id="gs-ok" hidden>Wstaw do arkusza</button><button class="btn primary" id="gs-go">Szukaj</button></div>`);
    const t = m.g<HTMLInputElement>('gs-t'), v = m.g<HTMLInputElement>('gs-v'), c = m.g<HTMLInputElement>('gs-c'), info = m.g('gs-r'), ok = m.g<HTMLButtonElement>('gs-ok');
    let found: { r: number; c: number; x: number } | undefined;
    const say = (s: string) => { info.textContent = s; info.hidden = !s; };
    const reset = () => { found = undefined; ok.hidden = true; say(''); };
    for (const e of [t, v, c]) e.addEventListener('input', reset);
    (isF ? v : t).focus();
    m.bg.querySelector('form')!.addEventListener('submit', (e) => {
      e.preventDefault(); reset(); if (x.sheet() !== sh || !x.alive()) { m.close(); return; }
      const target = parseAddr(t.value), input = parseAddr(c.value), goal = parseInput(v.value.trim())?.v;
      if (!target || getCell(sh, target.r, target.c)?.f === undefined) { say('Podaj komórkę, w której jest formuła, np. B5.'); t.focus(); return; }
      if (typeof goal !== 'number') { say('Wynik musi być liczbą.'); v.focus(); return; }
      const cell = input && getCell(sh, input.r, input.c);
      if (!input || input.r >= MAX_ROWS || cell?.f !== undefined || (cell?.v !== undefined && typeof cell.v !== 'number')) { say('Podaj komórkę z liczbą, a nie z formułą lub tekstem, np. B3.'); c.focus(); return; }
      const r = goalSeek(x.wb(), si, target, input, goal), at = addr(input.r, input.c), to = addr(target.r, target.c);
      if (!r) { say('Nie udało się policzyć tej formuły.'); return; }
      if (!r.depends) { say(`Wynik w ${to} nie zależy od komórki ${at}.`); return; }
      found = { ...input, x: r.x }; ok.hidden = false;
      say(r.ok ? `Znaleziono: ${at} = ${show(r.x)}.` : `Nie da się uzyskać dokładnie takiego wyniku. Najbliżej: ${at} = ${show(r.x)}, wtedy ${to} = ${show(r.value)}.`);
      ok.focus();
    });
    ok.addEventListener('click', () => {
      const f = found; if (!f || x.sheet() !== sh || !x.alive()) { m.close(); return; }
      x.change(() => setCell(sh, f.r, f.c, { ...getCell(sh, f.r, f.c), v: f.x })); m.close();
    });
  }

  // ---------- dodatkowe reguły formatowania
  function rulesDialog() {
    const sh = x.sheet(), g = x.range(), a = x.active();
    const list = () => (sh.cfx ?? []).map((r, i) => `<div class="rule-i"><span class="sw" style="background:${r.st?.bg ?? '#fff'};color:${r.st?.color ?? '#000'}">Aa</span> ${esc(r.rects.map((q) => `${addr(q.r1, q.c1)}:${addr(q.r2, q.c2)}`).join(' '))}: ${esc(extraLabel(r))}<button type="button" class="btn" data-del="${i}">Usuń</button></div>`).join('') || '<div class="cmt-e">Brak takich reguł w tym arkuszu.</div>';
    const m = modal(`<h3>Paski danych, ikony i reguły z formułą</h3><div id="xr-l" class="rule-list">${list()}</div><div class="lbl2">Nowa reguła dla zaznaczenia ${addr(g.r1, g.c1)}:${addr(g.r2, g.c2)}</div>
      <label>Rodzaj<select id="xr-k"><option value="dataBar">Paski danych</option><option value="iconSet">Ikony</option><option value="expression">Formuła</option><option value="duplicateValues">Powtarzające się wartości</option><option value="uniqueValues">Wartości bez powtórzeń</option><option value="top">Najwyższe wartości</option><option value="bottom">Najniższe wartości</option><option value="above">Powyżej średniej</option><option value="below">Poniżej średniej</option></select></label>
      <label id="xr-il">Zestaw ikon<select id="xr-i"><option value="3Arrows">Strzałki</option><option value="3TrafficLights1">Światła</option><option value="3Symbols">Znaki ✖ ! ✔</option><option value="3Flags">Flagi</option><option value="5Rating">Słupki (5)</option><option value="5Quarters">Koła (5)</option></select></label>
      <label id="xr-fl">Formuła dla komórki ${addr(g.r1, g.c1)}, np. =$B${g.r1 + 1}&gt;100<input id="xr-f" type="text"></label><label id="xr-nl">Ile pozycji<input id="xr-n" type="number" min="1" max="1000" value="10"></label>
      <div class="grid3"><label id="xr-cl">Kolor tekstu<input id="xr-c" type="color" value="#9c0006"></label><label>Kolor tła / paska<input id="xr-b" type="color" value="#ffc7ce"></label></div>
      <div class="row"><span class="spacer"></span><button type="button" class="btn" data-x="cancel">Zamknij</button><button class="btn primary">Dodaj regułę</button></div>`);
    const kind = m.g<HTMLSelectElement>('xr-k'), col = m.g<HTMLInputElement>('xr-b');
    const upd = () => { const k = kind.value; m.g('xr-il').hidden = k !== 'iconSet'; m.g('xr-fl').hidden = k !== 'expression'; m.g('xr-nl').hidden = k !== 'top' && k !== 'bottom'; m.g('xr-cl').hidden = k === 'dataBar' || k === 'iconSet'; if (k === 'dataBar' && col.value === '#ffc7ce') col.value = '#638ec6'; else if (k !== 'dataBar' && col.value === '#638ec6') col.value = '#ffc7ce'; };
    kind.addEventListener('change', upd); upd();
    m.bg.addEventListener('click', (e) => { const d = (e.target as HTMLElement).dataset.del; if (d === undefined) return; x.change(() => { sh.cfx!.splice(Number(d), 1); if (!sh.cfx!.length) delete sh.cfx; }); m.g('xr-l').innerHTML = list(); });
    m.bg.querySelector('form')!.addEventListener('submit', (e) => {
      e.preventDefault(); if (x.sheet() !== sh) { m.close(); return; }
      const k = kind.value, f = m.g<HTMLInputElement>('xr-f').value.trim().replace(/^=/, ''), n = Math.max(1, Number(m.g<HTMLInputElement>('xr-n').value) || 10);
      if (k === 'expression' && !f) { toast(root, 'Wpisz formułę, np. =$B2>100.'); return; }
      const nr: NewRule = k === 'dataBar' ? { kind: k, color: col.value } : k === 'iconSet' ? { kind: k, set: m.g<HTMLSelectElement>('xr-i').value } : k === 'expression' ? { kind: k, formula: x2norm(f) } : k === 'top' || k === 'bottom' ? { kind: 'top10', rank: n, bottom: k === 'bottom' } : k === 'above' || k === 'below' ? { kind: 'aboveAverage', above: k === 'above' } : { kind: k as 'duplicateValues' };
      x.change(() => { (sh.cfx ??= []).push(makeRule(sh, g, nr, { color: m.g<HTMLInputElement>('xr-c').value, bg: col.value })); }); m.g('xr-l').innerHTML = list();
    });
    void a;
  }
  let x2norm = (s: string) => s;
  return { toggleFilter, openFilter, pickList, tableDialog, linkDialog, openLink, cellLink, pageDialog, rulesDialog, seekDialog, closePop, setSort: (f: typeof sortRange) => { sortRange = f; }, setNormalize: (f: (s: string) => string) => { x2norm = f; } };
}
export type { DataTable };
