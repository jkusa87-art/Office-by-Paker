// „Szukaj wyniku”: dobiera liczbę w jednej komórce tak, aby formuła w drugiej dała żądaną wartość.
import { key, type Sheet, type Workbook } from './model';
import { Evaluator, parseFormula, type Node } from './formula';

export interface SeekResult { x: number; value: number; ok: boolean; depends: boolean }

/** Szuka x, dla którego f(x) = goal. f zwraca null, gdy wyniku nie da się policzyć. */
export function solveFor(f: (x: number) => number | null, goal: number, x0: number, limitMs = 8000): SeekResult | null {
  const until = Date.now() + limitMs, seen = new Map<number, number | null>(), scale = Math.max(1, Math.abs(goal));
  const exact = scale * 1e-10, fine = scale * 1e-6;
  let best: { x: number; g: number } | undefined, late = false;
  const g = (x: number): number | null => {
    const old = seen.get(x); if (old !== undefined) return old;
    if (Date.now() > until || !Number.isFinite(x)) { late ||= Number.isFinite(x); return null; }
    const v = f(x), d = v === null || !Number.isFinite(v) ? null : v - goal; seen.set(x, d);
    if (d !== null && (!best || Math.abs(d) < Math.abs(best.g) || (Math.abs(d) === Math.abs(best.g) && Math.abs(x - x0) < Math.abs(best.x - x0)))) best = { x, g: d };
    return d;
  };
  const done = () => !!best && Math.abs(best.g) <= exact;
  const points = () => [...seen].filter((p): p is [number, number] => p[1] !== null).sort((a, b) => a[0] - b[0]);
  /** Zmiana znaku między a i b: zawężanie, aż zostanie miejsce zerowe (albo skok). */
  const narrow = (a: number, ga: number, b: number, gb: number) => {
    for (let i = 0; i < 200 && !done() && !late; i++) {
      // na przemian sieczna i połowienie: szybko dla zwykłych formuł, pewnie dla pozostałych
      let m = i % 2 ? (a + b) / 2 : a - (ga * (b - a)) / (gb - ga);
      if (!(m > a && m < b)) m = (a + b) / 2;
      if (m <= a || m >= b) return;
      const gm = g(m); if (gm === null) return;
      if (Math.sign(gm) === Math.sign(ga)) { a = m; ga = gm; } else { b = m; gb = gm; }
    }
  };
  const crossings = () => {
    const p = points(), pairs = p.slice(1).map((q, i) => [p[i], q] as const).filter(([a, b]) => Math.sign(a[1]) !== Math.sign(b[1]));
    const far = ([a, b]: readonly [[number, number], [number, number]]) => (a[0] <= x0 && b[0] >= x0 ? 0 : Math.min(Math.abs(a[0] - x0), Math.abs(b[0] - x0)));
    for (const [a, b] of pairs.sort((p1, p2) => far(p1) - far(p2)).slice(0, 12)) { narrow(a[0], a[1], b[0], b[1]); if (best && Math.abs(best.g) <= fine) return; }
  };
  const settled = () => !!best && Math.abs(best.g) <= fine;

  g(x0); if (!done()) g(0);
  const first = Math.max(Math.abs(x0) * 0.01, 0.01);
  for (const dir of [1, -1]) {
    let ok = x0, bad: number | undefined;
    for (let i = 0, s = first; i < 60 && !done() && !late; i++, s *= 2) {
      const x = x0 + dir * s, v = g(x);
      if (v === null) { if (seen.get(ok) != null) bad = x; break; }
      ok = x;
    }
    // Formuła przestaje działać za pewną granicą (pierwiastek, logarytm): sprawdzamy też miejsca tuż przy niej.
    for (let i = 0; bad !== undefined && i < 50 && !done(); i++) { const m: number = (ok + bad) / 2; if (m === ok || m === bad) break; if (g(m) === null) bad = m; else ok = m; }
  }
  if (!points().length) for (const x of [1, 100, 10000, -1, 0.5, 1e-3, 1e6]) g(x);
  if (!best) return null;
  if (!done()) crossings();
  if (!settled()) {
    // Brak przejścia przez cel: szukamy miejsca, w którym formuła jest najbliżej celu (np. wierzchołek paraboli).
    const p = points(), at = p.map((q, i) => [Math.abs(q[1]), i]).sort((a, b) => a[0] - b[0]).slice(0, 3).map((q) => q[1]), R = (Math.sqrt(5) - 1) / 2;
    for (const i of at) {
      let a = p[Math.max(0, i - 1)][0], b = p[Math.min(p.length - 1, i + 1)][0];
      for (let k = 0; k < 90 && !done() && !late && b - a > Math.abs(a + b) * 1e-15; k++) {
        const u = b - R * (b - a), w = a + R * (b - a), gu = g(u), gw = g(w); if (gu === null || gw === null) break;
        if (Math.abs(gu) <= Math.abs(gw)) b = w; else a = u;
      }
    }
    if (!done()) crossings();
  }
  // Zamiast 999,9999999998 podajemy 1000, jeśli wynik jest równie dobry.
  const found = best as { x: number; g: number };
  let out = found;
  if (Math.abs(found.x) < 1e15) for (let d = 0; d <= 12; d++) {
    const x = Number(found.x.toFixed(d)), v = f(x);
    if (v !== null && Math.abs(v - goal) <= Math.max(Math.abs(found.g), exact)) { out = { x, g: v - goal }; break; }
  }
  const values = points().map((q) => q[1]);
  return { x: out.x, value: out.g + goal, ok: Math.abs(out.g) <= fine, depends: values.some((v) => v !== values[0]) };
}

/** Liczy na kopii arkusza – skoroszyt użytkownika zostaje bez zmian. */
export function goalSeek(wb: Workbook, si: number, target: { r: number; c: number }, changing: { r: number; c: number }, goal: number): SeekResult | null {
  const copy: Workbook = { ...wb, sheets: wb.sheets.map((s, i) => (i === si ? { ...s, cells: { ...s.cells } } : s)) };
  const cells = copy.sheets[si].cells, k = key(changing.r, changing.c), old = cells[k]; let ev = new Evaluator(copy);
  return solveFor((x) => {
    const before = cells[k]; cells[k] = { ...before, v: x };
    if (!ev.touch(si, k, before)) ev = new Evaluator(copy);
    const v = ev.value(si, target.r, target.c); return typeof v === 'number' ? v : null;
  }, goal, typeof old?.v === 'number' ? old.v : 0);
}

/** Podpowiedź: pierwsza zwykła liczba, od której zależy formuła. */
export function suggestInput(sh: Sheet, r: number, c: number): { r: number; c: number } | undefined {
  const seen = new Set<string>(), queue = [key(r, c)];
  while (queue.length && seen.size < 500) {
    const k = queue.shift()!; if (seen.has(k)) continue; seen.add(k);
    const cell = sh.cells[k]; if (!cell) continue;
    if (cell.f === undefined) { if (typeof cell.v === 'number') { const [a, b] = k.split(',').map(Number); return { r: a, c: b }; } continue; }
    const walk = (n: Node): void => {
      if (n.t === 'ref' && (!n.sheet || n.sheet.toLowerCase() === sh.name.toLowerCase())) queue.push(key(n.r, n.c));
      else if (n.t === 'bin') { walk(n.a); walk(n.b); } else if (n.t === 'un' || n.t === 'pct') walk(n.a); else if (n.t === 'fn') n.args.forEach(walk);
    };
    try { walk(parseFormula(cell.f)); } catch { /* niepoprawna formuła nie ma podpowiedzi */ }
  }
  return undefined;
}
