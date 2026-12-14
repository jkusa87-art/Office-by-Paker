// Silnik formuł: tokenizer -> parser -> ewaluator. Przechowujemy formuły w angielskich nazwach
// (jak w XLSX/ODS); polskie nazwy funkcji są tłumaczone przy wpisywaniu.
import { Workbook, colIndex, colName, getCell } from './model';

export class Err { constructor(public code: string) {} toString() { return this.code; } }
export type Val = number | string | boolean | null | Err;
export const isErr = (v: unknown): v is Err => v instanceof Err;

const PL: Record<string, string> = {
  'SUMA': 'SUM', 'ŚREDNIA': 'AVERAGE', 'ILE.LICZB': 'COUNT', 'ILE.NIEPUSTYCH': 'COUNTA', 'JEŻELI': 'IF',
  'JEŻELI.BŁĄD': 'IFERROR', 'ZAOKR': 'ROUND', 'PIERWIASTEK': 'SQRT', 'DŁ': 'LEN', 'LITERY.WIELKIE': 'UPPER',
  'LITERY.MAŁE': 'LOWER', 'DZIŚ': 'TODAY', 'TERAZ': 'NOW', 'LUB': 'OR', 'ORAZ': 'AND', 'NIE': 'NOT',
  'SUMA.JEŻELI': 'SUMIF', 'ILE.JEŻELI': 'COUNTIF', 'ZŁĄCZ.TEKSTY': 'CONCATENATE', 'MEDIANA': 'MEDIAN',
  'WYSZUKAJ.PIONOWO': 'VLOOKUP', 'LEWY': 'LEFT', 'PRAWY': 'RIGHT', 'FRAGMENT.TEKSTU': 'MID',
  'USUŃ.ZBĘDNE.ODSTĘPY': 'TRIM', 'MOD': 'MOD', 'ZAOKR.W.GÓRĘ': 'ROUNDUP', 'ZAOKR.W.DÓŁ': 'ROUNDDOWN',
  'CAŁKOWITA': 'INT', 'POTĘGA': 'POWER', 'ILE.PUSTYCH': 'COUNTBLANK',
};

// ---------------- tokenizer ----------------
type Tok = { t: 'num' | 'str' | 'ref' | 'id' | 'op' | 'sep' | 'lp' | 'rp'; v: string };
function tokenize(src: string): Tok[] {
  const out: Tok[] = [];
  let i = 0;
  while (i < src.length) {
    const ch = src[i];
    if (/\s/.test(ch)) { i++; continue; }
    if (ch === '"') {
      let j = i + 1, s = '';
      while (j < src.length) {
        if (src[j] === '"') { if (src[j + 1] === '"') { s += '"'; j += 2; continue; } break; }
        s += src[j++];
      }
      out.push({ t: 'str', v: s }); i = j + 1; continue;
    }
    const rest = src.slice(i);
    let m = /^(\d+([.]\d*)?|[.]\d+)([eE][+-]?\d+)?/.exec(rest);
    if (m) { out.push({ t: 'num', v: m[0] }); i += m[0].length; continue; }
    // referencja (opcjonalnie z arkuszem) lub zakres
    m = /^((?:'[^']+'|[\p{L}_][\p{L}\p{N}_]*)!)?\$?[A-Za-z]{1,3}\$?\d+(:\$?[A-Za-z]{1,3}\$?\d+)?(?![\p{L}\p{N}_(])/u.exec(rest);
    if (m) { out.push({ t: 'ref', v: m[0] }); i += m[0].length; continue; }
    m = /^[\p{L}_][\p{L}\p{N}_.]*/u.exec(rest);
    if (m) { out.push({ t: 'id', v: m[0] }); i += m[0].length; continue; }
    m = /^(<>|<=|>=|[-+*/^&=<>%])/.exec(rest);
    if (m) { out.push({ t: 'op', v: m[0] }); i += m[0].length; continue; }
    if (ch === '(') { out.push({ t: 'lp', v: ch }); i++; continue; }
    if (ch === ')') { out.push({ t: 'rp', v: ch }); i++; continue; }
    if (ch === ',' || ch === ';') { out.push({ t: 'sep', v: ',' }); i++; continue; }
    throw new Err('#NAZWA?');
  }
  return out;
}

// ---------------- parser ----------------
export type Node =
  | { t: 'num'; v: number } | { t: 'str'; v: string } | { t: 'bool'; v: boolean }
  | { t: 'ref'; sheet?: string; r: number; c: number }
  | { t: 'range'; sheet?: string; r1: number; c1: number; r2: number; c2: number }
  | { t: 'bin'; op: string; a: Node; b: Node } | { t: 'un'; op: string; a: Node }
  | { t: 'pct'; a: Node } | { t: 'fn'; name: string; args: Node[] };

function parseRef(v: string): Node {
  let sheet: string | undefined;
  const bang = v.lastIndexOf('!');
  if (bang >= 0) { sheet = v.slice(0, bang).replace(/^'|'$/g, ''); v = v.slice(bang + 1); }
  const one = (s: string) => { const m = /^\$?([A-Za-z]{1,3})\$?(\d+)$/.exec(s)!; return { c: colIndex(m[1]), r: parseInt(m[2], 10) - 1 }; };
  if (v.includes(':')) {
    const [a, b] = v.split(':').map(one);
    return { t: 'range', sheet, r1: Math.min(a.r, b.r), c1: Math.min(a.c, b.c), r2: Math.max(a.r, b.r), c2: Math.max(a.c, b.c) };
  }
  const a = one(v);
  return { t: 'ref', sheet, r: a.r, c: a.c };
}

export function parseFormula(src: string): Node {
  const toks = tokenize(src);
  let p = 0;
  const peek = () => toks[p];
  const next = () => toks[p++];
  const prec: Record<string, number> = { '=': 1, '<>': 1, '<': 1, '>': 1, '<=': 1, '>=': 1, '&': 2, '+': 3, '-': 3, '*': 4, '/': 4, '^': 5 };
  function primary(): Node {
    const tk = next();
    if (!tk) throw new Err('#BŁĄD!');
    switch (tk.t) {
      case 'num': return { t: 'num', v: parseFloat(tk.v) };
      case 'str': return { t: 'str', v: tk.v };
      case 'ref': return parseRef(tk.v);
      case 'lp': { const e = expr(1); if (next()?.t !== 'rp') throw new Err('#BŁĄD!'); return e; }
      case 'id': {
        const up = tk.v.toUpperCase();
        if (peek()?.t === 'lp') {
          next();
          const args: Node[] = [];
          if (peek()?.t === 'rp') next();
          else {
            for (;;) {
              args.push(expr(1));
              const n = next();
              if (n?.t === 'rp') break;
              if (n?.t !== 'sep') throw new Err('#BŁĄD!');
            }
          }
          return { t: 'fn', name: PL[up] ?? up, args };
        }
        if (up === 'TRUE' || up === 'PRAWDA') return { t: 'bool', v: true };
        if (up === 'FALSE' || up === 'FAŁSZ') return { t: 'bool', v: false };
        throw new Err('#NAZWA?');
      }
      case 'op':
        if (tk.v === '-' || tk.v === '+') { const a = unaryOperand(); return tk.v === '-' ? { t: 'un', op: '-', a } : a; }
        throw new Err('#BŁĄD!');
      default: throw new Err('#BŁĄD!');
    }
  }
  function unaryOperand(): Node { return postfix(primary()); }
  function postfix(n: Node): Node {
    while (peek()?.t === 'op' && peek().v === '%') { next(); n = { t: 'pct', a: n }; }
    return n;
  }
  function expr(minPrec: number): Node {
    let left = postfix(primary());
    for (;;) {
      const tk = peek();
      if (!tk || tk.t !== 'op' || tk.v === '%') break;
      const pr = prec[tk.v];
      if (pr === undefined || pr < minPrec) break;
      next();
      const right = expr(pr + 1);
      left = { t: 'bin', op: tk.v, a: left, b: right };
    }
    return left;
  }
  const ast = expr(1);
  if (p < toks.length) throw new Err('#BŁĄD!');
  return ast;
}

// ---------------- ewaluator ----------------
export class Evaluator {
  private memo = new Map<string, Val>();
  private stack = new Set<string>();
  private asts = new Map<string, Node | Err>();
  constructor(private wb: Workbook) {}

  private sheetIdx(name: string | undefined, cur: number): number {
    if (!name) return cur;
    const i = this.wb.sheets.findIndex((s) => s.name.toLowerCase() === name.toLowerCase());
    return i;
  }

  value(si: number, r: number, c: number): Val {
    const k = `${si}:${r},${c}`;
    if (this.memo.has(k)) return this.memo.get(k)!;
    const cell = getCell(this.wb.sheets[si], r, c);
    let v: Val;
    if (!cell) v = null;
    else if (cell.f !== undefined) {
      if (this.stack.has(k)) return new Err('#CYKL!');
      this.stack.add(k);
      try {
        let ast = this.asts.get(cell.f);
        if (!ast) { try { ast = parseFormula(cell.f); } catch (e) { ast = e instanceof Err ? e : new Err('#BŁĄD!'); } this.asts.set(cell.f, ast); }
        v = isErr(ast) ? ast : this.scalar(this.ev(ast, si));
      } catch (e) { v = e instanceof Err ? e : new Err('#BŁĄD!'); }
      // nieobsługiwana funkcja z pliku: pokaż wartość zapisaną w pliku (cache)
      if (isErr(v) && v.code === '#NAZWA?' && cell.v !== undefined) v = cell.v;
      this.stack.delete(k);
    } else v = cell.v ?? null;
    this.memo.set(k, v);
    return v;
  }

  private scalar(v: Val | Val[][]): Val {
    if (Array.isArray(v)) return v[0]?.[0] ?? null;
    return v;
  }

  private ev(n: Node, si: number): Val | Val[][] {
    switch (n.t) {
      case 'num': case 'str': case 'bool': return n.v;
      case 'ref': {
        const s = this.sheetIdx(n.sheet, si);
        if (s < 0) return new Err('#ADR!');
        return this.value(s, n.r, n.c);
      }
      case 'range': {
        const s = this.sheetIdx(n.sheet, si);
        if (s < 0) return new Err('#ADR!');
        const rows: Val[][] = [];
        for (let r = n.r1; r <= n.r2; r++) {
          const row: Val[] = [];
          for (let c = n.c1; c <= n.c2; c++) row.push(this.value(s, r, c));
          rows.push(row);
        }
        return rows;
      }
      case 'un': { const a = this.num(this.ev(n.a, si)); return isErr(a) ? a : -a; }
      case 'pct': { const a = this.num(this.ev(n.a, si)); return isErr(a) ? a : a / 100; }
      case 'bin': {
        const a = this.scalar(this.ev(n.a, si)), b = this.scalar(this.ev(n.b, si));
        if (isErr(a)) return a;
        if (isErr(b)) return b;
        if (n.op === '&') return this.str(a) + this.str(b);
        if (['=', '<>', '<', '>', '<=', '>='].includes(n.op)) return compare(a, b, n.op);
        const x = this.num(a), y = this.num(b);
        if (isErr(x)) return x;
        if (isErr(y)) return y;
        switch (n.op) {
          case '+': return x + y;
          case '-': return x - y;
          case '*': return x * y;
          case '/': return y === 0 ? new Err('#DZIEL/0!') : x / y;
          case '^': { const r = Math.pow(x, y); return Number.isFinite(r) ? r : new Err('#LICZBA!'); }
        }
        return new Err('#BŁĄD!');
      }
      case 'fn': return this.call(n.name, n.args, si);
    }
  }

  num(v: Val | Val[][]): number | Err {
    const s = this.scalar(v);
    if (isErr(s)) return s;
    if (s === null || s === '') return 0;
    if (typeof s === 'number') return s;
    if (typeof s === 'boolean') return s ? 1 : 0;
    const n = Number(String(s).replace(',', '.'));
    return Number.isNaN(n) ? new Err('#ARG!') : n;
  }
  str(v: Val): string {
    if (v === null) return '';
    if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
    return String(v);
  }
  private flat(args: Node[], si: number, onlyNumbers: boolean): (number | Err)[] {
    const out: (number | Err)[] = [];
    for (const a of args) {
      const v = this.ev(a, si);
      if (Array.isArray(v)) {
        for (const row of v) for (const x of row) {
          if (isErr(x)) out.push(x);
          else if (typeof x === 'number') out.push(x);
          else if (!onlyNumbers && typeof x === 'boolean') out.push(x ? 1 : 0);
        }
      } else if (isErr(v)) out.push(v);
      else if (v !== null && v !== '') { const n = this.num(v); if (!isErr(n) || !onlyNumbers) out.push(n); }
    }
    return out;
  }
  private cells(a: Node, si: number): Val[] {
    const v = this.ev(a, si);
    return Array.isArray(v) ? v.flat() : [v];
  }

  private call(name: string, args: Node[], si: number): Val | Val[][] {
    const nums = () => this.flat(args, si, true);
    const firstErr = (xs: (number | Err)[]) => xs.find(isErr) as Err | undefined;
    const arg = (i: number): Val => this.scalar(this.ev(args[i], si));
    const n = (i: number, d = 0): number | Err => (args[i] ? this.num(this.ev(args[i], si)) : d);
    switch (name) {
      case 'SUM': { const x = nums(); return firstErr(x) ?? (x as number[]).reduce((a, b) => a + b, 0); }
      case 'AVERAGE': { const x = nums(); return firstErr(x) ?? (x.length ? (x as number[]).reduce((a, b) => a + b, 0) / x.length : new Err('#DZIEL/0!')); }
      case 'MIN': { const x = nums(); return firstErr(x) ?? (x.length ? Math.min(...(x as number[])) : 0); }
      case 'MAX': { const x = nums(); return firstErr(x) ?? (x.length ? Math.max(...(x as number[])) : 0); }
      case 'MEDIAN': {
        const x = nums(); const e = firstErr(x); if (e) return e;
        if (!x.length) return new Err('#LICZBA!');
        const s = [...(x as number[])].sort((a, b) => a - b), m = s.length >> 1;
        return s.length % 2 ? s[m] : (s[m - 1] + s[m]) / 2;
      }
      case 'COUNT': return nums().filter((x) => !isErr(x)).length;
      case 'COUNTA': { let k = 0; for (const a of args) for (const v of this.cells(a, si)) if (v !== null && v !== '') k++; return k; }
      case 'COUNTBLANK': { let k = 0; for (const a of args) for (const v of this.cells(a, si)) if (v === null || v === '') k++; return k; }
      case 'IF': {
        const c = arg(0); if (isErr(c)) return c;
        const t = this.truthy(c);
        const pick = t ? args[1] : args[2];
        return pick ? this.scalar(this.ev(pick, si)) : t;
      }
      case 'IFERROR': { const v = arg(0); return isErr(v) ? arg(1) : v; }
      case 'AND': case 'OR': {
        const vs = args.flatMap((a) => this.cells(a, si)).filter((v) => v !== null && v !== '');
        const e = vs.find(isErr); if (e) return e as Err;
        const bs = vs.map((v) => this.truthy(v));
        return name === 'AND' ? bs.every(Boolean) : bs.some(Boolean);
      }
      case 'NOT': { const v = arg(0); return isErr(v) ? v : !this.truthy(v); }
      case 'ROUND': case 'ROUNDUP': case 'ROUNDDOWN': {
        const x = n(0), d = n(1, 0);
        if (isErr(x)) return x; if (isErr(d)) return d;
        const f = Math.pow(10, d);
        const fn = name === 'ROUND' ? (v: number) => Math.sign(v) * Math.round(Math.abs(v) * f + 1e-9) / f
          : name === 'ROUNDUP' ? (v: number) => Math.sign(v) * Math.ceil(Math.abs(v) * f - 1e-9) / f
          : (v: number) => Math.sign(v) * Math.floor(Math.abs(v) * f + 1e-9) / f;
        return fn(x);
      }
      case 'ABS': { const x = n(0); return isErr(x) ? x : Math.abs(x); }
      case 'INT': { const x = n(0); return isErr(x) ? x : Math.floor(x); }
      case 'SQRT': { const x = n(0); return isErr(x) ? x : x < 0 ? new Err('#LICZBA!') : Math.sqrt(x); }
      case 'POWER': { const x = n(0), y = n(1); return isErr(x) ? x : isErr(y) ? y : Math.pow(x, y); }
      case 'MOD': { const x = n(0), y = n(1); return isErr(x) ? x : isErr(y) ? y : y === 0 ? new Err('#DZIEL/0!') : x - y * Math.floor(x / y); }
      case 'PI': return Math.PI;
      case 'TODAY': { const d = new Date(); return Math.floor((Date.UTC(d.getFullYear(), d.getMonth(), d.getDate()) / 86400000) + 25569); }
      case 'NOW': return Date.now() / 86400000 + 25569;
      case 'LEN': return this.str(arg(0)).length;
      case 'UPPER': return this.str(arg(0)).toUpperCase();
      case 'LOWER': return this.str(arg(0)).toLowerCase();
      case 'TRIM': return this.str(arg(0)).trim().replace(/\s+/g, ' ');
      case 'LEFT': { const k = n(1, 1); return isErr(k) ? k : this.str(arg(0)).slice(0, k); }
      case 'RIGHT': { const k = n(1, 1); return isErr(k) ? k : k === 0 ? '' : this.str(arg(0)).slice(-k); }
      case 'MID': { const s = n(1), k = n(2); return isErr(s) ? s : isErr(k) ? k : this.str(arg(0)).substr(s - 1, k); }
      case 'CONCAT': case 'CONCATENATE': return args.flatMap((a) => this.cells(a, si)).map((v) => (isErr(v) ? v.code : this.str(v))).join('');
      case 'SUMIF': case 'COUNTIF': case 'AVERAGEIF': {
        const rng = this.cells(args[0], si);
        const test = criterion(this.scalar(this.ev(args[1], si)));
        const sumRng = name === 'COUNTIF' ? rng : args[2] ? this.cells(args[2], si) : rng;
        let s = 0, k = 0;
        rng.forEach((v, i) => { if (test(v)) { k++; const x = sumRng[i]; if (typeof x === 'number') s += x; } });
        return name === 'COUNTIF' ? k : name === 'SUMIF' ? s : k ? s / k : new Err('#DZIEL/0!');
      }
      case 'VLOOKUP': {
        const key = arg(0); const tbl = this.ev(args[1], si); const col = n(2);
        const exact = args[3] ? !this.truthy(arg(3)) : false;
        if (!Array.isArray(tbl) || isErr(col)) return new Err('#ARG!');
        let found: Val[] | undefined;
        for (const row of tbl) {
          const k = row[0];
          if (exact ? compare(k, key, '=') === true : (typeof k === typeof key && (k as number) <= (key as number))) { found = row; if (exact) break; }
        }
        if (!found) return new Err('#N/D!');
        return found[col - 1] ?? new Err('#ADR!');
      }
      default: return new Err('#NAZWA?');
    }
  }

  truthy(v: Val): boolean {
    if (typeof v === 'string') return /^(true|prawda)$/i.test(v) || (v !== '' && !/^(false|fałsz)$/i.test(v) && Number(v) !== 0 && !Number.isNaN(Number(v)));
    return !!v;
  }
}

function compare(a: Val, b: Val, op: string): boolean {
  const norm = (v: Val) => (v === null ? '' : v);
  let x = norm(a), y = norm(b);
  if (typeof x === 'string' && typeof y === 'string') { x = x.toLowerCase(); y = y.toLowerCase(); }
  else if (typeof x !== typeof y) { // liczby < tekst < logiczne
    const rank = (v: unknown) => (typeof v === 'number' ? 0 : typeof v === 'string' ? 1 : 2);
    if (x === '' && typeof y === 'number') x = 0; else if (y === '' && typeof x === 'number') y = 0;
    else { x = rank(x); y = rank(y); }
  }
  switch (op) {
    case '=': return x === y; case '<>': return x !== y;
    case '<': return x < y; case '>': return x > y; case '<=': return x <= y; default: return x >= y;
  }
}

function criterion(c: Val): (v: Val) => boolean {
  if (typeof c === 'string') {
    const m = /^(<>|<=|>=|=|<|>)(.*)$/.exec(c);
    if (m) {
      const rhs = m[2] !== '' && !Number.isNaN(Number(m[2])) ? Number(m[2]) : m[2];
      return (v) => compare(v, rhs, m[1]);
    }
    if (/[*?]/.test(c)) {
      const re = new RegExp('^' + c.replace(/[.+^${}()|[\]\\]/g, '\\$&').replace(/\*/g, '.*').replace(/\?/g, '.') + '$', 'i');
      return (v) => typeof v === 'string' && re.test(v);
    }
  }
  return (v) => compare(v, c, '=');
}

// ---------------- narzędzia: przepisywanie referencji ----------------
/** Zamienia referencje w formule funkcją f(sheet, r, c) -> tekst; reszta formuły bez zmian. */
export function mapRefs(src: string, f: (sheet: string | undefined, c1: string, r1: string, c2?: string, r2?: string) => string): string {
  const re = /("([^"]|"")*")|((?:'[^']+'|[\p{L}_][\p{L}\p{N}_]*)!)?(\$?)([A-Za-z]{1,3})(\$?)(\d+)(?::(\$?)([A-Za-z]{1,3})(\$?)(\d+))?(?![\p{L}\p{N}_(])/gu;
  return src.replace(re, (m, str, _a, sheetPart, d1, c1, d2, r1, d3, c2, d4, r2) => {
    if (str) return m;
    const sheet = sheetPart ? sheetPart.slice(0, -1).replace(/^'|'$/g, '') : undefined;
    return f(sheet, d1 + c1.toUpperCase(), d2 + r1, c2 ? d3 + c2.toUpperCase() : undefined, c2 ? d4 + r2 : undefined);
  });
}

/** Przesuwa referencje względne (jak przy kopiowaniu komórki o dr, dc). */
export function shiftFormula(src: string, dr: number, dc: number): string {
  const sh = (c: string, r: string): string => {
    const ac = c.startsWith('$'), ar = r.startsWith('$');
    const ci = colIndex(c.replace('$', '')) + (ac ? 0 : dc);
    const ri = parseInt(r.replace('$', ''), 10) + (ar ? 0 : dr);
    if (ci < 0 || ri < 1) return '#ADR!';
    return `${ac ? '$' : ''}${colName(ci)}${ar ? '$' : ''}${ri}`;
  };
  return mapRefs(src, (sheet, c1, r1, c2, r2) => {
    const pre = sheet ? (/[^\p{L}\p{N}_]/u.test(sheet) ? `'${sheet}'!` : `${sheet}!`) : '';
    return pre + sh(c1, r1) + (c2 ? ':' + sh(c2, r2!) : '');
  });
}

/** Poprawia referencje po wstawieniu (delta>0) lub usunięciu (delta<0) wierszy/kolumn w arkuszu targetSheet. */
export function adjustFormula(src: string, curSheet: string, targetSheet: string, axis: 'row' | 'col', index: number, delta: number): string {
  const part = (s: string) => { const m = /^(\$?)([A-Za-z]+|\d+)$/.exec(s)!; return { abs: m[1], v: m[2] }; };
  const adj = (i: number, isEnd: boolean, single: boolean): number | null => {
    if (delta > 0) return i >= index ? i + delta : i;
    const n = -delta;
    if (i < index) return i;
    if (i >= index + n) return i - n;
    return single ? null : isEnd ? index - 1 : index;
  };
  return mapRefs(src, (sheet, c1, r1, c2, r2) => {
    if ((sheet ?? curSheet).toLowerCase() !== targetSheet.toLowerCase()) {
      const pre = sheet ? (/[^\p{L}\p{N}_]/u.test(sheet) ? `'${sheet}'!` : `${sheet}!`) : '';
      return pre + c1 + r1 + (c2 ? ':' + c2 + r2 : '');
    }
    const one = (c: string, r: string, isEnd: boolean, single: boolean): string | null => {
      const cc = part(c), rr = part(r);
      let ci = colIndex(cc.v), ri = parseInt(rr.v, 10) - 1;
      const na = axis === 'col' ? adj(ci, isEnd, single) : adj(ri, isEnd, single);
      if (na === null || na < 0) return null;
      if (axis === 'col') ci = na; else ri = na;
      return `${cc.abs}${colName(ci)}${rr.abs}${ri + 1}`;
    };
    const pre = sheet ? (/[^\p{L}\p{N}_]/u.test(sheet) ? `'${sheet}'!` : `${sheet}!`) : '';
    if (!c2) { const a = one(c1, r1, false, true); return a ? pre + a : '#ADR!'; }
    const a = one(c1, r1, false, false), b = one(c2, r2!, true, false);
    if (!a || !b) return '#ADR!';
    return pre + a + ':' + b;
  });
}

/** Formuła wpisana przez użytkownika -> postać zapisywana w plikach (angielskie nazwy, przecinki). */
export function normalizeFormula(src: string): string {
  return src.split(/("(?:[^"]|"")*")/).map((part, i) => {
    if (i % 2) return part;
    return part
      .replace(/;/g, ',')
      .replace(/[\p{L}_][\p{L}\p{N}_.]*(?=\()/gu, (id) => PL[id.toUpperCase()] ?? id.toUpperCase())
      .replace(/\b(PRAWDA|FAŁSZ)\b/giu, (w) => (w.toUpperCase() === 'PRAWDA' ? 'TRUE' : 'FALSE'));
  }).join('');
}
