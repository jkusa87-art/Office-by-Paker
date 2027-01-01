/** Pozycje tabulatorów, wygląd numeracji i układ nagłówka strony – wspólne dla edytora, DOCX i ODT. */
import { esc } from './util';

export type TabKind = 'left' | 'center' | 'right' | 'decimal';
export type TabLeader = 'dot' | 'hyphen' | 'underscore';
export interface TabStop { pos: number; kind: TabKind; leader?: TabLeader } // pos w cm od lewego marginesu
const KINDS: Record<string, TabKind> = { l: 'left', c: 'center', r: 'right', d: 'decimal' };
const LEADERS: TabLeader[] = ['dot', 'hyphen', 'underscore'];
const round = (v: number) => Math.round(v * 100) / 100;

export function tabsData(tabs: TabStop[]): string {
  return [...tabs].sort((a, b) => a.pos - b.pos).slice(0, 64).map((t) => `${round(t.pos)}:${t.kind[0]}${t.leader ? ':' + t.leader : ''}`).join(';');
}
/** Zapis „12:c;16:r:dot”. Uszkodzony zapis daje pustą listę. */
export function parseTabs(v: unknown): TabStop[] {
  if (typeof v !== 'string' || !v || v.length > 4000) return [];
  const out: TabStop[] = [];
  for (const part of v.split(';')) {
    const m = /^(-?\d+(?:\.\d+)?):([lcrd])(?::(dot|hyphen|underscore))?$/.exec(part);
    if (!m || Math.abs(Number(m[1])) > 200) return [];
    out.push({ pos: Number(m[1]), kind: KINDS[m[2]]!, ...(m[3] ? { leader: m[3] as TabLeader } : {}) });
  }
  return out.slice(0, 64);
}
export const safeLeader = (v: unknown): TabLeader | undefined => (LEADERS.includes(v as TabLeader) ? v as TabLeader : undefined);

/** Wygląd jednego poziomu listy: `text` to wzór Worda („§ %1.”, „%1.%2.”, „a)”) albo znak punktora; wymiary w cm od marginesu. */
export interface ListLook { text: string; left: number; hang: number; bold?: boolean }
export function lookData(l: ListLook): string { return JSON.stringify([l.text, round(l.left), round(l.hang), ...(l.bold ? [1] : [])]); }
export function parseLook(v: unknown, ordered: boolean): ListLook | null {
  if (typeof v !== 'string' || v.length > 300) return null;
  let a: unknown; try { a = JSON.parse(v); } catch { return null; }
  if (!Array.isArray(a) || a.length < 3 || typeof a[0] !== 'string' || a[0].length > 60 || /[\u0000-\u001f]/.test(a[0])) return null;
  const [text, left, hang] = a as [string, number, number];
  if (![left, hang].every((n) => typeof n === 'number' && Number.isFinite(n) && Math.abs(n) <= 50)) return null;
  if (ordered !== /%[1-9]/.test(text)) return null;
  return { text, left, hang, ...(a[3] ? { bold: true } : {}) };
}
export const lookAttr = (l: ListLook | null | undefined): string => (l ? ` data-lf="${esc(lookData(l))}"` : '');

/** Domyślny wygląd poziomu w naszym zapisie; takiej listy nie trzeba opisywać osobno. */
export const defaultLeft = (level: number) => 1.27 * (level + 1);
export function isDefaultLook(l: ListLook, level: number, ordered: boolean, ls: string | null): boolean {
  if (l.bold || Math.abs(l.left - defaultLeft(level)) > 0.02 || Math.abs(l.hang - 0.635) > 0.02) return false;
  if (!ordered) return l.text === ['•', '◦', '▪'][level % 3];
  const legal = Array.from({ length: level + 1 }, (_, k) => `%${k + 1}`).join('.') + '.';
  return l.text === (ls === 'legal' ? legal : `%${level + 1}.`);
}

/** Znaki z czcionek symbolowych Worda → zwykły Unicode. */
export function bulletText(raw: string, font: string | null): string {
  const c = raw.codePointAt(0); if (c === undefined) return '•';
  const code = c >= 0xf000 && c <= 0xf0ff ? c - 0xf000 : c;
  if (/wingdings/i.test(font ?? '')) return ({ 0xa7: '▪', 0xd8: '➢', 0xfc: '✓', 0x76: '❖', 0xa8: '◻', 0x6c: '●', 0x6e: '■', 0x71: '❑', 0xe0: '→', 0xfe: '☑' } as Record<number, string>)[code] ?? '▪';
  if (/symbol/i.test(font ?? '') || c !== code) return ({ 0xb7: '•', 0x2d: '−', 0xa8: '♦', 0xde: '⇒', 0xae: '→', 0x2a: '∗' } as Record<number, string>)[code] ?? '•';
  if (/courier/i.test(font ?? '') && raw === 'o') return '◦';
  if (c >= 0xe000 && c <= 0xf8ff) return '•';
  return raw.slice(0, 8);
}

const ROMAN: [number, string][] = [[1000, 'M'], [900, 'CM'], [500, 'D'], [400, 'CD'], [100, 'C'], [90, 'XC'], [50, 'L'], [40, 'XL'], [10, 'X'], [9, 'IX'], [5, 'V'], [4, 'IV'], [1, 'I']];
export function numberText(n: number, fmt: string): string {
  if (fmt === 'upperRoman' || fmt === 'lowerRoman') { let v = n, s = ''; if (n < 1 || n > 3999) return String(n); for (const [a, r] of ROMAN) while (v >= a) { s += r; v -= a; } return fmt === 'lowerRoman' ? s.toLowerCase() : s; }
  if (fmt === 'upperLetter' || fmt === 'lowerLetter') { if (n < 1) return String(n); const s = String.fromCharCode(65 + (n - 1) % 26).repeat(Math.min(20, Math.floor((n - 1) / 26) + 1)); return fmt === 'lowerLetter' ? s.toLowerCase() : s; }
  return fmt === 'decimalZero' && n < 10 ? '0' + n : String(n);
}

/** CSS znacznika listy. Wzory łączące kilka poziomów pokazujemy jako „1.2.3”. */
export function lookCss(l: ListLook, ordered: boolean): string {
  const q = (s: string) => '"' + s.replace(/["\\]/g, '\\$&').replace(/[<>\n]/g, ' ') + '"';
  const css = [`--ll:${round(l.left)}cm`, `--lh:${Math.max(0, round(l.hang))}cm`];
  if (ordered) {
    const first = l.text.search(/%[1-9]/), last = l.text.search(/%[1-9](?![\s\S]*%[1-9])/);
    css.push(`--lb:${q(l.text.slice(0, first))}`, `--la:${q(l.text.slice(last + 2))}`);
  } else css.push(`--lb:${q(l.text)}`, '--la:""');
  css.push('--lw:' + (l.bold ? 700 : 400)); // zawsze jawnie, żeby grubość nie przechodziła na listę zagnieżdżoną
  return css.join(';');
}
export const lookMulti = (l: ListLook) => (l.text.match(/%[1-9]/g)?.length ?? 0) > 1;

/** Nagłówek i stopka strony: tabulator dzieli wiersz na lewą, środkową i prawą część, a {#} i {##} to numer i liczba stron. */
export const PAGE_TOKEN = '{#}', TOTAL_TOKEN = '{##}';
export const hfRich = (text: string) => /\t|\{##?\}/.test(text);
export const hfParts = (text: string): { text?: string; field?: 'page' | 'total' }[] =>
  text.split(/(\{##?\})/).filter(Boolean).map((p) => (p === PAGE_TOKEN ? { field: 'page' as const } : p === TOTAL_TOKEN ? { field: 'total' as const } : { text: p }));
export const trimHf = (text: string) => text.replace(/^[ \n\r]+|[ \n\r]+$/g, '');

export interface PageBorder { style: 'single' | 'double' | 'dashed' | 'dotted'; size: number; color: string; space: number } // size: 1/8 pt, space: pt od krawędzi kartki
export function safePageBorder(v: unknown): PageBorder | undefined {
  if (!v || typeof v !== 'object') return undefined;
  const b = v as PageBorder;
  if (!['single', 'double', 'dashed', 'dotted'].includes(b.style) || !/^[0-9a-f]{6}$/i.test(String(b.color))) return undefined;
  if (![b.size, b.space].every((n) => typeof n === 'number' && Number.isFinite(n))) return undefined;
  return { style: b.style, size: Math.max(2, Math.min(96, Math.round(b.size))), color: b.color.toUpperCase(), space: Math.max(0, Math.min(90, b.space)) };
}
