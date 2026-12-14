// Model prezentacji. Współrzędne w punktach (1 pt = 12700 EMU); slajd 16:9 to 960 x 540.
export interface Run { t: string; b?: boolean; i?: boolean; u?: boolean; color?: string; size?: number; font?: string }
export interface Para { runs: Run[]; align?: 'left' | 'center' | 'right' | 'justify'; bullet?: boolean }
export type ElType = 'text' | 'rect' | 'ellipse' | 'roundRect' | 'image' | 'triangle' | 'diamond' | 'rightArrow' | 'line' | 'arrow';
export const isLine = (t: ElType) => t === 'line' || t === 'arrow';
export interface El {
  id: string; type: ElType; x: number; y: number; w: number; h: number;
  paras?: Para[]; fill?: string; line?: string; lineW?: number; anchor?: 'top' | 'middle' | 'bottom';
  img?: string; alt?: string; fh?: boolean; fv?: boolean;
}
export type Transition = 'fade' | 'push' | 'zoom';
export interface Slide { bg?: string; els: El[]; notes?: string; transition?: Transition }
export interface Deck { w: number; h: number; slides: Slide[]; media: Record<string, string> }

export const EMU = 12700;
export const DEF_SIZE = 18;
let counter = 0;
export const newId = () => `e${Date.now().toString(36)}${(counter++).toString(36)}`;

export const newDeck = (): Deck => ({ w: 960, h: 540, slides: [titleSlide()], media: {} });
export const text = (t: string, o: Partial<Run> = {}): Para => ({ runs: [{ t, ...o }] });

export function titleSlide(): Slide {
  return {
    els: [
      { id: newId(), type: 'text', x: 80, y: 170, w: 800, h: 110, anchor: 'middle', paras: [{ ...text('Tytuł prezentacji', { size: 54, b: true }), align: 'center' }] },
      { id: newId(), type: 'text', x: 160, y: 300, w: 640, h: 60, anchor: 'top', paras: [{ ...text('Podtytuł', { size: 28, color: '#666666' }), align: 'center' }] },
    ],
  };
}
export function contentSlide(): Slide {
  return {
    els: [
      { id: newId(), type: 'text', x: 60, y: 30, w: 840, h: 80, anchor: 'middle', paras: [text('Tytuł slajdu', { size: 40, b: true })] },
      { id: newId(), type: 'text', x: 60, y: 130, w: 840, h: 360, anchor: 'top', paras: [{ ...text('Pierwszy punkt', { size: 26 }), bullet: true }, { ...text('Drugi punkt', { size: 26 }), bullet: true }] },
    ],
  };
}
export const blankSlide = (): Slide => ({ els: [] });

export const plain = (el: El): string => (el.paras ?? []).map((p) => p.runs.map((r) => r.t).join('')).join('\n');

export function sectionSlide(): Slide {
  return { els: [
    { id: newId(), type: 'text', x: 80, y: 190, w: 800, h: 100, anchor: 'middle', paras: [{ ...text('Nowa sekcja', { size: 60, b: true }), align: 'left' }] },
    { id: newId(), type: 'rect', x: 80, y: 300, w: 160, h: 6, fill: '#2b6cb0', paras: [{ runs: [{ t: '', size: 12 }] }] },
  ] };
}
export function twoColSlide(): Slide {
  const col = (x: number, h: string) => ({ id: newId(), type: 'text' as const, x, y: 130, w: 400, h: 360, anchor: 'top' as const, paras: [{ ...text(h, { size: 26 }), bullet: true }, { ...text('Kolejny punkt', { size: 26 }), bullet: true }] });
  return { els: [
    { id: newId(), type: 'text', x: 60, y: 30, w: 840, h: 80, anchor: 'middle', paras: [text('Tytuł slajdu', { size: 40, b: true })] },
    col(60, 'Lewa kolumna'), col(500, 'Prawa kolumna'),
  ] };
}
export function pictureSlide(): Slide {
  return { els: [
    { id: newId(), type: 'text', x: 60, y: 30, w: 840, h: 80, anchor: 'middle', paras: [text('Tytuł slajdu', { size: 40, b: true })] },
    { id: newId(), type: 'rect', x: 60, y: 130, w: 520, h: 360, fill: '#e2e8f0', anchor: 'middle', paras: [{ runs: [{ t: 'Tu wstaw obraz', size: 22, color: '#718096' }], align: 'center' }] },
    { id: newId(), type: 'text', x: 610, y: 130, w: 290, h: 360, anchor: 'top', paras: [{ ...text('Opis obrazu', { size: 24 }), bullet: true }] },
  ] };
}

export interface Theme { id: string; name: string; bg: string; title: string; text: string; accent: string }
export const THEMES: Theme[] = [
  { id: 'light', name: 'Jasny', bg: '#ffffff', title: '#1a202c', text: '#2d3748', accent: '#2b6cb0' },
  { id: 'dark', name: 'Ciemny', bg: '#1a202c', title: '#ffffff', text: '#e2e8f0', accent: '#63b3ed' },
  { id: 'navy', name: 'Granat', bg: '#0b2545', title: '#ffffff', text: '#dbe7f5', accent: '#f6ad55' },
  { id: 'forest', name: 'Zieleń', bg: '#f0f7f1', title: '#1b4332', text: '#2d3b33', accent: '#2f855a' },
  { id: 'warm', name: 'Ciepły', bg: '#fff8ee', title: '#7b341e', text: '#4a3728', accent: '#dd6b20' },
  { id: 'mono', name: 'Mono', bg: '#f5f5f5', title: '#111111', text: '#333333', accent: '#555555' },
];

/** Stosuje motyw do całej prezentacji: tło, kolory tytułów i tekstu, kolory wypełnień ozdobnych. */
export function applyTheme(deck: Deck, t: Theme) {
  for (const s of deck.slides) {
    s.bg = t.bg;
    s.els.forEach((e) => {
      if (e.type === 'image') return;
      const big = (e.paras ?? []).some((p) => p.runs.some((r) => (r.size ?? 18) >= 36));
      if (e.type === 'text') for (const p of e.paras ?? []) for (const r of p.runs) r.color = big ? t.title : t.text;
      else { if (e.fill && e.fill.toLowerCase() !== '#e2e8f0') e.fill = t.accent; }
    });
  }
}
