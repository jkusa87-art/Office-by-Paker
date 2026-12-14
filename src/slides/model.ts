// Model prezentacji. Współrzędne w punktach (1 pt = 12700 EMU); slajd 16:9 to 960 x 540.
export interface Run { t: string; b?: boolean; i?: boolean; u?: boolean; color?: string; size?: number; font?: string }
export interface Para { runs: Run[]; align?: 'left' | 'center' | 'right' | 'justify'; bullet?: boolean }
export type ElType = 'text' | 'rect' | 'ellipse' | 'roundRect' | 'image';
export interface El {
  id: string; type: ElType; x: number; y: number; w: number; h: number;
  paras?: Para[]; fill?: string; line?: string; lineW?: number; anchor?: 'top' | 'middle' | 'bottom';
  img?: string; alt?: string;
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
