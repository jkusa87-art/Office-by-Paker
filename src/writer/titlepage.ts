// Gotowe strony tytułowe wstawiane na początku dokumentu (z podziałem strony).
import type { Editor } from '@tiptap/core';

export const TITLE_PAGES = [
  { id: 'center', name: 'Wyśrodkowana', desc: 'tytuł na środku strony, autor i data pod spodem' },
  { id: 'left', name: 'Do lewej', desc: 'tytuł przy lewym marginesie, nad nim nazwa firmy' },
  { id: 'thesis', name: 'Praca / raport', desc: 'uczelnia lub firma u góry, miejsce i rok na dole' },
];

export interface TitleData { title: string; subtitle: string; author: string; org: string; date: string }

type J = Record<string, unknown>;
const p = (text: string, attrs: J = {}): J => ({ type: 'paragraph', attrs, ...(text ? { content: [{ type: 'text', text }] } : {}) });

export function titleBlocks(id: string, d: TitleData): J[] {
  // Whitespace-only fields are omitted like empty fields; otherwise they
  // create a blank block with a large title-page spacing.
  const nonblank=(v:string)=>v.trim()?v:'';
  d = { title:nonblank(d.title), subtitle:nonblank(d.subtitle), author:nonblank(d.author), org:nonblank(d.org), date:nonblank(d.date) };
  if (![d.title,d.subtitle,d.author,d.org,d.date].some(Boolean)) return [];
  const align = id === 'left' ? 'left' : 'center';
  const a = (extra: J = {}) => ({ textAlign: align, ...extra });
  const out: J[] = [];
  if (id === 'thesis') {
    out.push(p(d.org, a()), p(d.author, a({ spaceBefore: 36 })), p(d.title, a({ pstyle: 'title', spaceBefore: 120 })), p(d.subtitle, a({ pstyle: 'subtitle' })), p(d.date, a({ spaceBefore: 260 })));
  } else {
    if (d.org) out.push(p(d.org, a()));
    out.push(p(d.title, a({ pstyle: 'title', spaceBefore: 180 })));
    if (d.subtitle) out.push(p(d.subtitle, a({ pstyle: 'subtitle' })));
    if (d.author) out.push(p(d.author, a({ spaceBefore: 220 })));
    if (d.date) out.push(p(d.date, a()));
  }
  return [...out.filter((b) => b.content), { type: 'pageBreak', attrs: { title: true } }];
}

export function insertTitlePage(editor: Editor, id: string, d: TitleData) {
  if (!editor.isEditable || editor.isDestroyed) return false;
  const blocks = titleBlocks(id, d);
  return blocks.length ? editor.chain().focus().insertContentAt(0, blocks).run() : false;
}
