import { isPhone } from '../mobile';
// Menu kontekstowe (prawy przycisk myszy) w Dokumentach: tekst, łącza, tabele i obrazy.
import type { Editor } from '@tiptap/core';
import { NodeSelection, TextSelection } from '@tiptap/pm/state';
import { esc, dataUriToBytes } from '../io/util';
import { dialog, download, readAsDataUrl, toast } from '../ui';

type Entry = [string, () => unknown] | '-';

export interface CtxHelpers {
  root: HTMLElement;
  pageW: number;                       // szerokość obszaru tekstu w px (do rozmiarów w %)
  paste: (plain: boolean) => unknown;
  press: (id: string) => void;         // klika przycisk paska narzędzi
  addComment: () => void;
}

// ---------- operacje na obrazach ----------
const loadImg = (src: string) => new Promise<HTMLImageElement>((res, rej) => { const i = new Image(); i.onload = () => res(i); i.onerror = () => rej(new Error('obraz')); i.src = src; });
const mimeOf = (src: string) => /^data:(image\/[a-z+.-]+)/i.exec(src)?.[1]?.toLowerCase() ?? 'image/png';
const toUri = (c: HTMLCanvasElement, src: string) => (mimeOf(src) === 'image/jpeg' ? c.toDataURL('image/jpeg', 0.92) : c.toDataURL('image/png'));

function selectedImage(editor: Editor): { pos: number; attrs: Record<string, any> } | null {
  const s = editor.state.selection;
  return s instanceof NodeSelection && s.node.type.name === 'image' ? { pos: s.from, attrs: s.node.attrs } : null;
}

/** Przekształca bitmapę obrazu (obrót, odbicie, kadrowanie, skala szarości). `fn` rysuje na nowym płótnie. */
async function transformImage(editor: Editor, root: HTMLElement, fn: (img: HTMLImageElement) => { canvas: HTMLCanvasElement; wFrac: number }) {
  const cur = selectedImage(editor); if (!cur) return;
  const src = String(cur.attrs.src ?? '');
  if (!src.startsWith('data:')) { toast(root, 'Tego obrazu nie da się przekształcić (brak danych w dokumencie).'); return; }
  try {
    const img = await loadImg(src);
    const { canvas, wFrac } = fn(img);
    const w = Number(cur.attrs.width) || 0;
    editor.chain().focus().command(({ tr }) => {
      tr.setNodeMarkup(cur.pos, undefined, { ...cur.attrs, src: toUri(canvas, src), width: w ? Math.max(20, Math.round(w * wFrac)) : null, height: null });
      return true;
    }).run();
    reselect(editor, cur.pos);
  } catch { toast(root, 'Nie udało się przekształcić obrazu.'); }
}
function reselect(editor: Editor, pos: number) {
  try { editor.view.dispatch(editor.state.tr.setSelection(NodeSelection.create(editor.state.doc, pos))); } catch { /* obraz zniknął */ }
}
const rotate = (right: boolean) => (img: HTMLImageElement) => {
  const c = document.createElement('canvas'); c.width = img.naturalHeight; c.height = img.naturalWidth;
  const x = c.getContext('2d')!; x.translate(c.width / 2, c.height / 2); x.rotate((right ? 1 : -1) * Math.PI / 2); x.drawImage(img, -img.naturalWidth / 2, -img.naturalHeight / 2);
  return { canvas: c, wFrac: img.naturalHeight / img.naturalWidth };
};
const flip = (horizontal: boolean) => (img: HTMLImageElement) => {
  const c = document.createElement('canvas'); c.width = img.naturalWidth; c.height = img.naturalHeight;
  const x = c.getContext('2d')!; if (horizontal) { x.translate(c.width, 0); x.scale(-1, 1); } else { x.translate(0, c.height); x.scale(1, -1); }
  x.drawImage(img, 0, 0); return { canvas: c, wFrac: 1 };
};
const gray = (img: HTMLImageElement) => {
  const c = document.createElement('canvas'); c.width = img.naturalWidth; c.height = img.naturalHeight;
  const x = c.getContext('2d')!; x.filter = 'grayscale(1)'; x.drawImage(img, 0, 0); return { canvas: c, wFrac: 1 };
};
const crop = (t: number, r: number, b: number, l: number) => (img: HTMLImageElement) => {
  const W = img.naturalWidth, H = img.naturalHeight;
  const sx = Math.round(W * l / 100), sy = Math.round(H * t / 100), sw = Math.max(1, Math.round(W * (1 - (l + r) / 100))), sh = Math.max(1, Math.round(H * (1 - (t + b) / 100)));
  const c = document.createElement('canvas'); c.width = sw; c.height = sh; c.getContext('2d')!.drawImage(img, sx, sy, sw, sh, 0, 0, sw, sh);
  return { canvas: c, wFrac: sw / W };
};

/** Przesuwa obraz o jeden akapit w górę lub w dół (obraz sam w akapicie zamienia się miejscami z sąsiednim blokiem). */
export function moveImage(editor: Editor, dir: -1 | 1): boolean {
  const s = editor.state.selection;
  if (!(s instanceof NodeSelection) || s.node.type.name !== 'image') return false;
  const { doc } = editor.state;
  const $p = doc.resolve(s.from);
  if (!$p.parent.isTextblock || $p.depth < 1) return false;
  const cd = $p.depth - 1, container = $p.node(cd), idx = $p.index(cd);
  const nIdx = idx + dir;
  if (nIdx < 0 || nIdx >= container.childCount) return false;
  const base = $p.start(cd);
  const offs: number[] = []; let o = base; container.forEach((ch) => { offs.push(o); o += ch.nodeSize; });
  const block = $p.parent, bStart = offs[idx], bEnd = bStart + block.nodeSize;
  const nb = container.child(nIdx), nStart = offs[nIdx];
  const tr = editor.state.tr;
  const alone = block.childCount === 1;
  let target: number;
  if (alone) {
    // obraz sam w akapicie: przenosimy cały akapit przed/za sąsiada
    tr.delete(bStart, bEnd);
    target = dir < 0 ? nStart : tr.mapping.map(nStart + nb.nodeSize);
    tr.insert(target, block);
    tr.setSelection(NodeSelection.create(tr.doc, target + 1));
  } else {
    if (!nb.isTextblock) return false;
    tr.delete(s.from, s.to);
    target = dir < 0 ? nStart + nb.nodeSize - 1 : tr.mapping.map(nStart + 1);
    tr.insert(target, s.node);
    tr.setSelection(NodeSelection.create(tr.doc, target));
  }
  editor.view.dispatch(tr.scrollIntoView());
  return true;
}

// ---------- menu ----------
export function mountContextMenu(editor: Editor, h: CtxHelpers) {
  let menu: HTMLElement | null = null;
  const close = () => { menu?.remove(); menu = null; };
  const ed = () => editor.chain().focus();
  const imgAttr = (a: Record<string, any>) => () => editor.chain().focus().updateAttributes('image', a).run();

  const imageEntries = (): Entry[] => {
    const cur = selectedImage(editor)!; const a = cur.attrs;
    const setW = (frac: number) => imgAttr({ width: Math.round(h.pageW * frac), height: null });
    return [
      ['Rozmiar: 25% szerokości strony', setW(0.25)], ['Rozmiar: 50% szerokości strony', setW(0.5)], ['Rozmiar: pełna szerokość', setW(1)],
      ['Rozmiar własny…', async () => {
        const pct = Math.round(((Number(a.width) || h.pageW / 2) / h.pageW) * 100);
        const r = await dialog(h.root, 'Rozmiar obrazu', [{ label: 'Szerokość (% szerokości strony; proporcje zostają)', value: String(pct), type: 'number' }]);
        const v = Number(r?.[0]); if (!r || !Number.isFinite(v) || v < 1) return;
        setW(Math.min(v, 200) / 100)();
      }],
      ['Przywróć oryginalny rozmiar', imgAttr({ width: null, height: null })],
      '-',
      ['Układ: w linii tekstu', imgAttr({ wrap: null })], ['Układ: po lewej, tekst opływa', imgAttr({ wrap: 'left' })], ['Układ: po prawej, tekst opływa', imgAttr({ wrap: 'right' })],
      ['Wyrównaj do lewej', () => ed().setTextAlign('left').run()], ['Wyśrodkuj', () => ed().setTextAlign('center').run()], ['Wyrównaj do prawej', () => ed().setTextAlign('right').run()],
      '-',
      ['Przesuń wyżej (przed poprzedni akapit)', () => { if (!moveImage(editor, -1)) toast(h.root, 'Nie można przesunąć wyżej.'); }],
      ['Przesuń niżej (za następny akapit)', () => { if (!moveImage(editor, 1)) toast(h.root, 'Nie można przesunąć niżej.'); }],
      '-',
      ['Obróć w prawo o 90°', () => transformImage(editor, h.root, rotate(true))], ['Obróć w lewo o 90°', () => transformImage(editor, h.root, rotate(false))],
      ['Odbij w poziomie', () => transformImage(editor, h.root, flip(true))], ['Odbij w pionie', () => transformImage(editor, h.root, flip(false))],
      ['Przytnij…', async () => {
        const r = await dialog(h.root, 'Przytnij obraz (wartości w % wymiaru)', [
          { label: 'Z góry', value: '0', type: 'number' }, { label: 'Z prawej', value: '0', type: 'number' }, { label: 'Z dołu', value: '0', type: 'number' }, { label: 'Z lewej', value: '0', type: 'number' }]);
        if (!r) return;
        const [t, rr, b, l] = r.map((x) => Math.max(0, Math.min(95, Number(x) || 0)));
        if (t + b >= 100 || l + rr >= 100 || t + rr + b + l === 0) return;
        void transformImage(editor, h.root, crop(t, rr, b, l));
      }],
      ['Czarno-biały', () => transformImage(editor, h.root, gray)],
      '-',
      ['Tekst alternatywny…', async () => {
        const r = await dialog(h.root, 'Opis obrazu', [{ label: 'Tekst alternatywny (dla czytników ekranu)', value: String(a.alt ?? '') }, { label: 'Podpowiedź po najechaniu', value: String(a.title ?? '') }]);
        if (r) imgAttr({ alt: r[0].trim() || null, title: r[1].trim() || null })();
      }],
      ['Dodaj podpis…', () => h.press('caption')],
      ['Zamień obraz…', () => {
        const inp = document.createElement('input'); inp.type = 'file'; inp.accept = 'image/*';
        inp.onchange = async () => { const f = inp.files?.[0]; if (f) imgAttr({ src: await readAsDataUrl(f) })(); };
        inp.click();
      }],
      ['Kopiuj obraz', async () => {
        try {
          const img = await loadImg(String(a.src)); const c = document.createElement('canvas'); c.width = img.naturalWidth; c.height = img.naturalHeight; c.getContext('2d')!.drawImage(img, 0, 0);
          const blob = await new Promise<Blob>((res, rej) => c.toBlob((b) => (b ? res(b) : rej(new Error('blob'))), 'image/png'));
          await navigator.clipboard.write([new ClipboardItem({ 'image/png': blob })]);
          toast(h.root, 'Obraz skopiowany do schowka.');
        } catch { toast(h.root, 'Przeglądarka zablokowała kopiowanie obrazu.'); }
      }],
      ['Zapisz obraz jako…', () => {
        const d = dataUriToBytes(String(a.src)); if (!d) { toast(h.root, 'Ten obraz nie jest zapisany w dokumencie.'); return; }
        download('obraz.' + (d.mime.split('/')[1] === 'jpeg' ? 'jpg' : d.mime.split('/')[1].replace('+xml', '')), d.bytes as BlobPart, d.mime);
      }],
      '-',
      ['Wytnij', () => { editor.commands.focus(); document.execCommand('cut'); }],
      ['Kopiuj', () => { editor.commands.focus(); document.execCommand('copy'); }],
      ['Usuń obraz', () => ed().deleteSelection().run()],
    ];
  };

  const tableEntries = (): Entry[] => [
    '-',
    ['Wstaw wiersz powyżej', () => ed().addRowBefore().run()], ['Wstaw wiersz poniżej', () => ed().addRowAfter().run()],
    ['Wstaw kolumnę z lewej', () => ed().addColumnBefore().run()], ['Wstaw kolumnę z prawej', () => ed().addColumnAfter().run()],
    ['Usuń wiersz', () => ed().deleteRow().run()], ['Usuń kolumnę', () => ed().deleteColumn().run()],
    ['Scal komórki', () => ed().mergeCells().run()], ['Podziel komórkę', () => ed().splitCell().run()],
    ['Wiersz nagłówkowy wł./wył.', () => ed().toggleHeaderRow().run()], ['Usuń tabelę', () => ed().deleteTable().run()],
  ];

  const textEntries = (hasSel: boolean): Entry[] => {
    const out: Entry[] = [
      ['Wytnij', () => { editor.commands.focus(); document.execCommand('cut'); }],
      ['Kopiuj', () => { editor.commands.focus(); document.execCommand('copy'); }],
      ['Wklej', () => h.paste(false)], ['Wklej bez formatowania', () => h.paste(true)],
      ['Zaznacz wszystko', () => ed().selectAll().run()],
      '-',
    ];
    if (hasSel) out.push(
      ['Pogrubienie', () => ed().toggleBold().run()], ['Kursywa', () => ed().toggleItalic().run()], ['Podkreślenie', () => ed().toggleUnderline().run()],
      ['Wyczyść formatowanie', () => editor.chain().focus().unsetAllMarks().run()],
      '-',
      ['Dodaj komentarz…', () => h.addComment()],
    );
    out.push(['Łącze…', () => h.press('link')]);
    if (editor.isActive('link')) {
      const href = String(editor.getAttributes('link').href ?? '');
      out.push(['Otwórz łącze', () => window.open(href, '_blank', 'noopener')], ['Usuń łącze', () => editor.chain().focus().extendMarkRange('link').unsetLink().run()]);
    }
    out.push('-', ['Akapit…', () => h.press('para')], ['Wstaw obraz…', () => h.press('image')], ['Wstaw tabelę…', () => h.press('table')]);
    return out;
  };

  editor.view.dom.addEventListener('contextmenu', (e) => {
    if (isPhone()) return; // długie przytrzymanie ma zaznaczać tekst
    e.preventDefault(); close();
    const target = e.target as HTMLElement;
    const imgEl = target.closest('img');
    const view = editor.view;
    if (imgEl) {
      try { const pos = view.posAtDOM(imgEl, 0); view.dispatch(view.state.tr.setSelection(NodeSelection.create(view.state.doc, pos))); } catch { /* zostaw */ }
    } else {
      const at = view.posAtCoords({ left: e.clientX, top: e.clientY });
      const { from, to } = view.state.selection;
      if (at && (from === to || at.pos < from || at.pos > to)) { try { view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, at.pos))); } catch { /* zostaw */ } }
    }
    const items: Entry[] = selectedImage(editor)
      ? imageEntries()
      : [...textEntries(!editor.state.selection.empty), ...(editor.isActive('table') ? tableEntries() : [])];
    menu = document.createElement('div'); menu.className = 'ctxmenu';
    menu.innerHTML = items.map((it, i) => (it === '-' ? '<hr>' : `<button data-i="${i}" type="button">${esc(it[0])}</button>`)).join('');
    document.body.appendChild(menu);
    const mw = menu.offsetWidth, mh = menu.offsetHeight;
    menu.style.left = Math.max(4, Math.min(e.clientX, innerWidth - mw - 6)) + 'px';
    menu.style.top = Math.max(4, Math.min(e.clientY, innerHeight - mh - 6)) + 'px';
    menu.addEventListener('click', (ev) => {
      const b = (ev.target as HTMLElement).closest<HTMLElement>('button'); if (!b) return;
      const it = items[+b.dataset.i!]; close(); if (it !== '-') void it[1]();
    });
    const away = (ev: Event) => { if (menu && !menu.contains(ev.target as Node)) { close(); document.removeEventListener('mousedown', away, true); } };
    document.addEventListener('mousedown', away, true);
    window.addEventListener('keydown', (ev) => { if (ev.key === 'Escape') close(); }, { once: true });
  });
  h.root.querySelector('#sheetwrap, .page-scroll, #scroller')?.addEventListener('scroll', close);
}
