import { showCtxMenu, closeCtxMenu as close } from '../ctxpopup';
import { isPhone } from '../mobile';
// Menu kontekstowe (prawy przycisk myszy) w Dokumentach: tekst, łącza, tabele i obrazy.
import type { Editor } from '@tiptap/core';
import { NodeSelection, TextSelection } from '@tiptap/pm/state';
import { Fragment, type Node as PMNode } from '@tiptap/pm/model';
import { dataUriToBytes } from '../io/util';
import { dialog, download, readAsDataUrl, toast } from '../ui';
import { currentShape, shapeMenu } from './objects';
import { editCellPadding, editCellBorders, editCellDirection, editTableRowHeight, editTableRowSplit } from './tableCommands';
import { editParagraphDirection, editParagraphBackground, editParagraphWidows, editParagraphContextSpacing } from './paragraphCommands';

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

type ImageTarget = { pos: number; attrs: Record<string, any>; node: PMNode; doc: PMNode };
export function captureImageTarget(editor: Editor): ImageTarget | null {
  if (editor.isDestroyed) return null;
  const s = editor.state.selection;
  return s instanceof NodeSelection && s.node.type.name === 'image' ? { pos: s.from, attrs: s.node.attrs, node: s.node, doc: editor.state.doc } : null;
}
const selectedImage = captureImageTarget;
function currentImage(editor: Editor, target: ImageTarget): boolean {
  if (editor.isDestroyed || !editor.isEditable || editor.state.doc !== target.doc) return false;
  const s = editor.state.selection;
  return s instanceof NodeSelection && s.from === target.pos && s.node === target.node;
}
/** Commit only to the same unmodified image for which the command was opened. */
export function applyImageAttrs(editor: Editor, target: ImageTarget, attrs: Record<string, any>): boolean {
  if (!currentImage(editor, target)) return false;
  const tr = editor.state.tr.setNodeMarkup(target.pos, undefined, { ...target.attrs, ...attrs });
  tr.setSelection(NodeSelection.create(tr.doc, target.pos));
  editor.view.dispatch(tr);
  return true;
}

/** Przekształca bitmapę obrazu (obrót, odbicie, kadrowanie, skala szarości). `fn` rysuje na nowym płótnie. */
async function transformImage(editor: Editor, root: HTMLElement, cur: ImageTarget, fn: (img: HTMLImageElement) => { canvas: HTMLCanvasElement; wFrac: number }) {
  if (!currentImage(editor, cur)) return;
  const src = String(cur.attrs.src ?? '');
  if (!src.startsWith('data:')) { toast(root, 'Tego obrazu nie da się przekształcić (brak danych w dokumencie).'); return; }
  try {
    const img = await loadImg(src);
    if (!currentImage(editor, cur)) return;
    const { canvas, wFrac } = fn(img);
    const w = Number(cur.attrs.width) || 0;
    applyImageAttrs(editor, cur, { src: toUri(canvas, src), width: w ? Math.max(20, Math.round(w * wFrac)) : null, height: null });
  } catch { if (currentImage(editor, cur)) toast(root, 'Nie udało się przekształcić obrazu.'); }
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
  if (editor.isDestroyed || !editor.isEditable) return false;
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
  const block = $p.parent, bStart = offs[idx];
  const nb = container.child(nIdx), nStart = offs[nIdx];
  const tr = editor.state.tr;
  const alone = block.childCount === 1;
  let target: number;
  if (alone) {
    // obraz sam w akapicie: przenosimy cały akapit przed/za sąsiada
    const first = Math.min(idx, nIdx);
    const replacement = Fragment.fromArray(dir < 0 ? [block, nb] : [nb, block]);
    if (!container.canReplace(first, first + 2, replacement)) return false;
    const start = offs[first];
    tr.replaceWith(start, start + block.nodeSize + nb.nodeSize, replacement);
    target = dir < 0 ? start : start + nb.nodeSize;
    tr.setSelection(NodeSelection.create(tr.doc, target + 1));
  } else {
    const insertIndex = dir < 0 ? nb.childCount : 0;
    if (!nb.isTextblock || !nb.canReplaceWith(insertIndex, insertIndex, s.node.type, s.node.marks)) return false;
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
  const ed = () => editor.chain().focus();
  const imageEntries = (): Entry[] => {
    const cur = selectedImage(editor)!; const a = cur.attrs;
    const imgAttr = (attrs: Record<string, any>) => () => applyImageAttrs(editor, cur, attrs);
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
      ['Obróć w prawo o 90°', () => transformImage(editor, h.root, cur, rotate(true))], ['Obróć w lewo o 90°', () => transformImage(editor, h.root, cur, rotate(false))],
      ['Odbij w poziomie', () => transformImage(editor, h.root, cur, flip(true))], ['Odbij w pionie', () => transformImage(editor, h.root, cur, flip(false))],
      ['Przytnij…', async () => {
        const r = await dialog(h.root, 'Przytnij obraz (wartości w % wymiaru)', [
          { label: 'Z góry', value: '0', type: 'number' }, { label: 'Z prawej', value: '0', type: 'number' }, { label: 'Z dołu', value: '0', type: 'number' }, { label: 'Z lewej', value: '0', type: 'number' }]);
        if (!r) return;
        const [t, rr, b, l] = r.map((x) => Math.max(0, Math.min(95, Number(x) || 0)));
        if (t + b >= 100 || l + rr >= 100 || t + rr + b + l === 0) return;
        void transformImage(editor, h.root, cur, crop(t, rr, b, l));
      }],
      ['Czarno-biały', () => transformImage(editor, h.root, cur, gray)],
      '-',
      ['Tekst alternatywny…', async () => {
        const r = await dialog(h.root, 'Opis obrazu', [{ label: 'Tekst alternatywny (dla czytników ekranu)', value: String(a.alt ?? '') }, { label: 'Podpowiedź po najechaniu', value: String(a.title ?? '') }]);
        if (r) imgAttr({ alt: r[0].trim() || null, title: r[1].trim() || null })();
      }],
      ['Dodaj podpis…', () => h.press('caption')],
      ['Zamień obraz…', () => {
        const inp = document.createElement('input'); inp.type = 'file'; inp.accept = 'image/*';
        inp.onchange = async () => {
          const f = inp.files?.[0]; if (!f || !currentImage(editor, cur)) return;
          try { imgAttr({ src: await readAsDataUrl(f) })(); }
          catch { if (currentImage(editor, cur)) toast(h.root, 'Nie udało się wczytać obrazu.'); }
        };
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
    '-',
    ['Marginesy komórek…', () => editCellPadding(editor,h.root)],
    ['Obramowanie krawędzi…', () => editCellBorders(editor,h.root)],
    ['Kierunek tekstu komórek…', () => editCellDirection(editor,h.root)],
    ['Wysokość wierszy…', () => editTableRowHeight(editor,h.root)],
    ['Podział wierszy między stronami…', () => editTableRowSplit(editor,h.root)],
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
    out.push('-', ['Akapit…', () => h.press('para')], ['Kierunek akapitu…', () => editParagraphDirection(editor,h.root)], ['Tło akapitu…', () => editParagraphBackground(editor,h.root)], ['Kontrola wdów i sierot…', () => editParagraphWidows(editor,h.root)], ['Odstępy akapitów tego samego stylu…', () => editParagraphContextSpacing(editor,h.root)], ['Wstaw obraz…', () => h.press('image')], ['Wstaw tabelę…', () => h.press('table')]);
    return out;
  };

  editor.view.dom.addEventListener('contextmenu', (e) => {
    if (isPhone()) return; // długie przytrzymanie ma zaznaczać tekst
    e.preventDefault(); close();
    const target = e.target as HTMLElement;
    const imgEl = target.closest('.dobj') ? null : target.closest('img');
    const view = editor.view, obj = target.closest<HTMLElement>('.dchart, .dobj');
    if (obj) {
      try { view.dispatch(view.state.tr.setSelection(NodeSelection.create(view.state.doc, view.posAtDOM(obj, 0)))); } catch { return; }
      showCtxMenu(e.clientX, e.clientY, [...(obj.classList.contains('dchart') ? [['Edytuj wykres…', () => view.dom.dispatchEvent(new CustomEvent('paker:chart'))] as Entry] : []), ['Usuń', () => editor.commands.deleteSelection()]]); return;
    }
    if (imgEl) {
      try { const pos = view.posAtDOM(imgEl, 0); view.dispatch(view.state.tr.setSelection(NodeSelection.create(view.state.doc, pos))); } catch { /* zostaw */ }
    } else {
      const at = view.posAtCoords({ left: e.clientX, top: e.clientY });
      const { from, to } = view.state.selection;
      if (at && (from === to || at.pos < from || at.pos > to)) { try { view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, at.pos))); } catch { /* zostaw */ } }
    }
    const items: Entry[] = selectedImage(editor)
      ? imageEntries()
      : [...textEntries(!editor.state.selection.empty), ...(editor.isActive('table') ? tableEntries() : []), ...(currentShape(editor) ? ['-' as const, ['Ustawienia kształtu…', () => shapeMenu(editor, e.clientX, e.clientY)] as Entry] : [])];
    showCtxMenu(e.clientX, e.clientY, items);
  });
  h.root.querySelector('#sheetwrap, .page-scroll, #scroller')?.addEventListener('scroll', close);
}
