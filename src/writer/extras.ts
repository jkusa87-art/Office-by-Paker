// Wzory użytkownika, dyktowanie z komendami głosowymi i podpis odręczny.
import type { Editor } from '@tiptap/core';
import { dialog, toast } from '../ui';
import { esc } from '../io/util';
import { createVoice, toNum } from '../voicecmd';
import { appendTemplate, fillFieldsDialog, nextField } from './formfields';

import { insertPageBreak } from './nodes';
import { changeIndent, setPara } from './paragraph';

const TKEY = 'obp.tpls.v1';
interface Tpl { name: string; html: string; at: number }
const loadT = (): Tpl[] => {
  try {
    const data: unknown = JSON.parse(localStorage.getItem(TKEY) ?? '[]');
    return Array.isArray(data) ? data.filter((x): x is Tpl =>
      !!x && typeof x.name === 'string' && typeof x.html === 'string' &&
      typeof x.at === 'number' && Number.isFinite(x.at)) : [];
  } catch { return []; }
};
const sameTemplate = (a: Tpl, b: Tpl) => a.name === b.name && a.html === b.html && a.at === b.at;
const saveT = (l: Tpl[]) => { try { localStorage.setItem(TKEY, JSON.stringify(l)); return true; } catch { return false; } };

export async function saveAsTemplate(root: HTMLElement, editor: Editor, suggested = '') {
  if (editor.isDestroyed) return;
  if (editor.isEmpty) { toast(root, 'Dokument jest pusty.'); return; }
  const source = editor.state.doc;
  const r = await dialog(root, 'Zapisz jako wzór', [{ label: 'Nazwa wzoru (np. Karta gwarancyjna). Miejsca do uzupełnienia zapisz jako [wpisz: …]', value: suggested }]);
  const name = r?.[0]?.trim(); if (!name || editor.isDestroyed) return;
  if (!editor.state.doc.eq(source)) { toast(root, 'Dokument się zmienił. Ponownie wybierz Zapisz jako wzór.'); return; }
  const l = loadT().filter((x) => x.name !== name); l.unshift({ name, html: editor.getHTML(), at: Date.now() });
  if (!saveT(l)) { toast(root, 'Nie zapisano wzoru. Sprawdź dostępne miejsce i uprawnienia do zapisu.'); return; }
  toast(root, `Zapisano wzór „${name}”.`);
}

export function openTemplates(root: HTMLElement, editor: Editor) {
  if (editor.isDestroyed) return;
  const source = editor.state.doc;
  const bg = document.createElement('div'); bg.className = 'modal-bg';
  const draw = () => {
    const l = loadT();
    bg.innerHTML = `<form class="modal wide"><h3>Moje wzory</h3>${l.length ? `<div class="tpl-list">${l.map((t, i) => `<div class="tpl-row"><span>${esc(t.name)}<small>${new Date(t.at).toLocaleDateString('pl-PL')}</small></span><button type="button" class="btn primary" data-use="${i}">Użyj</button><button type="button" class="btn" data-del="${i}" title="Usuń wzór">🗑</button></div>`).join('')}</div>` : '<p>Nie masz jeszcze wzorów. Napisz dokument z polami [wpisz: …] i wybierz Plik → Zapisz jako wzór.</p>'}<div class="row"><span class="spacer"></span><button type="button" class="btn" data-x="close">Zamknij</button></div></form>`;
    bg.querySelector('[data-x=close]')!.addEventListener('click', () => { bg.remove(); if (!editor.isDestroyed) editor.commands.focus(); });
    bg.querySelectorAll<HTMLElement>('[data-del]').forEach((b) => b.addEventListener('click', () => { const shown = l[Number(b.dataset.del)], x = loadT();
      const idx = shown ? x.findIndex(t => sameTemplate(t, shown)) : -1;
      if (idx < 0) { draw(); toast(root, 'Lista wzorów się zmieniła. Wybierz ponownie.'); return; }
      x.splice(idx, 1); if (saveT(x)) draw(); else toast(root, 'Nie udało się usunąć wzoru.'); }));
    bg.querySelectorAll<HTMLElement>('[data-use]').forEach((b) => b.addEventListener('click', () => {
      if (editor.isDestroyed) { bg.remove(); return; }
      if (!editor.state.doc.eq(source)) { bg.remove(); toast(root, 'Dokument się zmienił. Otwórz ponownie okno wzorów.'); return; }
      const shown = l[Number(b.dataset.use)];
      const t = shown && loadT().find(x => sameTemplate(x, shown));
      if (!t) { draw(); toast(root, 'Lista wzorów się zmieniła. Wybierz ponownie.'); return; }
      const hits = appendTemplate(editor, t.html);
      if (!hits) { toast(root, 'Nie udało się wstawić wzoru.'); return; }
      bg.remove();
      if (hits.length) fillFieldsDialog(root, editor, toast, false, hits);
      else editor.commands.focus('end');
    }));
  };
  bg.addEventListener('submit', (e) => e.preventDefault());
  root.appendChild(bg); draw();
}

// ---------- dyktowanie i polecenia głosowe
export interface WriterHooks { save(): void; print(): void; wizard(): void; find(): void; signature(): void }
const COLORS: Record<string, string> = { czerwony: '#c53030', zielony: '#2f855a', niebieski: '#2b6cb0', czarny: '#000000', szary: '#718096', pomaranczowy: '#c05621', fioletowy: '#6b46c1' };
function writerCommand(editor: Editor, n: string, h: WriterHooks): boolean {
  const c = editor.chain().focus(); let m: RegExpExecArray | null;
  if (n === 'poprzednie pole') { nextField(editor,true); return true; }
  if (n === 'zaznacz akapit' || n === 'poczatek akapitu' || n === 'koniec akapitu') {
    const { $from }=editor.state.selection;
    if ($from.parent.isTextblock) {
      const from=$from.start(), to=$from.end();
      c.setTextSelection(n==='zaznacz akapit' ? {from,to} : n==='poczatek akapitu' ? from : to).run();
    }
    return true;
  }
  if (n === 'zwieksz wciecie' || n === 'zmniejsz wciecie') {
    changeIndent(editor,n==='zwieksz wciecie' ? 1 : -1); return true;
  }
  if ((m=/^interlinia (pojedyncza|podwojna|poltora|jeden i pol|1 5|1|2)$/.exec(n))) {
    const lineHeight = ['1','pojedyncza'].includes(m[1]) ? '1' : ['2','podwojna'].includes(m[1]) ? '2' : '1.5';
    setPara(editor,()=>({lineHeight})); return true;
  }
  if ((m=/^odstep (przed akapitem|po akapicie) (\w+)(?: punktow| punkty)?$/.exec(n))) {
    const size = toNum(m[2]);
    if (size === null || size>120) throw new Error('Podaj odstęp od 0 do 120 punktów.');
    const before = m[1]==='przed akapitem';
    setPara(editor,()=>before ? {spaceBefore:size} : {spaceAfter:size}); return true;
  }
  if ((m=/^rozmiar czcionki (\w+)(?: punktow| punkty)?$/.exec(n))) {
    const size=toNum(m[1]);
    if (size===null || size<6 || size>144) throw new Error('Podaj rozmiar od 6 do 144 punktów.');
    c.setFontSize(size+'pt').run(); return true;
  }
  if ((m=/^czcionka (arial|calibri|times new roman|verdana|courier new|georgia)$/.exec(n))) {
    c.setFontFamily(m[1].replace(/\b[a-z]/g,s=>s.toUpperCase())).run(); return true;
  }
  if (n==='domyslny kolor tekstu') { c.unsetColor().run(); return true; }
  if (n==='usun zakreslenie') { c.unsetHighlight().run(); return true; }
  if (n==='usun lacze') { c.extendMarkRange('link').unsetLink().run(); return true; }
  if (n==='cytat blokowy') { c.toggleBlockquote().run(); return true; }
  if (n==='wstaw godzine') { c.insertContent(new Date().toLocaleTimeString('pl-PL',{hour:'2-digit',minute:'2-digit'})).run(); return true; }
  if (n==='wstaw twarda spacje') { c.insertContent({type:'text',text:'\u00a0'}).run(); return true; }
  if (n==='wstaw tabulator') { c.insertContent({type:'text',text:'\t'}).run(); return true; }
  if (/^(wstaw wiersz powyzej|wstaw kolumne po lewej|przelacz naglowek tabeli|podziel komorke|scal zaznaczone komorki)$/.test(n)) {
    if (!editor.isActive('table')) throw new Error('Najpierw ustaw kursor w tabeli.');
    if (n==='wstaw wiersz powyzej') c.addRowBefore().run();
    if (n==='wstaw kolumne po lewej') c.addColumnBefore().run();
    if (n==='przelacz naglowek tabeli') c.toggleHeaderRow().run();
    if (n==='podziel komorke') c.splitCell().run();
    if (n==='scal zaznaczone komorki') c.mergeCells().run();
    return true;
  }
  if (/^(nowa linia|nastepna linia|podzial wiersza)$/.test(n)) { c.setHardBreak().run(); return true; }
  if (/^(poczatek dokumentu|idz na poczatek dokumentu)$/.test(n)) { editor.commands.focus('start'); return true; }
  if (/^(koniec dokumentu|idz na koniec dokumentu)$/.test(n)) { editor.commands.focus('end'); return true; }
  if (/^(wyczysc formatowanie|usun formatowanie)$/.test(n)) { c.unsetAllMarks().clearNodes().run(); return true; }
  if (/^(lista zadan|lista kontrolna)$/.test(n)) { c.toggleTaskList().run(); return true; }
  if (n === 'indeks gorny') { c.unsetSubscript().toggleSuperscript().run(); return true; }
  if (n === 'indeks dolny') { c.unsetSuperscript().toggleSubscript().run(); return true; }
  if (/^(zakresl|wyroznij tekst)$/.test(n)) { c.toggleHighlight().run(); return true; }
  if (/^(wstaw linie pozioma|linia pozioma)$/.test(n)) { c.setHorizontalRule().run(); return true; }
  if (editor.isActive('table')) {
    if (/^(dodaj|wstaw) wiersz$/.test(n)) { c.addRowAfter().run(); return true; }
    if (/^(dodaj|wstaw) kolumne$/.test(n)) { c.addColumnAfter().run(); return true; }
    if (n === 'nastepna komorka') { c.goToNextCell().run(); return true; }
    if (n === 'poprzednia komorka') { c.goToPreviousCell().run(); return true; }
  }
  if (/^(nowy akapit|enter)$/.test(n)) { c.enter().run(); return true; }
  if (/^(cofnij|anuluj)$/.test(n)) { editor.commands.undo(); return true; }
  if (/^(ponow|przywroc)$/.test(n)) { editor.commands.redo(); return true; }
  if (/^(pogrub|pogrubienie|pogrubiony)$/.test(n)) { c.toggleBold().run(); return true; }
  if (/^(pochyl|pochylenie|kursywa|pochylony)$/.test(n)) { c.toggleItalic().run(); return true; }
  if (/^(podkresl|podkreslenie)$/.test(n)) { c.toggleUnderline().run(); return true; }
  if (/^(przekresl|przekreslenie)$/.test(n)) { c.toggleStrike().run(); return true; }
  if ((m = /^(?:naglowek|tytul) ?(1|2|3|4|5|6|jeden|dwa|trzy|cztery|piec|szesc)?$/.exec(n))) { const lv = toNum(m[1] ?? '1') ?? 1; c.toggleHeading({ level: Math.min(6, Math.max(1, lv)) as 1 | 2 | 3 | 4 | 5 | 6 }).run(); return true; }
  if (/^(zwykly tekst|akapit|normalny tekst)$/.test(n)) { c.setParagraph().run(); return true; }
  if (/^(wysrodkuj|do srodka|srodek)$/.test(n)) { c.setTextAlign('center').run(); return true; }
  if (/^(do lewej|wyrownaj do lewej)$/.test(n)) { c.setTextAlign('left').run(); return true; }
  if (/^(do prawej|wyrownaj do prawej)$/.test(n)) { c.setTextAlign('right').run(); return true; }
  if (/^(wyjustuj|justuj|do obu stron)$/.test(n)) { c.setTextAlign('justify').run(); return true; }
  if (/^(lista punktowana|wypunktowanie|punkty|lista z punktami)$/.test(n)) { c.toggleBulletList().run(); return true; }
  if (/^(lista numerowana|numeracja|lista z numerami)$/.test(n)) { c.toggleOrderedList().run(); return true; }
  if (/^(nowa strona|podzial strony)$/.test(n)) { insertPageBreak(editor); return true; }
  if (/^(zaznacz wszystko|zaznacz caly tekst)$/.test(n)) { editor.commands.selectAll(); return true; }
  if (/^(usun|skasuj|usun zaznaczenie)$/.test(n)) { c.deleteSelection().run(); return true; }
  if (/^(usun ostatnie slowo|skasuj ostatnie slowo)$/.test(n)) { const { $from,from } = editor.state.selection;
    const t = $from.parent.textBetween(0,$from.parentOffset,' ','\n');
    const w = /\S+[ \t\u00a0]*$/u.exec(t);
    if (w) c.deleteRange({from:from-w[0].length,to:from}).run(); return true; }
  if ((m = /^(?:wstaw )?tabel[ae] (\w+) na (\w+)$/.exec(n))) { const r = toNum(m[1]), k = toNum(m[2]); if (r && k && r <= 200 && k <= 50 && r*k <= 2000) { c.insertTable({ rows: r, cols: k, withHeaderRow: true }).run(); return true; } if (r !== null && k !== null) throw new Error('Podaj od 1 do 200 wierszy i do 50 kolumn, razem do 2000 komórek.'); }
  if (/^(wstaw date|dzisiejsza data|data)$/.test(n)) { c.insertContent(new Date().toLocaleDateString('pl-PL', { day: 'numeric', month: 'long', year: 'numeric' }) + ' r.').run(); return true; }
  if ((m = /^kolor (?:tekstu |czcionki )?(\w+)$/.exec(n)) && COLORS[m[1]]) { c.setColor(COLORS[m[1]]).run(); return true; }
  if (/^(podpis|wstaw podpis)$/.test(n)) { h.signature(); return true; }
  if (/^(zapisz|zapisz dokument)$/.test(n)) { h.save(); return true; }
  if (/^(drukuj|wydrukuj)$/.test(n)) { h.print(); return true; }
  if (/^(kreator|kreator dokumentu|uruchom kreator)$/.test(n)) { h.wizard(); return true; }
  if (/^(szukaj|znajdz|wyszukaj)$/.test(n)) { h.find(); return true; }
  if (/^(nastepne pole|dalej pole|pole)$/.test(n)) { nextField(editor); return true; }
  return false;
}
let voice: ReturnType<typeof createVoice> | null = null;
let capNext = true;
export const isDictating = () => !!voice?.isOn();
export function toggleDictation(root: HTMLElement, editor: Editor, onState?: (on: boolean) => void, hooks?: WriterHooks) {
  const hk: WriterHooks = hooks ?? { save() {}, print() {}, wizard() {}, find() {}, signature() {} };
  if (voice?.isOn()) return voice.toggle();
  {
    voice = createVoice({
      root, onState: (on) => { if (on) capNext = true; onState?.(on); },
      hint: 'Mów, a tekst się wpisze. Polecenia: „nowy akapit”, „pogrub”, „nagłówek 1”, „wyśrodkuj”, „lista punktowana”, „tabela 3 na 4”, „cofnij”, „zapisz”, „koniec”.',
      command: (n) => { const r = writerCommand(editor, n, hk); if (r && /^(nowy akapit|enter|nowa linia|nastepna linia|nowa strona|podzial strony)$/.test(n)) capNext = true; return r; },
      text: (said, literal) => {
        let t = literal ? said : said.replace(/\b(kropka)\b/gi, '.').replace(/\b(przecinek)\b/gi, ',').replace(/\b(pytajnik|znak zapytania)\b/gi, '?').replace(/\b(wykrzyknik)\b/gi, '!').replace(/\b(dwukropek)\b/gi, ':').replace(/(?:^|\s)(?:średnik|srednik)(?=\s|$)/gi, ';').replace(/\b(myślnik)\b/gi, '–')
          .replace(/\s+([.,?!:;])/g, '$1').trim();
        if (!literal && capNext && t) t = t.charAt(0).toUpperCase() + t.slice(1);
        const before = editor.state.doc.textBetween(Math.max(0, editor.state.selection.from - 1), editor.state.selection.from);
        const sep = before && !/\s/.test(before) && !/^[.,?!:;]/.test(t) ? ' ' : '';
        editor.chain().focus().insertContent({type:'text', text:sep + t}).run();
        capNext = /[.?!]$/.test(t);
      },
    });
  }
  return voice.toggle();
}

// ---------- podpis odręczny
export function signatureDialog(root: HTMLElement, editor: Editor) {
  if (editor.isDestroyed || !editor.isEditable) return;
  const source = editor.state.doc, selection = editor.state.selection;
  const bg = document.createElement('div'); bg.className = 'modal-bg';
  bg.innerHTML = `<form class="modal wide"><h3>Podpis odręczny</h3><p>Narysuj podpis myszą, rysikiem lub palcem.</p><canvas width="520" height="180" style="border:1px dashed #a0aec0;border-radius:6px;background:#fff;touch-action:none;max-width:100%"></canvas><div class="row"><button type="button" class="btn" data-x="clear">Wyczyść</button><span class="spacer"></span><button type="button" class="btn" data-x="cancel">Anuluj</button><button class="btn primary">Wstaw podpis</button></div></form>`;
  root.appendChild(bg);
  const cv = bg.querySelector('canvas')!, ctx = cv.getContext('2d');
  if (!ctx) { bg.remove(); toast(root, 'Nie udało się uruchomić rysowania podpisu.'); return; }
  ctx.lineWidth = 2.4; ctx.lineCap = 'round'; ctx.lineJoin = 'round'; ctx.strokeStyle = '#111';
  let down = false, any = false;
  const pt = (e: PointerEvent) => { const r = cv.getBoundingClientRect(); return [(e.clientX - r.left) * cv.width / r.width, (e.clientY - r.top) * cv.height / r.height]; };
  cv.addEventListener('pointerdown', (e) => { down = true; any = true; cv.setPointerCapture(e.pointerId); const [x, y] = pt(e); ctx.beginPath(); ctx.moveTo(x, y); ctx.lineTo(x + 0.1, y + 0.1); ctx.stroke(); });
  cv.addEventListener('pointermove', (e) => { if (!down) return; const [x, y] = pt(e); ctx.lineTo(x, y); ctx.stroke(); });
  cv.addEventListener('pointerup', () => { down = false; });
  bg.querySelector('[data-x=clear]')!.addEventListener('click', () => { ctx.clearRect(0, 0, cv.width, cv.height); any = false; });
  const close = () => { bg.remove(); if (!editor.isDestroyed) editor.commands.focus(); };
  bg.querySelector('[data-x=cancel]')!.addEventListener('click', close);
  bg.querySelector('form')!.addEventListener('submit', (e) => {
    e.preventDefault(); if (!any) { close(); return; }
    if (editor.isDestroyed) { close(); return; }
    if (!editor.isEditable || !editor.state.doc.eq(source) || !editor.state.selection.eq(selection)) {
      toast(root, 'Dokument lub zaznaczenie się zmieniło. Nie wstawiono podpisu.'); return;
    }
    // przytnij puste marginesy
    const d = ctx.getImageData(0, 0, cv.width, cv.height).data; let x0 = cv.width, y0 = cv.height, x1 = 0, y1 = 0;
    for (let y = 0; y < cv.height; y++) for (let x = 0; x < cv.width; x++) if (d[(y * cv.width + x) * 4 + 3] > 10) { x0 = Math.min(x0, x); x1 = Math.max(x1, x); y0 = Math.min(y0, y); y1 = Math.max(y1, y); }
    const w = x1 - x0 + 8, h = y1 - y0 + 8, out = document.createElement('canvas'); out.width = w; out.height = h;
    out.getContext('2d')!.drawImage(cv, x0 - 4, y0 - 4, w, h, 0, 0, w, h);
    const width = Math.min(220, w);
    editor.chain().focus().setImage({ src: out.toDataURL('image/png'), width, height: Math.round(h * width / w) } as never).run();
    close();
  });
}
