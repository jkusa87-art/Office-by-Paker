// Wzory użytkownika, dyktowanie z komendami głosowymi i podpis odręczny.
import type { Editor } from '@tiptap/core';
import { dialog, toast } from '../ui';
import { esc } from '../io/util';
import { listen, stopListening, speechInSupported, norm } from '../speech';
import { fillFieldsDialog, nextField } from './formfields';

const TKEY = 'obp.tpls.v1';
interface Tpl { name: string; html: string; at: number }
const loadT = (): Tpl[] => { try { return JSON.parse(localStorage.getItem(TKEY) ?? '[]'); } catch { return []; } };
const saveT = (l: Tpl[]) => { try { localStorage.setItem(TKEY, JSON.stringify(l)); } catch { /* brak miejsca */ } };

export async function saveAsTemplate(root: HTMLElement, editor: Editor, suggested = '') {
  if (editor.isEmpty) { toast(root, 'Dokument jest pusty.'); return; }
  const r = await dialog(root, 'Zapisz jako wzór', [{ label: 'Nazwa wzoru (np. Karta gwarancyjna). Miejsca do uzupełnienia zapisz jako [wpisz: …]', value: suggested }]);
  const name = r?.[0]?.trim(); if (!name) return;
  const l = loadT().filter((x) => x.name !== name); l.unshift({ name, html: editor.getHTML(), at: Date.now() }); saveT(l);
  toast(root, `Zapisano wzór „${name}”.`);
}

export function openTemplates(root: HTMLElement, editor: Editor) {
  const bg = document.createElement('div'); bg.className = 'modal-bg';
  const draw = () => {
    const l = loadT();
    bg.innerHTML = `<form class="modal wide"><h3>Moje wzory</h3>${l.length ? `<div class="tpl-list">${l.map((t, i) => `<div class="tpl-row"><span>${esc(t.name)}<small>${new Date(t.at).toLocaleDateString('pl-PL')}</small></span><button type="button" class="btn primary" data-use="${i}">Użyj</button><button type="button" class="btn" data-del="${i}" title="Usuń wzór">🗑</button></div>`).join('')}</div>` : '<p>Nie masz jeszcze wzorów. Napisz dokument z polami [wpisz: …] i wybierz Plik → Zapisz jako wzór.</p>'}<div class="row"><span class="spacer"></span><button type="button" class="btn" data-x="close">Zamknij</button></div></form>`;
    bg.querySelector('[data-x=close]')!.addEventListener('click', () => { bg.remove(); editor.commands.focus(); });
    bg.querySelectorAll<HTMLElement>('[data-del]').forEach((b) => b.addEventListener('click', () => { const x = loadT(); x.splice(Number(b.dataset.del), 1); saveT(x); draw(); }));
    bg.querySelectorAll<HTMLElement>('[data-use]').forEach((b) => b.addEventListener('click', () => {
      const t = loadT()[Number(b.dataset.use)]; if (!t) return;
      if (editor.isEmpty) editor.commands.setContent(t.html); else editor.chain().focus('end').insertContent(t.html).run();
      bg.remove(); if (nextField(editor)) fillFieldsDialog(root, editor, toast);
    }));
  };
  bg.addEventListener('submit', (e) => e.preventDefault());
  root.appendChild(bg); draw();
}

// ---------- dyktowanie
let dictating = false;
export const isDictating = () => dictating;
export async function toggleDictation(root: HTMLElement, editor: Editor, onState?: (on: boolean) => void) {
  if (dictating) { dictating = false; stopListening(); onState?.(false); return; }
  if (!speechInSupported()) { toast(root, 'Ta przeglądarka nie obsługuje rozpoznawania mowy. Użyj Chrome lub Edge.'); return; }
  dictating = true; onState?.(true); toast(root, 'Dyktuj. Komendy: „nowy akapit”, „kropka”, „przecinek”, „pytajnik”, „koniec dyktowania”.');
  let capNext = true; let empty = 0;
  while (dictating) {
    let said = '';
    try { said = await listen(); } catch (e) { toast(root, (e as Error).message); break; }
    if (!dictating) break;
    if (!said) { if (++empty > 6) { toast(root, 'Dyktowanie zatrzymane (cisza).'); break; } continue; }
    empty = 0;
    const n = norm(said);
    if (/koniec dyktowania|zakoncz dyktowanie|stop dyktowanie/.test(n)) break;
    if (/^(nowy akapit|enter|nowa linia)$/.test(n)) { editor.chain().focus().enter().run(); capNext = true; continue; }
    if (/^(cofnij|anuluj)$/.test(n)) { editor.commands.undo(); continue; }
    if (/^(pogrubienie|pogrub)$/.test(n)) { editor.chain().focus().toggleBold().run(); continue; }
    // znaki interpunkcyjne wypowiedziane słowami
    let t = said.replace(/\b(kropka)\b/gi, '.').replace(/\b(przecinek)\b/gi, ',').replace(/\b(pytajnik|znak zapytania)\b/gi, '?').replace(/\b(wykrzyknik)\b/gi, '!').replace(/\b(dwukropek)\b/gi, ':').replace(/\b(średnik)\b/gi, ';').replace(/\b(myślnik)\b/gi, '–')
      .replace(/\s+([.,?!:;])/g, '$1').trim();
    if (capNext && t) t = t.charAt(0).toUpperCase() + t.slice(1);
    const before = editor.state.doc.textBetween(Math.max(0, editor.state.selection.from - 1), editor.state.selection.from);
    const sep = before && !/\s/.test(before) && !/^[.,?!:;]/.test(t) ? ' ' : '';
    editor.chain().focus().insertContent(sep + t).run();
    capNext = /[.?!]$/.test(t);
  }
  dictating = false; stopListening(); onState?.(false);
}

// ---------- podpis odręczny
export function signatureDialog(root: HTMLElement, editor: Editor) {
  const bg = document.createElement('div'); bg.className = 'modal-bg';
  bg.innerHTML = `<form class="modal wide"><h3>Podpis odręczny</h3><p>Narysuj podpis myszą, rysikiem lub palcem.</p><canvas width="520" height="180" style="border:1px dashed #a0aec0;border-radius:6px;background:#fff;touch-action:none;max-width:100%"></canvas><div class="row"><button type="button" class="btn" data-x="clear">Wyczyść</button><span class="spacer"></span><button type="button" class="btn" data-x="cancel">Anuluj</button><button class="btn primary">Wstaw podpis</button></div></form>`;
  root.appendChild(bg);
  const cv = bg.querySelector('canvas')!, ctx = cv.getContext('2d')!;
  ctx.lineWidth = 2.4; ctx.lineCap = 'round'; ctx.lineJoin = 'round'; ctx.strokeStyle = '#111';
  let down = false, any = false;
  const pt = (e: PointerEvent) => { const r = cv.getBoundingClientRect(); return [(e.clientX - r.left) * cv.width / r.width, (e.clientY - r.top) * cv.height / r.height]; };
  cv.addEventListener('pointerdown', (e) => { down = true; any = true; cv.setPointerCapture(e.pointerId); const [x, y] = pt(e); ctx.beginPath(); ctx.moveTo(x, y); ctx.lineTo(x + 0.1, y + 0.1); ctx.stroke(); });
  cv.addEventListener('pointermove', (e) => { if (!down) return; const [x, y] = pt(e); ctx.lineTo(x, y); ctx.stroke(); });
  cv.addEventListener('pointerup', () => { down = false; });
  bg.querySelector('[data-x=clear]')!.addEventListener('click', () => { ctx.clearRect(0, 0, cv.width, cv.height); any = false; });
  const close = () => { bg.remove(); editor.commands.focus(); };
  bg.querySelector('[data-x=cancel]')!.addEventListener('click', close);
  bg.querySelector('form')!.addEventListener('submit', (e) => {
    e.preventDefault(); if (!any) { close(); return; }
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
