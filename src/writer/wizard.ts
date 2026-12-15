// Kreator dokumentu: prowadzi użytkownika pytaniami, a następnie składa gotowe pismo (z AI lub z szablonu).
import type { Editor } from '@tiptap/core';
import { esc } from '../io/util';
import { toast } from '../ui';
import { ask, defaultSettings, type AiSettings } from '../ai/core';
import { mdToHtml } from '../ai/core';
import { DOC_TYPES, type WizCtx } from './doctemplates';
import { nextField, fillFieldsDialog } from './formfields';

const loadAi = (): AiSettings => { try { return { ...defaultSettings(), ...JSON.parse(localStorage.getItem('obp.ai.v1') ?? '{}') }; } catch { return defaultSettings(); } };
const todayPl = (d = new Date()) => d.toLocaleDateString('pl-PL', { day: 'numeric', month: 'long', year: 'numeric' }) + ' r.';
const f = (s: string) => `[wpisz: ${s}]`;
const lines = (t: string) => t.split('\n').map((x) => x.trim()).filter(Boolean);

export function openWizard(root: HTMLElement, editor: Editor) {
  const bg = document.createElement('div'); bg.className = 'modal-bg';
  bg.innerHTML = `<form class="modal wide wiz"><h3>📝 Kreator dokumentu <span class="wiz-step"></span></h3>
    <section data-s="1"><p class="wiz-q">Jaki dokument chcesz przygotować?</p>
      <select id="w-type">${DOC_TYPES.map((t) => `<option value="${t.id}">${esc(t.label)}</option>`).join('')}</select>
      <p class="wiz-q">Do kogo jest skierowany? <small>(np. Sąd Rejonowy w Kielcach, Urząd Miasta, ciocia Ania, Jan Kowalski)</small></p>
      <input id="w-to" placeholder="adresat">
      <p class="wiz-q">Styl pisma</p>
      <select id="w-tone"><option value="f">Formalny (urząd, sąd, firma)</option><option value="n">Swobodny (rodzina, znajomi)</option></select></section>
    <section data-s="2" hidden><p class="wiz-q">Miejscowość</p><input id="w-place" placeholder="np. Włoszczowa">
      <p class="wiz-q">Jaką datę wpisać?</p>
      <select id="w-date"><option value="today">Dzisiejszą</option><option value="pick">Wybraną (np. przyszłą)</option><option value="none">Zostaw do uzupełnienia</option></select>
      <input id="w-dpick" type="date" hidden>
      <p class="wiz-q">Dane nadawcy <small>(imię, nazwisko, adres — każda linia osobno; puste = pola do uzupełnienia)</small></p>
      <textarea id="w-from" rows="3"></textarea></section>
    <section data-s="3" hidden><p class="wiz-q">Czego dotyczy dokument? Opisz własnymi słowami</p>
      <textarea id="w-topic" rows="6" placeholder="Np. samochód Opel Astra 2012 sprzedaję za 15 000 zł, kupujący odbiera dziś…"></textarea>
      <p class="wiz-q">Załączniki <small>(opcjonalnie, po przecinku: np. kopia decyzji, dowód zakupu)</small></p>
      <input id="w-att"></section>
    <section data-s="4" hidden><p class="wiz-q">Gotowe do wygenerowania.</p>
      <p class="wiz-sum"></p>
      <p class="wiz-note">„Z AI” układa treść z Twojego opisu (wymaga klucza w ustawieniach asystenta). „Z szablonu” działa bez internetu. Dane, których nie podano, zostaną jako żółte pola do uzupełnienia (F4 przechodzi do następnego). Pisma prawne warto sprawdzić z prawnikiem.</p></section>
    <div class="row"><button type="button" class="btn" data-x="cancel">Anuluj</button><span class="spacer"></span><button type="button" class="btn" data-x="back" hidden>← Wstecz</button><button type="button" class="btn primary" data-x="next">Dalej →</button><button type="button" class="btn" data-x="tpl" hidden>Z szablonu</button><button type="button" class="btn primary" data-x="ai" hidden>✨ Generuj z AI</button></div></form>`;
  root.appendChild(bg);
  const g = <T extends HTMLElement>(id: string) => bg.querySelector<T>('#' + id)!;
  const btn = (x: string) => bg.querySelector<HTMLButtonElement>(`[data-x=${x}]`)!;
  let step = 1; const N = 4;
  const show = () => {
    bg.querySelectorAll<HTMLElement>('section').forEach((s) => { s.hidden = Number(s.dataset.s) !== step; });
    bg.querySelector('.wiz-step')!.textContent = `(krok ${step} z ${N})`;
    btn('back').hidden = step === 1; btn('next').hidden = step === N; btn('tpl').hidden = btn('ai').hidden = step !== N;
    if (step === N) bg.querySelector('.wiz-sum')!.textContent = `${DOC_TYPES.find((t) => t.id === g<HTMLSelectElement>('w-type').value)!.label}${g<HTMLInputElement>('w-to').value ? ' — do: ' + g<HTMLInputElement>('w-to').value : ''}.`;
  };
  const close = () => { bg.remove(); editor.commands.focus(); };
  btn('cancel').addEventListener('click', close);
  btn('next').addEventListener('click', () => { step = Math.min(N, step + 1); show(); });
  btn('back').addEventListener('click', () => { step = Math.max(1, step - 1); show(); });
  g<HTMLSelectElement>('w-date').addEventListener('change', () => { g('w-dpick').hidden = g<HTMLSelectElement>('w-date').value !== 'pick'; });
  bg.addEventListener('submit', (e) => e.preventDefault());

  const ctx = (): WizCtx => {
    const dsel = g<HTMLSelectElement>('w-date').value, dp = g<HTMLInputElement>('w-dpick').value;
    const date = dsel === 'today' ? todayPl() : dsel === 'pick' && dp ? todayPl(new Date(dp + 'T12:00:00')) : f('data');
    return { to: g<HTMLInputElement>('w-to').value.trim(), topic: g<HTMLTextAreaElement>('w-topic').value, formal: g<HTMLSelectElement>('w-tone').value === 'f', place: g<HTMLInputElement>('w-place').value.trim(), date };
  };
  const wrapP = (t: string, align?: string) => `<p${align ? ` style="text-align:${align}"` : ''}>${esc(t)}</p>`;
  function assemble(c: WizCtx, bodyMd: string, type: string): string {
    const isContract = type === 'umowa-auto';
    const from = lines(g<HTMLTextAreaElement>('w-from').value);
    const fromBlock = isContract ? '' : (from.length ? from : [f('imię i nazwisko'), f('adres'), f('telefon / e-mail')]).map((x) => wrapP(x)).join('');
    const placeDate = isContract ? '' : wrapP(`${c.place || f('miejscowość')}, ${c.date}`, 'right');
    const to = !isContract && c.to ? [c.to, ...(c.formal ? [f('adres adresata')] : [])].map((x) => wrapP(x, 'right')).join('') : '';
    let body = mdToHtml(bodyMd).replace(/<h[123]>(.*?)<\/h[123]>/, '<h2 style="text-align:center">$1</h2>');
    const att = g<HTMLInputElement>('w-att').value.split(',').map((x) => x.trim()).filter(Boolean);
    const attHtml = att.length ? `<p><strong>Załączniki:</strong></p><ol>${att.map((a) => `<li><p>${esc(a)}</p></li>`).join('')}</ol>` : '';
    const sign = isContract ? '<p></p><p>……………………………………&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;……………………………………</p><p>Sprzedający&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;Kupujący</p>' : wrapP(f('podpis (imię i nazwisko)'), 'right');
    return fromBlock + placeDate + to + body + sign + attHtml;
  }
  function insert(html: string) {
    if (editor.isEmpty) editor.commands.setContent(html); else editor.chain().focus('end').insertContent(html).run();
    close();
    const n = nextField(editor);
    if (n) { toast(root, `Dokument gotowy. Do uzupełnienia: ${n} pól.`); fillFieldsDialog(root, editor, toast); } else toast(root, 'Dokument gotowy.');
  }
  btn('tpl').addEventListener('click', () => {
    const type = g<HTMLSelectElement>('w-type').value; const c = ctx();
    insert(assemble(c, DOC_TYPES.find((t) => t.id === type)!.body(c), type));
  });
  btn('ai').addEventListener('click', async () => {
    const type = g<HTMLSelectElement>('w-type').value; const c = ctx(); const dt = DOC_TYPES.find((t) => t.id === type)!;
    const s = loadAi();
    if (!s.consent || (!s.key && s.provider !== 'openai')) { toast(root, 'Najpierw skonfiguruj Asystenta AI (przycisk ✨ Asystent → ⚙) albo użyj „Z szablonu”.'); return; }
    btn('ai').disabled = true; btn('ai').textContent = 'Generuję…';
    const system = 'Jesteś ekspertem od pism i dokumentów w Polsce. Piszesz po polsku, poprawnym, naturalnym językiem, w stylu ' + (c.formal ? 'formalnym' : 'swobodnym') + '. Zwróć WYŁĄCZNIE treść dokumentu w Markdown: najpierw tytuł (linia zaczynająca się od „# ”, pomiń dla zwykłego listu), potem treść i formułę zakończenia. NIE pisz nagłówka z miejscowością, datą, danymi nadawcy ani adresata, NIE pisz podpisu ani listy załączników – program doda je sam. Nie wymyślaj faktów, kwot, numerów, dat ani danych osobowych: każdą brakującą daną zapisz jako pole w formacie [wpisz: opis]. Powołuj się na przepisy tylko wtedy, gdy jesteś ich pewien. Bez komentarzy poza dokumentem.';
    const prompt = `Rodzaj dokumentu: ${dt.ai}.\nAdresat: ${c.to || '(nie podano)'}.\nMiejscowość: ${c.place || '(brak)'}; data: ${c.date}.\nOpis sprawy od użytkownika: ${c.topic || '(brak — zaproponuj ogólny wzór z polami [wpisz: …])'}.\nZałączniki: ${g<HTMLInputElement>('w-att').value || 'brak'}.`;
    try {
      const out = await ask(s, system, [{ role: 'user', text: prompt }]);
      insert(assemble(c, out, type));
    } catch (e) {
      btn('ai').disabled = false; btn('ai').textContent = '✨ Generuj z AI';
      toast(root, (e as Error).message + ' Możesz użyć „Z szablonu”.');
    }
  });
  show();
  g('w-type').focus();
}
