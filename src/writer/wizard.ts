// Kreator dokumentu: prowadzi użytkownika pytaniami, a następnie składa gotowe pismo (z AI lub z szablonu).
import type { Editor } from '@tiptap/core';
import { esc } from '../io/util';
import { toast } from '../ui';
import { ask, askVision, defaultSettings, type AiSettings, type ImgIn } from '../ai/core';
import { mdToHtml } from '../ai/core';
import { DOC_TYPES, type WizCtx } from './doctemplates';
import { nextField, fillFieldsDialog } from './formfields';
import { listen, speak, stopListening, stopSpeaking, speechInSupported, pickBest, parseSpokenDate, norm } from '../speech';

const TYPE_KEYS: Record<string, string> = { list: 'list', 'umowa-auto': 'samochod auto pojazd samochodu kupna sprzedazy', 'odwolanie-decyzja': 'odwolanie decyzja decyzji urzad administracyjna', 'odwolanie-sad': 'sad sadu pismo pozew sadowe', wypowiedzenie: 'wypowiedzenie umowy abonament', reklamacja: 'reklamacja reklamacje towar', pelnomocnictwo: 'pelnomocnictwo upowaznienie', podanie: 'podanie wniosek prosba', wezwanie: 'wezwanie zaplaty dlug naleznosc', 'umowa-najmu': 'najem najmu mieszkanie wynajem', 'umowa-zlecenie': 'zlecenie zlecenia', oswiadczenie: 'oswiadczenie', rezygnacja: 'praca pracy rezygnacja etat', inny: 'inny inne' };

const loadAi = (): AiSettings => { try { return { ...defaultSettings(), ...JSON.parse(localStorage.getItem('obp.ai.v1') ?? '{}') }; } catch { return defaultSettings(); } };
const todayPl = (d = new Date()) => d.toLocaleDateString('pl-PL', { day: 'numeric', month: 'long', year: 'numeric' }) + ' r.';
const f = (s: string) => `[wpisz: ${s}]`;
const lines = (t: string) => t.split('\n').map((x) => x.trim()).filter(Boolean);

export function openWizard(root: HTMLElement, editor: Editor) {
  const bg = document.createElement('div'); bg.className = 'modal-bg';
  bg.innerHTML = `<form class="modal wide wiz"><h3>📝 Kreator dokumentu <span class="wiz-step"></span></h3>
    <div class="wiz-voice"><button type="button" class="btn" data-x="voice" title="Kreator zada pytania na głos, a Ty odpowiadasz do mikrofonu">🎙 Kreator głosowy</button><span class="wiz-vstat"></span></div>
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
      <p class="wiz-q">📷 Pismo, na które odpowiadasz <small>(opcjonalnie: zdjęcie lub skan — asystent odczyta je i przygotuje odpowiedź)</small></p>
      <input id="w-img" type="file" accept="image/*"><small class="wiz-imgst"></small>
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
  let pic: ImgIn | null = null;
  g<HTMLInputElement>('w-img').addEventListener('change', async () => {
    const file = g<HTMLInputElement>('w-img').files?.[0]; const st = bg.querySelector<HTMLElement>('.wiz-imgst')!;
    if (!file) { pic = null; st.textContent = ''; return; }
    // zmniejsz do ok. 1600 px, żeby nie wysyłać ogromnych plików
    const url = URL.createObjectURL(file); const im = new Image();
    await new Promise<void>((ok) => { im.onload = () => ok(); im.onerror = () => ok(); im.src = url; });
    const k = Math.min(1, 1600 / Math.max(im.naturalWidth || 1, im.naturalHeight || 1)); const cv = document.createElement('canvas');
    cv.width = Math.round((im.naturalWidth || 1) * k); cv.height = Math.round((im.naturalHeight || 1) * k); cv.getContext('2d')!.drawImage(im, 0, 0, cv.width, cv.height); URL.revokeObjectURL(url);
    pic = { mime: 'image/jpeg', b64: cv.toDataURL('image/jpeg', 0.85).split(',')[1] };
    st.textContent = `Dołączono: ${file.name}. Użyj „Generuj z AI” — szablon nie odczyta zdjęcia.`;
  });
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
      const out = pic ? await askVision(s, system + ' Na załączonym zdjęciu jest pismo, na które użytkownik odpowiada: odczytaj je (nadawcę, sygnaturę, daty, żądania, terminy) i przygotuj odpowiedź zgodną z jego treścią i opisem użytkownika. Powołaj się w odpowiedzi na znak sprawy i datę pisma, jeśli są czytelne.', prompt, [pic]) : await ask(s, system, [{ role: 'user', text: prompt }]);
      insert(assemble(c, out, type));
    } catch (e) {
      btn('ai').disabled = false; btn('ai').textContent = '✨ Generuj z AI';
      toast(root, (e as Error).message + ' Możesz użyć „Z szablonu”.');
    }
  });

  // ---------- mikrofony przy polach i kreator głosowy
  const vstat = bg.querySelector<HTMLElement>('.wiz-vstat')!;
  const setSel = (id: string, v: string) => { const el = g<HTMLSelectElement>(id); el.value = v; el.dispatchEvent(new Event('change')); };
  const typeOpts = DOC_TYPES.map((t) => ({ value: t.id, keys: t.label + ' ' + (TYPE_KEYS[t.id] ?? '') }));
  const SKIP = /^(pomin|pomijam|nie|brak|dalej|nic|nie wiem)\b/;
  /** Wstawia wypowiedź do pola o podanym id. Zwraca true, gdy coś wpisano. */
  function applySpoken(id: string, said: string): boolean {
    const t = said.trim(); if (!t) return false;
    if (id === 'w-type') { const v = pickBest(t, typeOpts); if (!v) return false; setSel('w-type', v); return true; }
    if (id === 'w-tone') { const n = norm(t); setSel('w-tone', /nieformal|swobod|luzn|zwyk|prywat/.test(n) ? 'n' : 'f'); return true; }
    if (id === 'w-date') {
      const n = norm(t);
      if (/dzis|obecn/.test(n)) { setSel('w-date', 'today'); return true; }
      if (SKIP.test(n) || /bez daty|nie wiem/.test(n)) { setSel('w-date', 'none'); return true; }
      const d = parseSpokenDate(t); if (!d) return false;
      setSel('w-date', 'pick'); g<HTMLInputElement>('w-dpick').value = d; return true;
    }
    const el = g<HTMLInputElement & HTMLTextAreaElement>(id);
    const cap = t.charAt(0).toUpperCase() + t.slice(1);
    el.value = el.tagName === 'TEXTAREA' && el.value.trim() ? el.value.trimEnd() + (id === 'w-from' ? '\n' : ' ') + t : (id === 'w-topic' ? cap : t.replace(/[.!?]$/, ''));
    return true;
  }
  async function micFor(id: string, b: HTMLButtonElement) {
    if (b.classList.contains('rec')) { stopListening(); return; }
    b.classList.add('rec'); b.textContent = '⏺';
    try { const said = await listen(); if (said) { if (!applySpoken(id, said)) toast(root, `Nie rozpoznałem: „${said}”. Wybierz z listy lub spróbuj jeszcze raz.`); } else toast(root, 'Nic nie usłyszałem.'); }
    catch (e) { toast(root, (e as Error).message); }
    b.classList.remove('rec'); b.textContent = '🎤';
  }
  for (const id of ['w-type', 'w-to', 'w-tone', 'w-place', 'w-date', 'w-from', 'w-topic', 'w-att']) {
    const el = g(id); const w = document.createElement('div'); w.className = 'wiz-f'; el.parentElement!.insertBefore(w, el); w.appendChild(el);
    const mb = document.createElement('button'); mb.type = 'button'; mb.className = 'wiz-mic'; mb.textContent = '🎤'; mb.title = 'Powiedz zamiast pisać';
    if (!speechInSupported()) { mb.disabled = true; mb.title = 'Rozpoznawanie mowy niedostępne w tej przeglądarce'; }
    mb.addEventListener('click', () => void micFor(id, mb)); w.appendChild(mb);
  }
  let voiceOn = false;
  const stopVoice = () => { voiceOn = false; stopListening(); stopSpeaking(); vstat.textContent = ''; btn('voice').textContent = '🎙 Kreator głosowy'; };
  async function ask1(q: string): Promise<string> {
    vstat.textContent = '🔊 ' + q; await speak(q); if (!voiceOn) return '';
    for (let i = 0; i < 2; i++) {
      vstat.textContent = '🎤 Słucham… ' + q;
      const said = await listen(); if (!voiceOn) return '';
      if (said) { vstat.textContent = `Usłyszałem: „${said}”`; return said; }
    }
    return '';
  }
  btn('voice').addEventListener('click', async () => {
    if (voiceOn) { stopVoice(); return; }
    if (!speechInSupported()) { toast(root, 'Ta przeglądarka nie obsługuje rozpoznawania mowy. Użyj Chrome lub Edge albo wypełnij pola ręcznie.'); return; }
    voiceOn = true; btn('voice').textContent = '⏹ Zatrzymaj';
    try {
      const flow: { step: number; id: string; q: string; multi?: boolean }[] = [
        { step: 1, id: 'w-type', q: 'Jaki dokument chcesz przygotować? Na przykład umowa kupna-sprzedaży samochodu, odwołanie, reklamacja albo list.' },
        { step: 1, id: 'w-to', q: 'Do kogo ma być skierowany dokument?' },
        { step: 1, id: 'w-tone', q: 'Czy pismo ma być formalne, czy swobodne?' },
        { step: 2, id: 'w-place', q: 'Z jakiej miejscowości piszesz?' },
        { step: 2, id: 'w-date', q: 'Jaką datę wpisać? Powiedz: dzisiejsza, bez daty, albo na przykład: 20 grudnia.' },
        { step: 2, id: 'w-from', q: 'Podaj swoje imię, nazwisko i adres, albo powiedz: pomiń.' },
        { step: 3, id: 'w-topic', q: 'Opisz własnymi słowami, czego ma dotyczyć dokument i co ma zawierać.', multi: true },
        { step: 3, id: 'w-att', q: 'Czy będą załączniki? Wymień je albo powiedz: nie.' },
      ];
      for (const it of flow) {
        if (!voiceOn) return;
        step = it.step; show();
        let said = await ask1(it.q); if (!voiceOn) return;
        if (said && SKIP.test(norm(said)) && it.id !== 'w-date') continue;
        if (said && !applySpoken(it.id, said)) { said = await ask1('Nie zrozumiałem. Powiedz jeszcze raz.'); if (said && !SKIP.test(norm(said))) applySpoken(it.id, said); }
        if (it.multi && said) for (let k = 0; k < 4 && voiceOn; k++) {
          const more = await ask1('Czy chcesz coś dodać? Powiedz: dodaj, albo: dalej.'); if (!more || !/dodaj|tak|jeszcze/.test(norm(more))) break;
          const add = await ask1('Słucham.'); if (add) applySpoken(it.id, add);
        }
      }
      if (!voiceOn) return;
      step = N; show(); stopVoice();
      const s = loadAi(); const useAi = s.consent && (s.key || s.provider === 'openai');
      await speak(useAi ? 'Dziękuję. Generuję dokument.' : 'Dziękuję. Generuję dokument z szablonu.');
      btn(useAi ? 'ai' : 'tpl').click();
    } catch (e) { toast(root, (e as Error).message); stopVoice(); }
  });
  const baseClose = close;
  bg.querySelector('[data-x=cancel]')!.addEventListener('click', stopVoice);
  void baseClose;
  show();
  g('w-type').focus();
}
