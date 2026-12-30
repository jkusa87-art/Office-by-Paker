import { prepareScan } from '../ai/scan';
import { wizardRequest } from '../ai/wizardRequest';
// Kreator dokumentu: prowadzi użytkownika pytaniami, a następnie składa gotowe pismo (z AI lub z szablonu).
import type { Editor } from '@tiptap/core';
import { esc } from '../io/util';
import { toast } from '../ui';
import { T } from '../i18n';
import { ask, askVision, loadAiSettings, type ImgIn } from '../ai/core';
import { mdToHtml } from '../ai/core';
import { DOC_TYPES, type WizCtx } from './doctemplates';
import { appendTemplate, fillFieldsDialog, senderLine } from './formfields';
import { isWizardCommand, listen, speak, stopListening, stopSpeaking, speechInSupported, pickBest, parseSpokenDate, spokenToday, norm, askUntilNext, splitNext, NEXT_INTRO } from '../speech';

const TYPE_KEYS: Record<string, string> = { list: 'list', 'umowa-auto': 'samochod auto pojazd samochodu kupna sprzedazy', 'odwolanie-decyzja': 'odwolanie decyzja decyzji urzad administracyjna', 'odwolanie-sad': 'sad sadu pismo pozew sadowe', wypowiedzenie: 'wypowiedzenie umowy abonament', reklamacja: 'reklamacja reklamacje towar', pelnomocnictwo: 'pelnomocnictwo upowaznienie', podanie: 'podanie wniosek prosba', wezwanie: 'wezwanie zaplaty dlug naleznosc', 'umowa-najmu': 'najem najmu mieszkanie wynajem', 'umowa-zlecenie': 'zlecenie zlecenia', oswiadczenie: 'oswiadczenie', rezygnacja: 'praca pracy rezygnacja etat', inny: 'inny inne' };

const contracts: Record<string, [string, string]> = {
  'umowa-auto': ['Sprzedający', 'Kupujący'],
  'umowa-najmu': ['Wynajmujący', 'Najemca'],
  'umowa-zlecenie': ['Zleceniodawca', 'Zleceniobiorca'],
};

const partyForms: Record<string, string> = {
  Sprzedający: 'sprzedajacego', Kupujący: 'kupujacego',
  Wynajmujący: 'wynajmujacego', Najemca: 'najemcy',
  Zleceniodawca: 'zleceniodawcy', Zleceniobiorca: 'zleceniobiorcy',
};

function contractDetails(c: WizCtx, type: string, pair: [string, string]) {
  const car = type === 'umowa-auto';
  const [name, ...address] = c.from ?? [];
  const [otherName, ...otherAddress] = (c.to || '').split(';').map(part => part.trim());
  const row = (a: string, b: string) => '<tr>' + [a, b].map(value =>
    '<td><p>' + value.split('\n').map(esc).join('<br>') + '</p></td>').join('') + '</tr>';
  const header = (a: string, b: string) => '<tr>' + [a, b].map(label => '<th><p><strong>' + esc(label) + '</strong></p></th>').join('') + '</tr>';
  const nameLabel = car ? 'imię i nazwisko' : 'imię i nazwisko lub nazwa';
  const identifier = type === 'umowa-zlecenie' ? 'NIP lub PESEL' : 'PESEL';
  const parties = header(...pair) + row(name || f(nameLabel), otherName || f(nameLabel))
    + row(address.join('\n') || f('adres'), otherAddress.filter(Boolean).join('\n') || f('adres'))
    + row(identifier + ': ' + f(identifier), 'PESEL: ' + f('PESEL'))
    + (car ? row('Dowód: ' + f('seria i numer'), 'Dowód: ' + f('seria i numer')) : '');
  const vehicle = car ? '<p data-keep-next="1"><strong>Dane pojazdu</strong></p><table>'
    + row('Marka i model', f('marka') + ' ' + f('model'))
    + row('Rok produkcji', f('rok')) + row('Numer rejestracyjny', f('numer rejestracyjny'))
    + row('VIN', f('VIN')) + row('Przebieg', f('przebieg w km') + ' km') + '</table>' : '';
  return '<p data-keep-next="1">Data zawarcia umowy: ' + esc(c.date) + ' · Miejscowość: ' + esc(c.place || f('miejscowość'))
    + '</p><table>' + parties + '</table>' + vehicle;
}

function signatureTable(pair: [string, string]) {
  return '<table><tr>' + pair.map(label =>
    '<td><p></p><p style="text-align:center">………………………………</p><p style="text-align:center">' + esc(label) + '</p></td>'
  ).join('') + '</tr></table>';
}

const todayPl = (d = new Date()) => d.toLocaleDateString('pl-PL', { day: 'numeric', month: 'long', year: 'numeric' }) + ' r.';
const f = (s: string) => `[wpisz: ${s}]`;
const lines = (t: string) => t.split('\n').map((x) => x.trim()).filter(Boolean);

export function openWizard(root: HTMLElement, editor: Editor) {
  if (editor.isDestroyed) return;
  const source = editor.state.doc;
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
  const generation = wizardRequest(bg, btn('ai'), 'Generuję…');
  const roles = () => contracts[g<HTMLSelectElement>('w-type').value];
  const toLabel = g('w-to').previousElementSibling!;
  const fromLabel = g('w-from').previousElementSibling!;
  const initialLabels = [fromLabel.innerHTML, toLabel.innerHTML];
  function updateLabels() {
    const pair = roles();
    if (pair) {
      fromLabel.textContent = pair[0] + ' — imię i nazwisko lub nazwa, adres w kolejnej linii';
      toLabel.textContent = pair[1] + ' — dane drugiej strony umowy';
    } else {
      fromLabel.innerHTML = initialLabels[0];
      toLabel.innerHTML = initialLabels[1];
    }
  }
  g('w-type').addEventListener('change', updateLabels);
  let step = 1; const N = 4;
  const show = () => {
    bg.querySelectorAll<HTMLElement>('section').forEach((s) => { s.hidden = Number(s.dataset.s) !== step; });
    bg.querySelector('.wiz-step')!.textContent = `(krok ${step} z ${N})`;
    btn('back').hidden = step === 1; btn('next').hidden = step === N; btn('tpl').hidden = btn('ai').hidden = step !== N;
    if (step === N && roles()) {
      const c = ctx();
      bg.querySelector('.wiz-sum')!.textContent = [T(DOC_TYPES.find((t) => t.id === g<HTMLSelectElement>('w-type').value)!.label), T(roles()[0]) + ': ' + (c.from?.join(', ') || T('do uzupełnienia')), T(roles()[1]) + ': ' + (c.to || T('do uzupełnienia')), c.place, c.date].filter(Boolean).join(' · ');
    } else if (step === N) bg.querySelector('.wiz-sum')!.textContent = `${DOC_TYPES.find((t) => t.id === g<HTMLSelectElement>('w-type').value)!.label}${g<HTMLInputElement>('w-to').value ? ' — do: ' + g<HTMLInputElement>('w-to').value : ''}.`;
  };
  const close = () => { pendingScan?.cancel(); generation.cancel(); stopVoice(); editor.off('destroy', close); bg.remove(); if (!editor.isDestroyed) editor.commands.focus(); };
  editor.once('destroy', close);
  btn('cancel').addEventListener('click', close);
  btn('next').addEventListener('click', () => { stopVoice(); step = Math.min(N, step + 1); show(); });
  btn('back').addEventListener('click', () => { stopVoice(); step = Math.max(1, step - 1); show(); });
  g<HTMLSelectElement>('w-date').addEventListener('change', () => { g('w-dpick').hidden = g<HTMLSelectElement>('w-date').value !== 'pick'; });
  bg.addEventListener('submit', (e) => e.preventDefault());

  const ctx = (): WizCtx => {
    const dsel = g<HTMLSelectElement>('w-date').value, dp = g<HTMLInputElement>('w-dpick').value;
    const date = dsel === 'today' ? todayPl() : dsel === 'pick' && dp ? todayPl(new Date(dp + 'T12:00:00')) : f('data');
    return { from: lines(g<HTMLTextAreaElement>('w-from').value), to: g<HTMLInputElement>('w-to').value.trim(), topic: g<HTMLTextAreaElement>('w-topic').value, formal: g<HTMLSelectElement>('w-tone').value === 'f', place: g<HTMLInputElement>('w-place').value.trim(), date };
  };
  const wrapP = (t: string, align?: string) => `<p${align ? ` style="text-align:${align}"` : ''}>${esc(t)}</p>`;
  function assemble(c: WizCtx, bodyMd: string, type: string, template = false): string {
    const pair = contracts[type];
    const isContract = template && !!pair;
    const from = c.from ?? [];
    const fromBlock = isContract ? '' : (from.length ? from : [f('imię i nazwisko'), f('adres'), f('telefon / e-mail')]).map((x) => wrapP(x)).join('');
    const placeDate = isContract ? '' : wrapP(`${c.place || f('miejscowość')}, ${c.date}`, 'right');
    const to = !isContract && c.to ? [c.to, ...(c.formal ? [f('adres adresata')] : [])].map((x) => wrapP(x, 'right')).join('') : '';
    let body = mdToHtml(bodyMd).replace(/<h[123]>(.*?)<\/h[123]>/, '<h2 style="text-align:center">$1</h2>');
    if (isContract) body = body.replace('</h2>', () => '</h2>' + contractDetails(c, type, pair));
    const att = g<HTMLInputElement>('w-att').value.split(',').map((x) => x.trim()).filter(Boolean);
    const attHtml = att.length ? `<p><strong>Załączniki:</strong></p><ol>${att.map((a) => `<li><p>${esc(a)}</p></li>`).join('')}</ol>` : '';
    const sign = pair ? signatureTable(pair) : wrapP(f('podpis (imię i nazwisko)'), 'right');
    return fromBlock + placeDate + to + body + sign + attHtml;
  }
  let dictateRemaining = false;
  function insert(html: string) {
    if (!bg.isConnected || editor.isDestroyed) return;
    if (!editor.state.doc.eq(source)) {
      toast(root, 'Dokument się zmienił. Otwórz ponownie kreator, aby wstawić dokument.'); return;
    }
    const hits = appendTemplate(editor, html);
    if (!hits) { toast(root, 'Nie udało się wstawić dokumentu.'); return; }
    close();
    const n = hits.length;
    if (n) { toast(root, `Dokument gotowy. Do uzupełnienia: ${n} pól.`); fillFieldsDialog(root, editor, toast, dictateRemaining, hits); } else toast(root, 'Dokument gotowy.');
  }
  let pic: ImgIn | null = null;
  let pendingScan: ReturnType<typeof prepareScan> | undefined;
  const scanInput = g<HTMLInputElement>('w-img');
  scanInput.addEventListener('change', async () => {
    generation.cancel();
    pendingScan?.cancel();
    pendingScan = undefined;
    pic = null;
    const file = scanInput.files?.[0];
    const st = bg.querySelector<HTMLElement>('.wiz-imgst')!;
    btn('ai').disabled = !!file;
    st.textContent = file ? 'Odczytuję zdjęcie…' : '';
    if (!file) return;
    let task: ReturnType<typeof prepareScan> | undefined;
    try {
      pendingScan = task = prepareScan(file,1600,0.85);
      const image = await task.result;
      if (!image || task !== pendingScan || !bg.isConnected) return;
      pic = image;
      st.textContent = 'Dołączono: ' + file.name + '. Użyj „Generuj z AI” — szablon nie odczyta zdjęcia.';
    } catch {
      if (task !== pendingScan || !bg.isConnected) return;
      scanInput.value = '';
      st.textContent = 'Nie udało się odczytać zdjęcia. Wybierz inny plik.';
    } finally {
      if (task === pendingScan) { pendingScan = undefined; btn('ai').disabled = false; }
    }
  });
  btn('tpl').addEventListener('click', () => {
    stopVoice();
    const type = g<HTMLSelectElement>('w-type').value; const c = ctx();
    insert(assemble(c, DOC_TYPES.find((t) => t.id === type)!.body(c), type, true));
  });
  btn('ai').addEventListener('click', async () => {
    stopVoice();
    const type = g<HTMLSelectElement>('w-type').value; const c = ctx(); const dt = DOC_TYPES.find((t) => t.id === type)!;
    const s = loadAiSettings();
    if (!s.consent || (!s.key && s.provider !== 'openai')) { toast(root, 'Najpierw skonfiguruj Asystenta AI (przycisk ✨ Asystent → ⚙) albo użyj „Z szablonu”.'); return; }
    const system = 'Jesteś ekspertem od pism i dokumentów w Polsce. Piszesz po polsku, poprawnym, naturalnym językiem, w stylu ' + (c.formal ? 'formalnym' : 'swobodnym') + '. Zwróć WYŁĄCZNIE treść dokumentu w Markdown: najpierw tytuł (linia zaczynająca się od „# ”, pomiń dla zwykłego listu), potem treść i formułę zakończenia. NIE pisz nagłówka z miejscowością, datą, danymi nadawcy ani adresata, NIE pisz podpisu ani listy załączników – program doda je sam. Nie wymyślaj faktów, kwot, numerów, dat ani danych osobowych: każdą brakującą daną zapisz jako pole w formacie [wpisz: opis]. Powołuj się na przepisy tylko wtedy, gdy jesteś ich pewien. Bez komentarzy poza dokumentem.';
    const prompt = `Rodzaj dokumentu: ${dt.ai}.\nAdresat: ${c.to || '(nie podano)'}.\nMiejscowość: ${c.place || '(brak)'}; data: ${c.date}.\nOpis sprawy od użytkownika: ${c.topic || '(brak — zaproponuj ogólny wzór z polami [wpisz: …])'}.\nZałączniki: ${g<HTMLInputElement>('w-att').value || 'brak'}.`;
    await generation.run(signal => pic ? askVision(s, system + ' Na załączonym zdjęciu jest pismo, na które użytkownik odpowiada: odczytaj je (nadawcę, sygnaturę, daty, żądania, terminy) i przygotuj odpowiedź zgodną z jego treścią i opisem użytkownika. Powołaj się w odpowiedzi na znak sprawy i datę pisma, jeśli są czytelne.', prompt, [pic], signal)
      : ask(s, system, [{ role: 'user', text: prompt }], signal),
      out => insert(assemble(c, out, type)),
      message => toast(root, message + ' Możesz użyć „Z szablonu”.'));
  });

  // ---------- mikrofony przy polach i kreator głosowy
  const vstat = bg.querySelector<HTMLElement>('.wiz-vstat')!;
  const setSel = (id: string, v: string) => { const el = g<HTMLSelectElement>(id); el.value = v; el.dispatchEvent(new Event('change')); };
  const typeOpts = DOC_TYPES.map((t) => ({ value: t.id, keys: t.label + ' ' + (TYPE_KEYS[t.id] ?? '') }));
  function spokenType(text: string) {
    const n = norm(text);
    // Rozpoznaj cel pisma przed jego przedmiotem, np. reklamację wynajmu auta.
    const intent = /\b(reklamacj\w*|reklamowac|zareklamowac|pelnomocnictw\w*|upowazni(?:c|enie)|wezw(?:ac|anie) do zaplaty|oswiadczeni[ae]|wypowiedziec|wypowiedzenie|rozwiazac umowe|zrezygnowac)\b/.exec(n)?.[0];
    if (intent) {
      if (/^(za)?reklam/.test(intent)) return 'reklamacja';
      if (/^(pelnomoc|upowazni)/.test(intent)) return 'pelnomocnictwo';
      if (intent.startsWith('wezw')) return 'wezwanie';
      if (intent.startsWith('oswiadczen')) return 'oswiadczenie';
      return /\bprac(e|y|a)\b/.test(n) ? 'rezygnacja' : 'wypowiedzenie';
    }
    // Wypowiedzenie ma pierwszeństwo przed rodzajem wypowiadanej umowy.
    if (n === 'rezygnacja') return 'rezygnacja';
    if (/\b(wypowiedze|wypowiedzi|rezygn)/.test(n)) return /\bprac(e|y|a)\b/.test(n) ? 'rezygnacja' : 'wypowiedzenie';
    if (/\b(odwol|pozew|sprzeciw)/.test(n)) {
      if (/\bsad(u|ow\w*)?\b/.test(n)) return 'odwolanie-sad';
      if (/\b(decyz|administr|urz)/.test(n)) return 'odwolanie-decyzja';
    }
    const vehicle = /\b(aut[ao]|pojazd\w*|samoch[oó]d\w*)\b/.test(n);
    const rental = /\b(najem|najmu|wynaj\w*)\b/.test(n);
    if (vehicle && rental) return null; // Szablon najmu dotyczy lokalu.
    if (vehicle && /\b(kupic|kupuje|sprzedac|sprzedaje)\b/.test(n)) return 'umowa-auto';
    if (rental && /\b(mieszkan\w*|lokal\w*|dom|domu)\b/.test(n)) return 'umowa-najmu';
    if (/\bumow[aye]\b/.test(n)) {
      if (/\b(najm|wynaj|mieszkan)/.test(n)) return 'umowa-najmu';
      if (/\bzlecen/.test(n)) return 'umowa-zlecenie';
      if (/\b(aut[ao]|pojazd|samoch)/.test(n)) return 'umowa-auto';
      return null;
    }
    return pickBest(text, typeOpts);
  }
  const SKIP = /^(pomin|pomijam|nie|brak|dalej|nic|nie wiem|nie ma)$/;
  /** Wstawia wypowiedź do pola o podanym id. Zwraca true, gdy coś wpisano. */
  function applySpoken(id: string, said: string, replace = false): boolean {
    let t = said.trim(); if (!t) return false;
    if (id === 'w-place') {
      t = t.replace(/^(?:miejscowość|miejscowosc|miasto)\s*[:,-]?\s+/i, '').trim();
      if (!/^[\p{L}][\p{L} .’'-]*$/u.test(t) || /\.\.+|[.!?]\s+[a-z]/.test(t) || t.split(/\s+/).length > 6) return false;
    }
    if (roles() && (id === 'w-to' || id === 'w-from')) {
      if (/^(to wszystkie|nie rozumiem|czy mozesz|prosze powtorzyc|dziekuje za uwage|wloz to)\b/.test(norm(t))) return false;
    }
    if (id === 'w-type') { const v = spokenType(t); if (!v) return false; setSel('w-type', v); return true; }
    if (id === 'w-tone') {
      const n = norm(t).replace(/\bnie (formal|oficjal)/g, 'nie$1');
      const formal = /\b(?:formal|urzed|oficjal)/.test(n);
      const casual = /\b(?:nieformal|nieoficjal|swobod|luzn|zwyk|prywat)/.test(n);
      if (formal === casual) return false;
      setSel('w-tone', casual ? 'n' : 'f');
      return true;
    }
    if (id === 'w-date') {
      const n = norm(t);
      if (spokenToday(n)) { setSel('w-date', 'today'); return true; }
      if (SKIP.test(n) || /bez daty|nie wiem/.test(n)) { setSel('w-date', 'none'); return true; }
      const d = parseSpokenDate(t); if (!d) return false;
      setSel('w-date', 'pick'); g<HTMLInputElement>('w-dpick').value = d; return true;
    }
    const el = g<HTMLInputElement & HTMLTextAreaElement>(id);
    const marks: Record<string, string> = { przecinek: ', ' };
    if (el.tagName === 'TEXTAREA') Object.assign(marks, { 'nowa linia': '\n', 'nowy akapit': '\n' });
    if (id === 'w-to' && roles()) Object.assign(marks, { 'nowa linia': '; ', 'nowy akapit': '; ' });
    if (id === 'w-topic') Object.assign(marks, { kropka: '. ', 'znak zapytania': '? ', wykrzyknik: '! ', dwukropek: ': ', średnik: '; ', srednik: '; ', myślnik: ' — ', myslnik: ' — ', wielokropek: '… ' });
    t = t.replace(/(^|\s)(przecinek|nowa linia|nowy akapit|kropka|znak zapytania|wykrzyknik|dwukropek|średnik|srednik|myślnik|myslnik|wielokropek)(?=\s|$)/gi,
      (match, _, word: string) => marks[word.toLowerCase()] ?? match).replace(/ +\n *|\n +/g, '\n').replace(/ {2,}/g, ' ').trim();
    if (!t) return false;
    if (!/[\p{L}\d]/u.test(t) && (id === 'w-from' || id === 'w-to')) return false;
    if (id === 'w-from') t = t.split('\n').map(senderLine).join('\n');
    const cap = t.charAt(0).toUpperCase() + t.slice(1);
    el.value = !replace && el.tagName === 'TEXTAREA' && el.value.trim() ? el.value.trimEnd() + (id === 'w-from' ? '\n' : ' ') + t : (id === 'w-topic' ? cap : t.replace(/[.!?]$/, ''));
    return true;
  }
  async function micFor(id: string, b: HTMLButtonElement) {
    if (mic === b) { stopVoice(); return; }
    stopVoice();
    const token = session;
    mic = b; b.classList.add('rec'); b.textContent = '⏺';
    try {
      let uncertain = false;
      const said = await listen('pl-PL', () => { uncertain = true; });
      if (token !== session) return;
      if (uncertain) { toast(root, 'Niepewne rozpoznanie. Powtórz odpowiedź.'); return; }
      const answer = splitNext(said).text;
      if (isWizardCommand(answer)) return;
      if (!said) toast(root, 'Nic nie usłyszałem.');
      else if (answer && !SKIP.test(norm(answer))) {
        if (applySpoken(id, answer)) keepField(id);
        else toast(root, 'Nie rozpoznano odpowiedzi. Spróbuj ponownie.');
      }
    } catch (e) { if (token === session) toast(root, (e as Error).message); }
    finally { if (token === session) stopVoice(); }
  }
  const flow: { step: number; id: string; q: string }[] = [
    { step: 1, id: 'w-type', q: 'Jaki dokument chcesz przygotować? Na przykład umowa kupna-sprzedaży samochodu, odwołanie, reklamacja albo list.' },
    { step: 1, id: 'w-to', q: 'Do kogo ma być skierowany dokument?' },
    { step: 1, id: 'w-tone', q: 'Czy pismo ma być formalne, czy swobodne?' },
    { step: 2, id: 'w-place', q: 'Z jakiej miejscowości piszesz?' },
    { step: 2, id: 'w-date', q: 'Jaką datę wpisać? Powiedz: dzisiejsza, bez daty, albo na przykład: 20 grudnia.' },
    { step: 2, id: 'w-from', q: 'Podaj swoje imię, nazwisko i adres i powiedz: dalej. Albo powiedz samo: dalej, aby pominąć.' },
    { step: 3, id: 'w-topic', q: 'Opisz własnymi słowami, czego ma dotyczyć dokument. Mów, ile potrzebujesz, a na koniec powiedz: dalej.' },
    { step: 3, id: 'w-att', q: 'Jakie będą załączniki? Wymień je, albo powiedz samo: dalej, jeśli ich nie ma.' },
  ];
  for (const { id } of flow) {
    const el = g(id); const w = document.createElement('div'); w.className = 'wiz-f'; el.parentElement!.insertBefore(w, el); w.appendChild(el);
    const mb = document.createElement('button'); mb.type = 'button'; mb.className = 'wiz-mic'; mb.textContent = '🎤'; mb.title = 'Powiedz zamiast pisać';
    if (!speechInSupported()) { mb.disabled = true; mb.title = 'Rozpoznawanie mowy niedostępne w tej przeglądarce'; }
    mb.addEventListener('click', () => void micFor(id, mb)); w.appendChild(mb);
  }
  let session = 0, voiceOn = false;
  let mic: HTMLButtonElement | null = null;
  function stopVoice() {
    session++;
    if (voiceOn || mic) stopListening();
    if (voiceOn) stopSpeaking();
    if (mic) { mic.classList.remove('rec'); mic.textContent = '🎤'; mic = null; }
    voiceOn = false; vstat.textContent = ''; btn('voice').textContent = '🎙 Kreator głosowy';
  }
  let i = 0, resume = -1;
  const drafts = new Map<number, string[]>();
  const controls = [...flow.map(f => f.id), 'w-dpick'].map(id => g<HTMLInputElement | HTMLSelectElement | HTMLTextAreaElement>(id));
  const snapshot = () => controls.map(el => el.value);
  const history: string[][] = [];
  let before: string[] | undefined;
  const redo: string[][] = [];
  // Manual edits and individual microphones must survive undo of unrelated voice corrections.
  function keepField(id: string) {
    const field = flow.findIndex(item => item.id === id);
    drafts.delete(field);
    if (!before) return;
    redo.length = 0;
    for (const j of id === 'w-date' ? [field, flow.length] : [field]) {
      for (const state of [...history, before]) state[j] = controls[j].value;
    }
  }
  function manualEdit(event: Event) {
    const id = (event.target as HTMLElement).id;
    const field = flow.findIndex(item => item.id === (id === 'w-dpick' ? 'w-date' : id));
    if (field < 0) return;
    stopVoice();
    keepField(flow[field].id);
  }
  bg.addEventListener('input', manualEdit);
  // Some browser controls emit only change. Internal setSel events do not bubble.
  bg.addEventListener('change', event => {
    if ((event.target as HTMLElement).matches('select, input[type=date]')) manualEdit(event);
  });
  const fields: Record<string, string> = {
    'typ dokumentu': 'w-type', 'rodzaj dokumentu': 'w-type', 'styl dokumentu': 'w-tone',
    'date zawarcia umowy': 'w-date', 'date umowy': 'w-date', 'date dokumentu': 'w-date',
    'miejsce zawarcia umowy': 'w-place', 'miasto': 'w-place',
    'tresc dokumentu': 'w-topic', 'tresc pisma': 'w-topic', 'temat pisma': 'w-topic',
    typ: 'w-type', adresata: 'w-to', styl: 'w-tone', miejscowosc: 'w-place',
    date: 'w-date', nadawce: 'w-from', tresc: 'w-topic', temat: 'w-topic', zalaczniki: 'w-att',
  };
  btn('voice').addEventListener('click', async () => {
    if (voiceOn) { stopVoice(); return; }
    if (!speechInSupported()) { toast(root, 'Ta przeglądarka nie obsługuje rozpoznawania mowy. Użyj Chrome lub Edge albo wypełnij pola ręcznie.'); return; }
    stopVoice();
    const token = session;
    const alive = () => token === session && bg.isConnected && !editor.isDestroyed;
    voiceOn = true; btn('voice').textContent = '⏹ Zatrzymaj';
    try {
      if (i === 0 && !drafts.size) await speak(NEXT_INTRO + ' Możesz też powiedzieć wstecz, powtórz pytanie, popraw adresata na Jan Kowalski, cofnij fragment lub zatrzymaj. Na końcu możesz powiedzieć odczytaj dane.');

      while (alive()) {
        const it = flow[i];
        const firstReview = !before;
        if (!it) {
          const values = snapshot();
          if (before && values.some((v, j) => v !== before![j])) {
            redo.length = 0;
            history.push(before);
            if (history.length > 30) history.shift();
          }
          before = values;
        }
        step = it ? it.step : N; show();
        const draft = drafts.get(i) ?? [];
        drafts.set(i, draft);
        let command = '', correction = '';
        let partyPart = '';
        let paused = false;
        const pair = roles();
        const question = pair && it?.id === 'w-to' ? pair[1] + '. Podaj imię i nazwisko lub nazwę. Przed adresem powiedz nowa linia. Na końcu powiedz dalej.'
          : pair && it?.id === 'w-from' ? pair[0] + '. Podaj imię i nazwisko lub nazwę. Powiedz nowa linia, podaj adres i powiedz dalej.'
          : it ? it.q : 'Powiedz utwórz z szablonu, utwórz z szablonu i wypełnij pola, generuj z AI, popraw i nazwę pola lub zatrzymaj, aby sprawdzić dane.';
        const review = !it && pair && firstReview ? bg.querySelector('.wiz-sum')!.textContent + '. Sprawdź dane. Możesz powiedzieć popraw adresata, nadawcę lub miejscowość. ' : '';
        const parts = await askUntilNext(review + question, {
          alive, draft, onSilence: () => { paused = true; }, status: t => { if (alive()) vstat.textContent = t; },
          interrupt: said => {
            const raw = splitNext(said).text;
            if (!it) {
              const append = /^(dodaj załącznik|dodaj zalacznik|dopisz do treści|dopisz do tresci)\s+(.+)$/i.exec(raw);
              if (append) { command = norm(append[1]); correction = append[2]; return true; }
            }
            if (/^(?:popraw|zmien) (?:\S+ ){1,6}na .+ (?:popraw|zmien) (?:\S+ ){1,6}na /.test(norm(raw))) {
              command = 'kilka poprawek';
              return true;
            }
            const party = pair && /^(?:popraw|zmień|zmien)\s+(adres|imię i nazwisko|imie i nazwisko|nazwę|nazwe)\s+(\S+?)[:,]?\s+na\s+(.+)$/i.exec(raw);
            if (party && pair) {
              const side = pair.findIndex(role => partyForms[role] === norm(party[2]));
              if (side < 0) { command = 'inna strona'; return true; }
              command = side === 0 ? 'popraw nadawce' : 'popraw adresata';
              partyPart = norm(party[1]);
              correction = party[3];
              return true;
            }
            const change = /^(?:popraw|zmień|zmien)\s+(.+?)[:,]?\s+na\s+(.+)$/i.exec(raw);
            const n = change ? 'popraw ' + norm(change[1]) : norm(raw).replace(/^zmien /, 'popraw ');
            if (change) correction = change[2];
            if (!it || /^(wyczysc odpowiedz|cofnij fragment|odczytaj dane|odczytaj odpowiedz|wstecz|powtorz( pytanie)?|pomin|zatrzymaj|anuluj)$/.test(n) ||
                (n.startsWith('popraw ') && Object.prototype.hasOwnProperty.call(fields, n.slice(7)))) {
              command = n; return true;
            }
            return false;
          },
        });
        if (!alive()) return;
        if (paused || command === 'zatrzymaj') {
          stopVoice();
          vstat.textContent = 'Wstrzymano. Kliknij „Kreator głosowy”, aby kontynuować.';
          return;
        }
        if (command === 'anuluj') { drafts.clear(); history.length = redo.length = 0; before = undefined; i = 0; resume = -1; return; }
        if (!it && /^(cofnij|ponow) zmiane$/.test(command)) {
          const undo = command === 'cofnij zmiane';
          const source = undo ? history : redo;
          const current = snapshot();
          let old = source.pop();
          while (old && old.every((v,j) => v === current[j])) old = source.pop();
          if (old) {
            (undo ? redo : history).push(current);
            const restored = old;
            controls.forEach((el, j) => {
              if (el.value === restored[j]) return;
              if (el.tagName === 'SELECT') setSel(el.id, restored[j]);
              else el.value = restored[j];
              drafts.delete(j);
            });
            before = snapshot();
          }
          await speak(undo ? (old ? 'Cofnięto zmianę.' : 'Nie ma zmian do cofnięcia.')
            : (old ? 'Ponowiono zmianę.' : 'Nie ma zmian do ponowienia.'));
          continue;
        }
        if (!it && pair) {
          const parties = [g<HTMLTextAreaElement>('w-from'), g<HTMLInputElement>('w-to')];
          const lines = parties.map((el, j) => el.value.split(j ? ';' : '\n').map(s => s.trim()));
          const put = (j: number, parts: string[]) => {
            parties[j].value = parts.join(j ? '; ' : '\n');
            drafts.delete(flow.findIndex(f => f.id === parties[j].id));
          };
          if (command === 'zamien strony umowy') {
            if (lines[0].some(s => s.includes(';'))) {
              await speak('Usuń średniki z danych pierwszej strony przed zamianą.');
              continue;
            }
            put(0, lines[1]); put(1, lines[0]);
            await speak('Zamieniono strony umowy.');
            continue;
          }
          const action = /^(wyczysc adres|odczytaj dane|skopiuj adres do|wyczysc dane) (\S+)$/.exec(command);
          if (action) {
            const j = pair.findIndex(role => partyForms[role] === action[2]);
            if (j < 0) { await speak('Nie rozpoznano strony umowy.'); continue; }
            if (action[1] === 'odczytaj dane') {
              await speak(pair[j] + '. ' + (lines[j].join(', ') || 'Brak danych.'));
              continue;
            }
            if (action[1] === 'skopiuj adres do') {
              const address = lines[1-j].slice(1).filter(Boolean);
              if (!lines[j][0] || !address.length || (j && address.some(s => s.includes(';')))) {
                await speak('Sprawdź nazwę strony i adres źródłowy.');
                continue;
              }
              put(j, [lines[j][0], ...address]);
            } else put(j, action[1] === 'wyczysc adres' ? [lines[j][0]] : []);
            await speak('Zaktualizowano dane.');
            continue;
          }
        }
        if (!it && command.startsWith('odczytaj ') && command !== 'odczytaj dane' && command !== 'odczytaj odpowiedz') {
          const key = command.slice(9);
          if (Object.prototype.hasOwnProperty.call(fields, key)) {
            const el = g<HTMLInputElement | HTMLSelectElement>(fields[key]);
            const value = el.id === 'w-date' ? ctx().date : el instanceof HTMLSelectElement ? el.selectedOptions[0].text : el.value;
            await speak(value || 'Brak danych.');
            continue;
          }
        }
        if (it && command === 'wyczysc odpowiedz') {
          draft.length = 0;
          await speak('Zacznij odpowiedź od początku.');
          continue;
        }
        if (!it && command === 'dopisz do tresci' && correction) {
          await speak(applySpoken('w-topic', correction, false) ? 'Dopisano treść.' : 'Nie rozpoznano treści.');
          continue;
        }
        if (!it && (command === 'dodaj zalacznik' || command === 'usun ostatni zalacznik')) {
          const field = g<HTMLInputElement>('w-att');
          const items = field.value.split(',').map(s => s.trim()).filter(Boolean);
          if (command === 'usun ostatni zalacznik') {
            await speak(items.pop() ? 'Usunięto ostatni załącznik.' : 'Nie ma załączników.');
            if (!alive()) return;
            field.value = items.join(', ');
          } else if (correction && applySpoken('w-att', correction, true)) {
            field.value = [...items, field.value].join(', ');
            await speak('Dodano załącznik.');
          }
          continue;
        }
        if (command === 'cofnij fragment') {
          await speak(draft.pop() ? 'Usunięto ostatni fragment.' : 'Nie ma fragmentów do usunięcia.');
          continue;
        }
        if (command === 'odczytaj odpowiedz') {
          await speak(draft.join(' ') || 'Brak bieżącej odpowiedzi.');
          continue;
        }
        if (command === 'odczytaj dane') {
          const c = ctx();
          const summary = [
            g<HTMLSelectElement>('w-type').selectedOptions[0].text,
            (pair?.[1] ?? 'Adresat') + ': ' + (c.to || 'brak'), c.formal ? 'Styl formalny' : 'Styl swobodny',
            'Miejscowość: ' + (c.place || 'brak'), 'Data: ' + c.date,
            (pair?.[0] ?? 'Nadawca') + ': ' + (g<HTMLTextAreaElement>('w-from').value || 'brak'),
            'Treść: ' + (c.topic || 'brak'), 'Załączniki: ' + (g<HTMLInputElement>('w-att').value || 'brak'),
          ];
          for (const line of summary) { if (!alive()) return; await speak(line); }
          continue;
        }
        if (!it && command.startsWith('wyczysc ')) {
          const key = command.slice(8);
          const id = Object.prototype.hasOwnProperty.call(fields, key) ? fields[key] : '';
          if (id && !['w-type','w-tone'].includes(id)) {
            if (id === 'w-date') setSel(id, 'none');
            else g<HTMLInputElement>(id).value = '';
            drafts.delete(flow.findIndex(f => f.id === id));
            await speak('Wyczyszczono pole.');
          } else await speak('Nie można wyczyścić tego pola.');
          continue;
        }
        if (command === 'wstecz') { i = Math.max(0, i - 1); resume = -1; continue; }
        if (command.startsWith('powtorz')) continue;
        if (command === 'kilka poprawek') {
          await speak('Podaj po jednej poprawce. Zachowano poprzednie dane.');
          continue;
        }
        if (command === 'inna strona') {
          await speak('Nie rozpoznano strony tej umowy. Zachowano poprzednie dane.');
          continue;
        }
        if (command.startsWith('popraw ')) {
          const index = flow.findIndex(item => item.id === fields[command.slice(7)]);
          if (index >= 0 && correction) {
            const id = flow[index].id;
            const field = g<HTMLInputElement | HTMLTextAreaElement>(id);
            const previous = field.value;
            const separator = id === 'w-to' ? ';' : '\n';
            if (partyPart === 'adres' && !previous.split(separator)[0].trim()) {
              await speak('Najpierw podaj imię i nazwisko lub nazwę strony umowy.');
              continue;
            }
            if (applySpoken(id, correction, true)) {
              if (partyPart) {
                const [name, ...address] = previous.split(separator).map(s => s.trim());
                const updated = field.value.split(separator).map(s => s.trim());
                if (!updated[0] || (partyPart !== 'adres' && updated.length > 1)) {
                  field.value = previous;
                  await speak('Popraw tylko jedno pole. Zachowano poprzednie dane.');
                  continue;
                }
                field.value = (partyPart === 'adres' ? [name, ...updated] : [updated[0], ...address])
                  .join(id === 'w-to' ? '; ' : '\n');
              }
              drafts.delete(index);
              await speak('Zmieniono pole.');
              if (index === i) { i = resume >= 0 ? resume : i + 1; resume = -1; }
            } else await speak('Nie rozpoznano poprawki. Zachowano poprzednią wartość.');
            continue;
          }
          if (index >= 0) { if (resume < 0 && index !== i) resume = i; i = index; continue; }
        }
        if (!it) {
          if (/^(utworz |generuj )?z szablonu( i wypelnij pola)?$/.test(command)) {
            dictateRemaining = command.endsWith(' i wypelnij pola');
            btn('tpl').click();
          }
          else if (/^generuj z (ai|a i|ej aj)$/.test(command)) btn('ai').click();
          else if (command) { await speak('Nie rozpoznano polecenia.'); continue; }
          return;
        }
        drafts.delete(i);
        const answer = command === 'pomin' ? '' : parts.join(it.id === 'w-from' ? '\n' : it.id === 'w-att' ? ', ' : ' ');
        if (answer && !SKIP.test(norm(answer)) && !applySpoken(it.id, answer, true)) {
          await speak(it.id === 'w-place' ? 'Powiedz samą nazwę miejscowości lub pomiń.' : it.id === 'w-type' && /\bumow[aye]\b/.test(norm(answer))
            ? 'Jaka to umowa? Powiedz umowa najmu, umowa zlecenia, umowa sprzedaży samochodu lub inny dokument.'
            : 'Nie rozpoznano odpowiedzi. Spróbuj ponownie lub powiedz pomiń.');
          continue;
        }
        i = resume >= 0 ? resume : i + 1;
        resume = -1;
      }
    } catch (e) { if (alive()) toast(root, (e as Error).message); }
    finally { if (alive()) stopVoice(); }
  });
  show();
  g('w-type').focus();
}
