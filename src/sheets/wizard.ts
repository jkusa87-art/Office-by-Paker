// Kreator tabeli: pytania (tekstowo lub głosowo) → gotowy arkusz z nagłówkiem, formatami, obramowaniem i wierszem sumy.
import { esc } from '../io/util';
import { toast } from '../ui';
import { ask, loadAiSettings } from '../ai/core';
import { listen, speak, stopListening, stopSpeaking, speechInSupported, pickBest, norm } from '../speech';

export type Kind = 'text' | 'num' | 'money' | 'date' | 'percent';
export interface ColSpec { name: string; kind: Kind; sum?: boolean }
export interface TableSpec { title: string; cols: ColSpec[]; rows: (string | number)[][]; emptyRows: number; header: string; borders: boolean }

export const guessKind = (n: string): Kind => {
  const t = norm(n);
  if (/\b(zl\b|cena|kwota|wartosc|koszt|netto|brutto|suma|razem|oplata|naleznosc|wynagrodzenie|przychod|wydatek)/.test(t)) return 'money';
  if (/\b(data|termin|dnia)/.test(t)) return 'date';
  if (/(vat|rabat|procent|%)/.test(t)) return 'percent';
  if (/\b(ilosc|szt|liczba|stan|godz|km|waga)/.test(t)) return 'num';
  return 'text';
};
const PRESETS: { id: string; label: string; keys: string; cols: string }[] = [
  { id: 'own', label: 'Własna tabela (podam kolumny)', keys: 'wlasna inna wlasne', cols: '' },
  { id: 'clients', label: 'Lista klientów', keys: 'klient klienci kontrahent', cols: 'Imię i nazwisko, Telefon, E-mail, Adres, Uwagi' },
  { id: 'quote', label: 'Kosztorys / faktura', keys: 'kosztorys faktura oferta wycena rachunek', cols: 'Lp., Nazwa, Ilość, Cena netto, VAT, Wartość brutto' },
  { id: 'budget', label: 'Budżet domowy', keys: 'budzet wydatki domowy domowy', cols: 'Data, Kategoria, Opis, Wydatek, Przychód' },
  { id: 'schedule', label: 'Harmonogram', keys: 'harmonogram plan grafik terminarz', cols: 'Data, Godzina, Zadanie, Osoba, Status' },
  { id: 'tasks', label: 'Lista zadań', keys: 'zadania zadan lista todo', cols: 'Zadanie, Termin, Osoba, Priorytet, Status' },
  { id: 'stock', label: 'Magazyn / stany', keys: 'magazyn stan towar produkty', cols: 'Kod, Nazwa, Ilość, Cena zakupu, Cena sprzedaży' },
  { id: 'repair', label: 'Zlecenia serwisowe', keys: 'serwis naprawa zlecenie zlecenia sprzet', cols: 'Nr zlecenia, Data przyjęcia, Klient, Telefon, Sprzęt, Usterka, Koszt, Status' },
  { id: 'ai', label: 'Opiszę własnymi słowami (asystent AI)', keys: 'opis asystent ai', cols: '' },
];
const HEADERS: [string, string][] = [['#2b6cb0', 'Niebieski'], ['#2f855a', 'Zielony'], ['#4a5568', 'Szary'], ['#c05621', 'Pomarańczowy'], ['#6b46c1', 'Fioletowy']];

export function openTableWizard(root: HTMLElement, apply: (s: TableSpec) => void) {
  const bg = document.createElement('div'); bg.className = 'modal-bg';
  bg.innerHTML = `<form class="modal wide wiz"><h3>📋 Kreator tabeli <span class="wiz-step"></span></h3>
    <div class="wiz-voice"><button type="button" class="btn" data-x="voice">🎙 Kreator głosowy</button><span class="wiz-vstat"></span></div>
    <section data-s="1"><p class="wiz-q">Jaką tabelę chcesz stworzyć?</p>
      <div class="wiz-f"><select id="t-pre">${PRESETS.map((p) => `<option value="${p.id}">${esc(p.label)}</option>`).join('')}</select></div>
      <p class="wiz-q">Tytuł tabeli <small>(opcjonalnie)</small></p><div class="wiz-f"><input id="t-title" placeholder="np. Klienci 2026"></div>
      <p class="wiz-q">Opis dla asystenta <small>(tylko przy „Opiszę własnymi słowami”)</small></p><div class="wiz-f"><textarea id="t-desc" rows="3" placeholder="Np. rejestr przyjętych laptopów z datą, klientem, usterką, kosztem naprawy i statusem"></textarea></div></section>
    <section data-s="2" hidden><p class="wiz-q">Kolumny <small>(oddzielone przecinkami; typ — waluta, data, liczba, procent — dobiorę po nazwie)</small></p>
      <div class="wiz-f"><textarea id="t-cols" rows="3"></textarea></div>
      <p class="wiz-q">Ile pustych wierszy do wypełnienia?</p><div class="wiz-f"><input id="t-rows" type="number" min="0" max="500" value="20"></div>
      <p class="wiz-q">Kolumny z sumą na dole <small>(nazwy po przecinku, puste = automatycznie kwoty)</small></p><div class="wiz-f"><input id="t-sum" placeholder="np. Wartość brutto"></div></section>
    <section data-s="3" hidden><p class="wiz-q">Kolor nagłówka</p><div class="wiz-f"><select id="t-hd">${HEADERS.map(([v, l]) => `<option value="${v}">${l}</option>`).join('')}</select></div>
      <p class="wiz-q">Obramowanie komórek</p><div class="wiz-f"><select id="t-bd"><option value="y">Tak</option><option value="n">Nie</option></select></div>
      <p class="wiz-note">Nagłówek zostanie pogrubiony i zamrożony, kolumny dopasowane, a kwoty sformatowane jako waluta.</p></section>
    <div class="row"><button type="button" class="btn" data-x="cancel">Anuluj</button><span class="spacer"></span><button type="button" class="btn" data-x="back" hidden>← Wstecz</button><button type="button" class="btn primary" data-x="next">Dalej →</button><button type="button" class="btn primary" data-x="go" hidden>Utwórz tabelę</button></div></form>`;
  root.appendChild(bg);
  const g = <T extends HTMLElement>(id: string) => bg.querySelector<T>('#' + id)!;
  const btn = (x: string) => bg.querySelector<HTMLButtonElement>(`[data-x=${x}]`)!;
  const vstat = bg.querySelector<HTMLElement>('.wiz-vstat')!;
  let step = 1; const N = 3;
  const show = () => {
    bg.querySelectorAll<HTMLElement>('section').forEach((s) => { s.hidden = Number(s.dataset.s) !== step; });
    bg.querySelector('.wiz-step')!.textContent = `(krok ${step} z ${N})`;
    btn('back').hidden = step === 1; btn('next').hidden = step === N; btn('go').hidden = step !== N;
  };
  const prefill = () => { const p = PRESETS.find((x) => x.id === g<HTMLSelectElement>('t-pre').value)!; if (p.cols) g<HTMLTextAreaElement>('t-cols').value = p.cols; };
  g('t-pre').addEventListener('change', prefill); prefill();
  const close = () => { bg.remove(); };
  bg.addEventListener('submit', (e) => e.preventDefault());

  const colsFromText = (t: string): ColSpec[] => t.split(/[,;\n]/).map((x) => x.trim()).filter(Boolean).map((name) => ({ name, kind: guessKind(name) }));
  async function build(): Promise<TableSpec | null> {
    const pre = g<HTMLSelectElement>('t-pre').value; const header = g<HTMLSelectElement>('t-hd').value; const borders = g<HTMLSelectElement>('t-bd').value === 'y';
    const emptyRows = Math.max(0, Math.min(500, Number(g<HTMLInputElement>('t-rows').value) || 0));
    let spec: TableSpec = { title: g<HTMLInputElement>('t-title').value.trim(), cols: colsFromText(g<HTMLTextAreaElement>('t-cols').value), rows: [], emptyRows, header, borders };
    const sumNames = g<HTMLInputElement>('t-sum').value.split(',').map((x) => norm(x)).filter(Boolean);
    if (pre === 'ai') {
      const s = loadAiSettings();
      if (!s.consent || (!s.key && s.provider !== 'openai')) { toast(root, 'Najpierw skonfiguruj Asystenta AI (✨ Asystent → ⚙) albo wybierz gotowy rodzaj tabeli.'); return null; }
      const out = await ask(s, 'Projektujesz tabele do arkusza kalkulacyjnego. Zwróć WYŁĄCZNIE JSON (bez komentarzy i bez bloku kodu): {"title":"","columns":[{"name":"","kind":"text|num|money|date|percent","sum":false}],"rows":[["..."]]}. Kolumny po polsku, 3–10 sztuk, sensowne dla opisu. "rows" tylko jeśli użytkownik podał konkretne dane (liczby jako liczby, daty jako tekst dd.mm.rrrr), inaczej []. Nie wymyślaj danych.', [{ role: 'user', text: g<HTMLTextAreaElement>('t-desc').value || 'tabela ogólna' }]);
      const j = JSON.parse(out.replace(/^```(?:json)?|```$/gim, '').trim()) as { title?: string; columns?: ColSpec[]; rows?: (string | number)[][] };
      if (!j.columns?.length) throw new Error('Asystent nie zaproponował kolumn.');
      spec = { ...spec, title: spec.title || j.title || '', cols: j.columns.map((c) => ({ name: String(c.name), kind: (['text', 'num', 'money', 'date', 'percent'] as Kind[]).includes(c.kind) ? c.kind : guessKind(String(c.name)), sum: !!c.sum })), rows: j.rows ?? [] };
    }
    if (!spec.cols.length) { toast(root, 'Podaj przynajmniej jedną kolumnę.'); return null; }
    for (const c of spec.cols) { if (sumNames.length ? sumNames.some((n) => norm(c.name).includes(n)) : (c.kind === 'money' && !/^(cena|stawka)/.test(norm(c.name)) && pre !== 'ai')) c.sum = true; }
    return spec;
  }
  async function go() {
    btn('go').disabled = true; btn('go').textContent = 'Tworzę…';
    try { const spec = await build(); if (spec) { stopVoice(); close(); apply(spec); } }
    catch (e) { toast(root, (e as Error).message); }
    btn('go').disabled = false; btn('go').textContent = 'Utwórz tabelę';
  }
  btn('cancel').addEventListener('click', () => { stopVoice(); close(); });
  btn('next').addEventListener('click', () => { step = Math.min(N, step + 1); show(); });
  btn('back').addEventListener('click', () => { step = Math.max(1, step - 1); show(); });
  btn('go').addEventListener('click', () => void go());

  // mikrofony przy polach
  async function micFor(id: string, b: HTMLButtonElement) {
    if (b.classList.contains('rec')) { stopListening(); return; }
    b.classList.add('rec'); b.textContent = '⏺';
    try { const said = await listen(); if (said) fillSpoken(id, said); else toast(root, 'Nic nie usłyszałem.'); } catch (e) { toast(root, (e as Error).message); }
    b.classList.remove('rec'); b.textContent = '🎤';
  }
  function fillSpoken(id: string, said: string) {
    if (id === 't-pre') { const v = pickBest(said, PRESETS.map((p) => ({ value: p.id, keys: p.label + ' ' + p.keys }))) ?? 'ai'; g<HTMLSelectElement>('t-pre').value = v; g('t-pre').dispatchEvent(new Event('change')); if (v === 'ai') g<HTMLTextAreaElement>('t-desc').value = said; return; }
    if (id === 't-cols') { const el = g<HTMLTextAreaElement>('t-cols'); el.value = (el.value.trim() ? el.value.trim() + ', ' : '') + said.replace(/\s+i\s+/g, ', '); return; }
    const el = g<HTMLInputElement & HTMLTextAreaElement>(id);
    el.value = id === 't-rows' ? String((said.match(/\d+/) ?? [el.value])[0]) : (el.value && el.tagName === 'TEXTAREA' ? el.value + ' ' : '') + said;
  }
  for (const id of ['t-pre', 't-title', 't-desc', 't-cols', 't-rows', 't-sum']) {
    const el = g(id); const w = el.parentElement!;
    const mb = document.createElement('button'); mb.type = 'button'; mb.className = 'wiz-mic'; mb.textContent = '🎤'; mb.title = 'Powiedz zamiast pisać';
    if (!speechInSupported()) { mb.disabled = true; mb.title = 'Rozpoznawanie mowy niedostępne w tej przeglądarce'; }
    mb.addEventListener('click', () => void micFor(id, mb)); w.appendChild(mb);
  }

  // kreator głosowy
  let voiceOn = false;
  const stopVoice = () => { voiceOn = false; stopListening(); stopSpeaking(); vstat.textContent = ''; btn('voice').textContent = '🎙 Kreator głosowy'; };
  async function ask1(q: string): Promise<string> {
    vstat.textContent = '🔊 ' + q; await speak(q); if (!voiceOn) return '';
    for (let i = 0; i < 2; i++) { vstat.textContent = '🎤 Słucham… ' + q; const said = await listen(); if (!voiceOn) return ''; if (said) { vstat.textContent = `Usłyszałem: „${said}”`; return said; } }
    return '';
  }
  const STOP = /^(koniec|to wszystko|wystarczy|gotowe|dalej|nic|stop)\b/;
  btn('voice').addEventListener('click', async () => {
    if (voiceOn) { stopVoice(); return; }
    if (!speechInSupported()) { toast(root, 'Ta przeglądarka nie obsługuje rozpoznawania mowy. Użyj Chrome lub Edge.'); return; }
    voiceOn = true; btn('voice').textContent = '⏹ Zatrzymaj';
    try {
      step = 1; show();
      const first = await ask1('Jaką tabelę chcesz stworzyć? Na przykład lista klientów, kosztorys, budżet domowy, harmonogram, zlecenia serwisowe, albo opisz własnymi słowami.'); if (!voiceOn) return;
      const pre = pickBest(first, PRESETS.filter((p) => p.id !== 'own' && p.id !== 'ai').map((p) => ({ value: p.id, keys: p.label + ' ' + p.keys })));
      if (pre) { g<HTMLSelectElement>('t-pre').value = pre; g('t-pre').dispatchEvent(new Event('change')); }
      step = 2; show();
      if (!pre) {
        // własna tabela: zbieramy kolumny po jednej
        g<HTMLSelectElement>('t-pre').value = 'own'; g<HTMLTextAreaElement>('t-cols').value = '';
        const names: string[] = [];
        for (let i = 1; i <= 20 && voiceOn; i++) {
          const n = await ask1(i === 1 ? 'Podaj nazwę pierwszej kolumny.' : `Podaj nazwę kolumny numer ${i}, albo powiedz: koniec.`); if (!n || STOP.test(norm(n))) break;
          names.push(n.replace(/[.!?]$/, '')); g<HTMLTextAreaElement>('t-cols').value = names.join(', ');
        }
        if (!names.length) { toast(root, 'Nie podano kolumn.'); stopVoice(); return; }
      } else {
        const extra = await ask1('Czy dodać jakieś kolumny do gotowego zestawu? Wymień je lub powiedz: nie.'); if (!voiceOn) return;
        if (extra && !/^nie\b/.test(norm(extra))) fillSpoken('t-cols', extra);
      }
      const rows = await ask1('Ile pustych wierszy przygotować?'); if (!voiceOn) return; if (/\d+/.test(rows)) fillSpoken('t-rows', rows);
      const title = await ask1('Jaki tytuł nadać tabeli? Możesz powiedzieć: bez tytułu.'); if (!voiceOn) return;
      if (title && !/^bez\b|^nie\b/.test(norm(title))) g<HTMLInputElement>('t-title').value = title.replace(/[.!?]$/, '');
      step = 3; show();
      stopVoice(); await speak('Tworzę tabelę.'); void go();
    } catch (e) { toast(root, (e as Error).message); stopVoice(); }
  });
  show();
}
