import { wizardRequest, wizardJson } from '../ai/wizardRequest';
// Kreator tabeli: pytania (tekstowo lub głosowo) → gotowy arkusz z nagłówkiem, formatami, obramowaniem i wierszem sumy.
import { MAX_ROWS, MAX_COLS, parseInput, colName } from './model';
import { esc } from '../io/util';
import { toast } from '../ui';
import { T } from '../i18n';
import { ask, loadAiSettings } from '../ai/core';
import { speak, speechInSupported, pickBest, norm } from '../speech';
import { guidedVoice } from '../guidedVoice';
import type { InvoiceSpec } from './invoice';

export type Kind = 'text' | 'num' | 'money' | 'date' | 'time' | 'percent';
export interface ColSpec { name: string; kind: Kind; sum?: boolean }
export interface TableSpec { title: string; cols: ColSpec[]; rows: (string | number)[][]; emptyRows: number; header: string; borders: boolean;
  /** Wzory kolumn; „#” zastępuje numer wiersza. Puste wiersze pozostają puste. */
  calc?: (string | undefined)[];
  /** Podsumowanie budżetu obok tabeli: numery kolumn kategorii, wydatków i przychodów. */
  budget?: { category: number; expense: number; income: number };
  /** Gotowy wzór faktury zamiast zwykłej tabeli; `emptyRows` to liczba pozycji. */
  invoice?: InvoiceSpec }

/** Kategorie budżetu; wszystko, czego nie ma na liście, trafia do wiersza „Inne”. */
export const BUDGET_CATEGORIES = ['Mieszkanie', 'Jedzenie', 'Rachunki', 'Transport', 'Zdrowie', 'Rozrywka', 'Wynagrodzenie'];

/** Wzory dla znanych kolumn kosztorysu. `names` to polskie pierwowzory nazw. */
export function calcColumns(names: string[]): (string | undefined)[] | undefined {
  const at = (re: RegExp) => { const i = names.findIndex((n) => re.test(norm(n).trim())); return i < 0 ? undefined : i; };
  const qty = at(/^ilosc( szt)?$/), price = at(/^cena( jednostkowa)?( netto)?$/);
  if (qty === undefined || price === undefined) return undefined;
  const ref = (i: number) => colName(i) + '#';
  const out: (string | undefined)[] = names.map(() => undefined);
  const net = at(/^wartosc( netto)?$/), vat = at(/^(stawka )?vat$/), tax = at(/^kwota vat$/), gross = at(/^(wartosc|kwota|razem) brutto$/), no = at(/^lp$/), name = at(/^nazwa/);
  const unless = (f: string) => `IF(OR(${ref(qty)}="",${ref(price)}=""),"",${f})`;
  const netValue = net === undefined ? `ROUND(${ref(qty)}*${ref(price)},2)` : ref(net);
  const taxValue = tax !== undefined ? ref(tax) : vat !== undefined ? `ROUND(${netValue}*N(${ref(vat)}),2)` : '0';
  if (net !== undefined) out[net] = unless(`ROUND(${ref(qty)}*${ref(price)},2)`);
  // Stawka wpisana słownie („zw.”) daje zerowy podatek.
  if (tax !== undefined && vat !== undefined) out[tax] = unless(`ROUND(${netValue}*N(${ref(vat)}),2)`);
  if (gross !== undefined && (vat !== undefined || tax !== undefined)) out[gross] = unless(`${netValue}+${taxValue}`);
  if (no !== undefined && name !== undefined) out[no] = `IF(${ref(name)}="","",ROW()-ROW(${colName(no)}$@))`;
  return out.some(Boolean) ? out : undefined;
}

export const guessKind = (n: string): Kind => {
  const t = norm(n);
  if (n.includes('%')) return 'percent';
  if (/^(godzina|godz|czas rozpoczecia|czas zakonczenia)( |$)/.test(t)) return 'time';
  if (/\b(zl\b|cena|kwota|wartosc|koszt|netto|brutto|suma|razem|oplata|naleznosc|wynagrodzenie|przychod|wydatek)/.test(t)) return 'money';
  if (/\b(data|termin|dnia)/.test(t)) return 'date';
  if (/(vat|rabat|procent)/.test(t)) return 'percent';
  if (/\b(ilosc|szt|liczba|stan|godz|km|waga)/.test(t)) return 'num';
  return 'text';
};
/** Preserve identifiers and unrecognized data as text. Never interpret a generated string as a formula. */
export function tableValue(value: string | number, kind: Kind): string | number {
  if (typeof value !== 'string' || kind === 'text') return value;
  let text = value.trim();
  if (kind === 'date' || kind === 'time') {
    const cell = parseInput(text);
    const fmt = cell?.s?.fmt;
    return typeof cell?.v === 'number' && fmt && (kind === 'date' ? fmt === 'dd.mm.yyyy' : fmt === 'hh:mm')
      ? cell.v : value;
  }
  if (kind === 'money') text = text.replace(/^(?:PLN|zł)\s*|\s*(?:PLN|zł)$/gi,'');
  if (/^[+-]?\d{1,3}(?:[ \u00a0\u202f]\d{3})+(?:[,.]\d+)?%?$/.test(text)) text = text.replace(/[ \u00a0\u202f]/g,'');
  if (kind === 'percent') text = text.replace(/\s+%$/,'%');
  if (!/^[+-]?(?:\d+(?:[.,]\d+)?|[.,]\d+)%?$/.test(text) ||
      (text.endsWith('%') && kind !== 'percent') || /^[+-]?\d{16,}/.test(text)) return value;
  const parsed = parseInput(text)?.v;
  return typeof parsed === 'number' && Number.isFinite(parsed) ? parsed : value;
}

const PRESETS: { id: string; label: string; keys: string; cols: string }[] = [
  { id: 'own', label: 'Własna tabela (podam kolumny)', keys: 'wlasna inna wlasne', cols: '' },
  { id: 'clients', label: 'Lista klientów', keys: 'klient klienci kontrahent', cols: 'Imię i nazwisko, Telefon, E-mail, Adres, Uwagi' },
  { id: 'invoice', label: 'Faktura (sprzedawca, nabywca, VAT według stawek)', keys: 'faktura rachunek', cols: '' },
  { id: 'quote', label: 'Kosztorys / oferta', keys: 'kosztorys oferta wycena', cols: 'Lp., Nazwa, Ilość, Cena netto, Wartość netto, VAT, Kwota VAT, Wartość brutto' },
  { id: 'budget', label: 'Budżet domowy', keys: 'budzet wydatki domowy domowy', cols: 'Data, Kategoria, Opis, Wydatek, Przychód' },
  { id: 'schedule', label: 'Harmonogram', keys: 'harmonogram plan grafik terminarz', cols: 'Data, Godzina, Zadanie, Osoba, Status' },
  { id: 'tasks', label: 'Lista zadań', keys: 'zadania zadan lista todo', cols: 'Zadanie, Termin, Osoba, Priorytet, Status' },
  { id: 'stock', label: 'Magazyn / stany', keys: 'magazyn stan towar produkty', cols: 'Kod, Nazwa, Ilość, Cena zakupu, Cena sprzedaży' },
  { id: 'repair', label: 'Zlecenia serwisowe', keys: 'serwis naprawa zlecenie zlecenia sprzet', cols: 'Nr zlecenia, Data przyjęcia, Klient, Telefon, Sprzęt, Usterka, Koszt, Status' },
  { id: 'ai', label: 'Opiszę własnymi słowami (asystent AI)', keys: 'opis asystent ai', cols: '' },
];
const SELLER_KEY = 'obp.invoice.seller', SELLER = [['i-sn', 'name'], ['i-sa', 'address'], ['i-st', 'nip'], ['i-sk', 'account']] as const;
/** Nazwy gotowych kolumn w języku programu; rodzaj danych rozpoznajemy po polskim pierwowzorze. */
const presetCols = (cols: string) => cols.split(', ').map((c) => T(c)).join(', ');
const polishName = (name: string) => PRESETS.flatMap((p) => p.cols.split(', ')).find((c) => c && T(c).toLowerCase() === name.trim().toLowerCase()) ?? name;
/** Klucz porównania nazw; norm() usuwa litery spoza alfabetu łacińskiego. */
const nameKey = (t: string) => /[^\u0000-\u024f]/.test(t) ? t.trim().toLowerCase() : norm(t);
const HEADERS: [string, string][] = [['#2b6cb0', 'Niebieski'], ['#2f855a', 'Zielony'], ['#4a5568', 'Szary'], ['#c05621', 'Pomarańczowy'], ['#6b46c1', 'Fioletowy']];

export function openTableWizard(root: HTMLElement, apply: (s: TableSpec) => void) {
  const bg = document.createElement('div'); bg.className = 'modal-bg';
  bg.innerHTML = `<form class="modal wide wiz"><h3>📋 Kreator tabeli <span class="wiz-step"></span></h3>
    <div class="wiz-voice"><button type="button" class="btn" data-x="voice">🎙 Kreator głosowy</button><span class="wiz-vstat"></span></div>
    <section data-s="1"><p class="wiz-q">Jaką tabelę chcesz stworzyć?</p>
      <div class="wiz-f"><select id="t-pre">${PRESETS.map((p) => `<option value="${p.id}">${esc(p.label)}</option>`).join('')}</select></div>
      <p class="wiz-q">Tytuł tabeli <small>(opcjonalnie)</small></p><div class="wiz-f"><input id="t-title" placeholder="np. Klienci 2026"></div>
      <p class="wiz-q">Opis dla asystenta <small>(tylko przy „Opiszę własnymi słowami”)</small></p><div class="wiz-f"><textarea id="t-desc" rows="3" placeholder="Np. rejestr przyjętych laptopów z datą, klientem, usterką, kosztem naprawy i statusem"></textarea></div></section>
    <section data-s="2" hidden><div id="t-inv" hidden>
      <p class="wiz-note">W Polsce faktury dla firm wystawia się w KSeF. Ten wzór służy do faktur dla osób prywatnych, do wydruku i do rozliczeń. Przy stawce „zw.” wpisz w uwagach podstawę zwolnienia.</p>
      <label>Numer faktury<input id="i-no"></label>
      <p class="wiz-q">Sprzedawca <small>(zapamiętam na tym urządzeniu)</small></p>
      <label>Nazwa<input id="i-sn" autocomplete="off"></label><label>Adres<input id="i-sa" autocomplete="off"></label>
      <label>NIP<input id="i-st" autocomplete="off"></label><label>Numer konta<input id="i-sk" autocomplete="off"></label>
      <p class="wiz-q">Nabywca <small>(możesz uzupełnić później)</small></p>
      <label>Nazwa lub imię i nazwisko<input id="i-bn" autocomplete="off"></label><label>Adres<input id="i-ba" autocomplete="off"></label><label>NIP<input id="i-bt" autocomplete="off"></label></div>
      <div id="t-tab"><p class="wiz-q">Kolumny <small>(oddzielone przecinkami; typ — waluta, data, liczba, procent — dobiorę po nazwie)</small></p>
      <div class="wiz-f"><textarea id="t-cols" rows="3"></textarea></div></div>
      <p class="wiz-q">Ile pustych wierszy do wypełnienia?</p><div class="wiz-f"><input id="t-rows" type="number" min="0" max="500" value="20"></div>
      <div id="t-sums"><p class="wiz-q">Kolumny z sumą na dole <small>(nazwy po przecinku, puste = automatycznie kwoty)</small></p><div class="wiz-f"><input id="t-sum" placeholder="np. Wartość brutto"></div></div></section>
    <section data-s="3" hidden><p class="wiz-q">Kolor nagłówka</p><div class="wiz-f"><select id="t-hd">${HEADERS.map(([v, l]) => `<option value="${v}">${l}</option>`).join('')}</select></div>
      <div id="t-look"><p class="wiz-q">Obramowanie komórek</p><div class="wiz-f"><select id="t-bd"><option value="y">Tak</option><option value="n">Nie</option></select></div>
      <p class="wiz-note">Nagłówek zostanie pogrubiony i zamrożony, kolumny dopasowane, a kwoty sformatowane jako waluta.</p></div></section>
    <div class="row"><button type="button" class="btn" data-x="cancel">Anuluj</button><span class="spacer"></span><button type="button" class="btn" data-x="back" hidden>← Wstecz</button><button type="button" class="btn primary" data-x="next">Dalej →</button><button type="button" class="btn primary" data-x="go" hidden>Utwórz tabelę</button></div></form>`;
  root.appendChild(bg);
  const g = <T extends HTMLElement>(id: string) => bg.querySelector<T>('#' + id)!;
  const btn = (x: string) => bg.querySelector<HTMLButtonElement>(`[data-x=${x}]`)!;
  const generation = wizardRequest(bg, btn('go'), 'Tworzę…');
  let step = 1; const N = 3;
  const show = () => {
    bg.querySelectorAll<HTMLElement>('section').forEach((s) => { s.hidden = Number(s.dataset.s) !== step; });
    bg.querySelector('.wiz-step')!.textContent = `(krok ${step} z ${N})`;
    btn('back').hidden = step === 1; btn('next').hidden = step === N; btn('go').hidden = step !== N;
  };
  const prefill = () => { const p = PRESETS.find((x) => x.id === g<HTMLSelectElement>('t-pre').value)!; if (p.cols) g<HTMLTextAreaElement>('t-cols').value = presetCols(p.cols);
    const inv = p.id === 'invoice', rows = g<HTMLInputElement>('t-rows');
    g('t-inv').hidden = !inv; for (const id of ['t-tab', 't-sums', 't-look']) g(id).hidden = inv;
    if (inv && rows.value === '20') rows.value = '8'; else if (!inv && rows.value === '8') rows.value = '20';
  };
  const text = (id: string) => g<HTMLInputElement>(id).value.trim();
  g<HTMLInputElement>('i-no').value = `1/${new Date().getFullYear()}`;
  try { const s = JSON.parse(localStorage.getItem(SELLER_KEY) ?? '{}'); SELLER.forEach(([id, k]) => { if (typeof s?.[k] === 'string') g<HTMLInputElement>(id).value = s[k]; }); } catch { /* bez zapamiętanych danych */ }
  g('t-pre').addEventListener('change', prefill); prefill();
  const close = () => { window.removeEventListener('paker:leave', close); generation.cancel(); stopVoice(); bg.remove(); };
  bg.addEventListener('submit', (e) => e.preventDefault());

  const colsFromText = (t: string): ColSpec[] => t.split(/[,;\n]/).map((x) => x.trim()).filter(Boolean).map((name) => ({ name, kind: guessKind(polishName(name)) }));
  async function build(signal?: AbortSignal): Promise<TableSpec | null> {
    const pre = g<HTMLSelectElement>('t-pre').value; const header = g<HTMLSelectElement>('t-hd').value; const borders = g<HTMLSelectElement>('t-bd').value === 'y';
    const rawRows = g<HTMLInputElement>('t-rows').value.trim();
    const emptyRows = Number(rawRows);
    if (!rawRows || !Number.isInteger(emptyRows) || emptyRows < 0 || emptyRows > 500) {
      toast(root, 'Podaj całkowitą liczbę pustych wierszy od 0 do 500.'); return null;
    }
    if (pre === 'invoice') {
      if (!emptyRows) { toast(root, 'Faktura musi mieć co najmniej jedną pozycję.'); return null; }
      const seller = { name: text('i-sn'), address: text('i-sa'), nip: text('i-st'), account: text('i-sk') };
      try { if (Object.values(seller).some(Boolean)) localStorage.setItem(SELLER_KEY, JSON.stringify(seller)); else localStorage.removeItem(SELLER_KEY); } catch { /* bez zapamiętania */ }
      const number = text('i-no');
      return { title: `${T('Faktura nr')} ${number}`.trim(), cols: [], rows: [], emptyRows, header, borders: true,
        invoice: { number, seller, buyer: { name: text('i-bn'), address: text('i-ba'), nip: text('i-bt') } } };
    }
    let spec: TableSpec = { title: g<HTMLInputElement>('t-title').value.trim(), cols: colsFromText(g<HTMLTextAreaElement>('t-cols').value), rows: [], emptyRows, header, borders };
    const sumNames = g<HTMLInputElement>('t-sum').value.split(',').map((x) => nameKey(x)).filter(Boolean);
    if (pre === 'ai') {
      const s = loadAiSettings();
      if (!s.consent || (!s.key && s.provider !== 'openai')) { toast(root, 'Najpierw skonfiguruj Asystenta AI (✨ Asystent → ⚙) albo wybierz gotowy rodzaj tabeli.'); return null; }
      const out = await ask(s, 'Projektujesz tabele do arkusza kalkulacyjnego. Zwróć WYŁĄCZNIE JSON (bez komentarzy i bez bloku kodu): {"title":"","columns":[{"name":"","kind":"text|num|money|date|time|percent","sum":false}],"rows":[["..."]]}. Kolumny po polsku, 3–10 sztuk, sensowne dla opisu. "rows" tylko jeśli użytkownik podał konkretne dane (liczby jako liczby, daty jako tekst dd.mm.rrrr, godziny jako hh:mm, procenty jako ułamki np. 0.23 dla 23%), inaczej []. Nie wymyślaj danych.', [{ role: 'user', text: g<HTMLTextAreaElement>('t-desc').value || 'tabela ogólna' }], signal);
      const j = wizardJson(out) as { title?: string; columns?: ColSpec[]; rows?: (string | number)[][] };
      if (!Array.isArray(j?.columns) || !j.columns.length ||
          j.columns.some(c => typeof c?.name !== 'string' || !c.name.trim())) {
        throw new Error('Asystent nie podał prawidłowych nazw kolumn.');
      }
      const cols = j.columns.map(c => ({
        name: c.name.trim(),
        kind: (['text', 'num', 'money', 'date', 'time', 'percent'] as Kind[]).includes(c.kind) ? c.kind : guessKind(c.name),
        sum: c.sum === true || String(c.sum).toLowerCase() === 'true',
      }));
      const rows = j.rows ?? [];
      if (!Array.isArray(rows) || rows.some(row => !Array.isArray(row) || row.length > cols.length ||
          row.some(value => value != null && typeof value !== 'string' && !Number.isFinite(value)))) {
        throw new Error('Dane asystenta nie pasują do kolumn tabeli. Spróbuj ponownie.');
      }
      if (cols.length > MAX_COLS || (rows.length + emptyRows + 3) * cols.length > 1000000) {
        throw new Error('Zbyt duża tabela. Poproś o mniej kolumn lub wierszy.');
      }
      spec = { ...spec, title: spec.title || (typeof j.title === 'string' ? j.title : ''), cols,
        rows: rows.map(row => cols.map((_,i) => row[i] ?? '')) };
    }
    if (!spec.cols.length) { toast(root, 'Podaj przynajmniej jedną kolumnę.'); return null; }
    if (sumNames.length) {
      const names = spec.cols.map(c => nameKey(c.name));
      const exact = new Set(names);
      spec.cols.forEach((c,i) => {
        c.sum = sumNames.some(n => exact.has(n) ? names[i] === n : names[i].includes(n));
      });
    } else if (pre !== 'ai') {
      for (const c of spec.cols) c.sum = c.kind === 'money' && !/^(cena|stawka)/.test(norm(polishName(c.name)));
    }
    const height = spec.rows.length + emptyRows;
    const total = height && spec.cols.some(c => c.sum) ? 1 : 0;
    if (spec.cols.length > MAX_COLS || height + (spec.title ? 3 : 1) + total > MAX_ROWS) {
      toast(root, 'Tabela wykracza poza granice arkusza. Zmniejsz liczbę kolumn lub wierszy.');
      return null;
    }
    if (pre !== 'ai' && emptyRows) {
      const names = spec.cols.map((c) => polishName(c.name));
      spec.calc = calcColumns(names);
      const category = names.indexOf('Kategoria'), expense = names.indexOf('Wydatek'), income = names.indexOf('Przychód');
      if (pre === 'budget' && category >= 0 && expense >= 0 && income >= 0 && spec.cols.length + 4 <= MAX_COLS) spec.budget = { category, expense, income };
    }
    return spec;
  }
  function go() {
    return generation.run(build, spec => { close(); apply(spec); }, message => toast(root,message));
  }
  btn('cancel').addEventListener('click', close);
  btn('next').addEventListener('click', () => { step = Math.min(N, step + 1); show(); });
  btn('back').addEventListener('click', () => { step = Math.max(1, step - 1); show(); });
  btn('go').addEventListener('click', () => void go());

  // mikrofony przy polach
  function fillSpoken(id: string, said: string) {
    if (id === 't-pre') { const v = pickBest(said, PRESETS.map((p) => ({ value: p.id, keys: p.label + ' ' + p.keys }))) ?? 'ai'; g<HTMLSelectElement>('t-pre').value = v; g('t-pre').dispatchEvent(new Event('change')); if (v === 'ai') g<HTMLTextAreaElement>('t-desc').value = said; return; }
    if (id === 't-cols') {
      const el = g<HTMLTextAreaElement>(id);
      const names = said.replace(/\s+i\s+/gi, (match, offset) => {
        const before = norm(said.slice(0,offset)), after = norm(said.slice(offset + match.length));
        return /\bimie$/.test(before) && /^nazwisko\b/.test(after) ? match : ', ';
      });
      el.value = (el.value.trim() ? el.value.trim() + ', ' : '') + names;
      return;
    }
    const el = g<HTMLInputElement & HTMLTextAreaElement>(id);
    el.value = (el.value && el.tagName === 'TEXTAREA' ? el.value + ' ' : '') + said;
  }
  for (const id of ['t-pre', 't-title', 't-desc', 't-cols', 't-rows', 't-sum']) {
    const el = g(id); const w = el.parentElement!;
    const mb = document.createElement('button'); mb.type = 'button'; mb.className = 'wiz-mic'; mb.textContent = '🎤'; mb.title = 'Powiedz zamiast pisać';
    if (!speechInSupported()) { mb.disabled = true; mb.title = 'Rozpoznawanie mowy niedostępne w tej przeglądarce'; }
    mb.addEventListener('click', () => void micFor(id, mb)); w.appendChild(mb);
  }

  // kreator głosowy
  const preset = g<HTMLSelectElement>('t-pre');
  const columns = g<HTMLTextAreaElement>('t-cols');
  const { stop: stopVoice, single: micFor } = guidedVoice(root, bg, [
    { id:'t-pre', prompt() {
      step = 1; show();
      return 'Jaką tabelę chcesz stworzyć? Na przykład lista klientów, kosztorys, budżet domowy, harmonogram, zlecenia serwisowe, albo opisz własnymi słowami.';
    }, accept(first) {
      if (!first.trim()) return;
      const pre = pickBest(first, PRESETS.filter(p => p.id !== 'own' && p.id !== 'ai').map(p => ({ value:p.id, keys:p.label + ' ' + p.keys })));
      preset.value = pre ?? 'own';
      if (pre) prefill();
      else columns.value = '';
    }},
    { id:'t-cols', separator:', ', words:'dalej|koniec', prompt() {
      step = 2; show();
      return preset.value === 'invoice' ? 'Układ faktury jest gotowy. Dane sprzedawcy i nabywcy wpiszesz ręcznie. Powiedz: dalej.' : preset.value === 'own' ? 'Wymieniaj nazwy kolumn, a na koniec powiedz: dalej.'
        : 'Czy dodać jakieś kolumny do gotowego zestawu? Wymień je, albo powiedz samo: dalej.';
    }, accept(names) {
      if (preset.value === 'invoice') return;
      if (preset.value === 'own') {
        if (!names && !columns.value.trim()) { toast(root,'Nie podano kolumn.'); return false; }
        if (names) { columns.value = ''; fillSpoken('t-cols', names.replace(/[.!?](?=,|$)/g,'')); }
      } else if (names && !/^nie\b/.test(norm(names))) fillSpoken('t-cols', names);
    }},
    { id:'t-rows', prompt:()=> 'Ile pustych wierszy przygotować?', accept(rows) { if (rows) fillSpoken('t-rows',rows); }},
    { id:'t-title', prompt:()=> 'Jaki tytuł nadać tabeli? Możesz powiedzieć: bez tytułu.', accept(title) {
      if (title) g<HTMLInputElement>('t-title').value = /^(bez tytulu|nie)$/.test(norm(title)) ? '' : title.replace(/[.!?]$/, '');
    }}
  ], fillSpoken, async alive => {
    step = 3; show();
    await speak('Tworzę tabelę.');
    if (alive()) await go();
  });
  window.addEventListener('paker:leave', close, { once: true });
  show();
}
