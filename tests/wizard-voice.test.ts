import { afterEach, expect, it, vi } from 'vitest';
import { Editor } from '@tiptap/core';
import { createExtensions } from '../src/writer/extensions';
import { openWizard } from '../src/writer/wizard';
import { parseSpokenDate } from '../src/speech';

let editor: Editor;
function start(words: string[], content = '<p></p>', confidence: number[] = []) {
  vi.stubGlobal('SpeechRecognition', class {
    onresult!: (e: unknown) => void;
    onend!: () => void;
    start() {
      queueMicrotask(() => {
        this.onresult({ results: [[{ transcript: words.shift() ?? '', confidence: confidence.shift() }]] });
        this.onend();
      });
    }
    abort() { this.onend(); }
  });
  const root = document.body.appendChild(document.createElement('div'));
  editor = new Editor({ extensions: createExtensions(), content });
  openWizard(root, editor);
  const voice = root.querySelector<HTMLButtonElement>('[data-x=voice]')!;
  voice.click();
  return voice;
}
afterEach(() => {
  editor?.destroy();
  document.body.replaceChildren();
  vi.unstubAllGlobals();
});

it('rozpoznaje polskie daty, granice roku i odrzuca błędne dni', () => {
  const now = new Date(2026, 11, 31);
  expect(parseSpokenDate('jutro', now)).toBe('2027-01-01');
  expect(parseSpokenDate('dwudziestego trzeciego marca', now)).toBe('2027-03-23');
  expect(parseSpokenDate('29.02.2028')).toBe('2028-02-29');
  expect(parseSpokenDate('29 lutego 2027')).toBeNull();
  expect(parseSpokenDate('31 kwietnia')).toBeNull();
});

it('rozumie daty z liczebnikami głównymi i nazwą miesiąca w mianowniku', () => {
  expect(parseSpokenDate('dwadzieścia trzy marzec dwa tysiące dwadzieścia siedem')).toBe('2027-03-23');
  expect(parseSpokenDate('pięć października dwa tysiące trzydziestego drugiego roku')).toBe('2032-10-05');
  expect(parseSpokenDate('trzydzieści jeden kwiecień 2028')).toBeNull();
  expect(parseSpokenDate('dwadzieścia dwanaście maja 2027')).toBeNull();
  expect(parseSpokenDate('dwadzieścia trzeciego marca 2027')).toBeNull();
});

it('tworzy list po poprawkach i potwierdzeniu', async () => {
  start(['list dalej', 'Jan dalej', 'wstecz', 'Anna dalej', 'swobodny dalej',
    'powtórz pytanie', 'Kraków dalej', '31 lutego dalej', 'pierwszego maja dwa tysiące dwadzieścia siedem dalej',
    'Adam nowa linia Rynek 1 dalej', 'stara treść dalej', 'skan przecinek zdjęcie dalej',
    'popraw treść', 'dziękuję przecinek Aniu kropka dalej', 'utwórz z szablonu']);
  await vi.waitFor(() => expect(document.querySelector('.wiz')).toBeNull());
  const text = editor.getText();
  expect(text).toContain('Anna');
  expect(text).toContain('Dziękuję, Aniu.');
  expect(text).toContain('1 maja 2027');
  expect(text).not.toMatch(/Jan|stara treść|nowa linia/);
  expect(editor.getHTML().match(/<li[ >]/g)).toHaveLength(2);
});

it('cisza po ostatnim pytaniu nie tworzy dokumentu', async () => {
  const voice = start(Array(8).fill('dalej'));
  await vi.waitFor(() => expect(voice.textContent).toContain('Kreator'));
  expect(document.querySelector('.wiz-step')?.textContent).toContain('4 z 4');
  expect(editor.isEmpty).toBe(true);
});

it('zatrzymanie ignoruje spóźnioną odpowiedź', async () => {
  const voice = start(['reklamacja dalej']);
  await Promise.resolve();
  await Promise.resolve();
  voice.click();
  await new Promise(resolve => setTimeout(resolve, 10));
  expect(document.querySelector<HTMLSelectElement>('#w-type')?.value).toBe('list');
  expect(editor.isEmpty).toBe(true);
});

it('wznawia dyktowanie po ciszy, pozwala cofnąć fragment i odsłuchać dane', async () => {
  const words = [...Array(6).fill('dalej'), 'Proszę o pomoc', '', '', '', ''];
  const voice = start(words);
  await vi.waitFor(() => expect(document.querySelector('.wiz-vstat')?.textContent).toContain('Wstrzymano'));
  words.push('błędny fragment', 'cofnij fragment', 'odczytaj odpowiedź', 'znak zapytania nowy akapit Dziękuję wykrzyknik dalej',
    'pomiń', 'odczytaj dane', 'utwórz z szablonu');
  voice.click();
  await vi.waitFor(() => expect(editor.getText()).toContain('Proszę o pomoc?'));
  expect(editor.getText()).toContain('Dziękuję!');
  expect(editor.getText()).not.toContain('błędny');
  expect(words).toHaveLength(0);
});

it('powtórzenie pytania nie kasuje rozpoczętej odpowiedzi', async () => {
  start(['dalej', 'Urząd', 'powtórz pytanie', 'Miasta dalej', 'zatrzymaj']);
  await vi.waitFor(() => expect(document.querySelector<HTMLInputElement>('#w-to')?.value).toBe('Urząd Miasta'));
});

it.each([
  ['wypowiedzenie umowy najmu', 'wypowiedzenie'],
  ['wypowiedzenie umowy o pracę', 'rezygnacja'],
  ['Chcę zareklamować zakup samochodu', 'reklamacja'],
  ['Przygotuj pełnomocnictwo do sprzedaży samochodu', 'pelnomocnictwo'],
  ['Chcę rozwiązać umowę najmu mieszkania', 'wypowiedzenie'],
  ['Chcę zrezygnować z pracy', 'rezygnacja'],
  ['Zamierzam wynająć lokal', 'umowa-najmu'],
  ['Chcę sprzedać auto', 'umowa-auto'],
  ['umowa zlecenia', 'umowa-zlecenie'],
  ['odwołanie od decyzji do sądu', 'odwolanie-sad'],
])('rozpoznaje rodzaj pisma %s', async (type, id) => {
  start([type + ' dalej', 'zatrzymaj']);
  await vi.waitFor(() => expect(document.querySelector<HTMLSelectElement>('#w-type')?.value).toBe(id));
});

it('poprawia dane bez opuszczania podsumowania i nie nadpisuje daty błędną wartością', async () => {
  start(['umowa dalej', 'list dalej', 'Jan dalej', ...Array(6).fill('dalej'),
    'zmień adresata na Łódź', 'popraw datę na 9 marca 2028', 'popraw datę na 31 lutego',
    'popraw treść na Proszę o odpowiedź kropka', 'utwórz z szablonu']);
  await vi.waitFor(() => expect(editor.getText()).toContain('Łódź'));
  expect(editor.getText()).toContain('9 marca 2028');
  expect(editor.getText()).toContain('Proszę o odpowiedź.');
  expect(editor.getText()).not.toContain('Jan');
  expect(editor.getText()).not.toContain('Sprzedający');
});

it('przechodzi z listu do dyktowania podpisu i czeka na polecenie wstawienia', async () => {
  start(['list dalej', 'pomiń', 'swobodny dalej', 'Lublin dalej', 'dzisiaj dalej', 'Anna dalej',
    'Pozdrawiam dalej', 'pomiń', 'utwórz z szablonu i wypełnij pola',
    'Jan dalej', 'wstecz', 'Anna Nowak dalej', 'wstaw pola']);
  await vi.waitFor(() => expect(editor.getText()).toContain('Anna Nowak'));
  expect(editor.getText()).not.toContain('[wpisz');
  expect(document.querySelector('.fillfields')).toBeNull();
});

it('pozostawia podyktowany podpis do weryfikacji po ciszy', async () => {
  start(['list dalej', 'pomiń', 'swobodny dalej', 'Gdańsk dalej', 'dzisiaj dalej', 'Adam dalej',
    'Pozdrawiam dalej', 'pomiń', 'utwórz z szablonu i wypełnij pola', 'Adam Lis dalej']);
  await vi.waitFor(() => expect(document.querySelector<HTMLInputElement>('.fillfields input')?.value).toBe('Adam Lis'));
  expect(editor.getText()).toContain('[wpisz: podpis');
  expect(editor.getText()).not.toContain('Adam Lis');
});

it('odczytuje pola i poprawia wskazany numer bez ponownego przejścia przez wszystkie pytania', async () => {
  const spoken: string[] = [];
  vi.stubGlobal('SpeechSynthesisUtterance', class { constructor(public text: string) {} });
  vi.stubGlobal('speechSynthesis', {
    cancel() {}, getVoices: () => [],
    speak(u: SpeechSynthesisUtterance) { spoken.push(u.text); u.onend?.call(u, {} as SpeechSynthesisEvent); },
  });
  const words = ['list dalej', 'pomiń', 'swobodny dalej', 'pomiń', 'dzisiaj dalej', 'Adam dalej',
    'Pozdrawiam dalej', 'pomiń', 'utwórz z szablonu i wypełnij pola',
    'Poznań dalej', 'Jan', 'odczytaj pole numer jeden', 'zmień pole 1 na Gdańsk', 'Lis dalej', 'odczytaj pole 2', 'odczytaj pola', 'popraw pole numer 99 na Błąd',
    'popraw pole numer jeden', 'Łódź dalej', 'zmień pole 2 na Adam Lis', 'wstaw pola'];
  start(words);
  await vi.waitFor(() => expect(editor.getText()).toContain('Adam Lis'));
  expect(editor.getText()).toContain('Łódź');
  expect(editor.getText()).not.toMatch(/Jan|Gdańsk|Błąd/);
  expect(spoken.some(t => t.includes('Pole 1.') && t.includes('Poznań'))).toBe(true);
  expect(spoken.filter(t => t.includes('Pole 2.') && t.includes('Jan Lis'))).toHaveLength(2);
  expect(spoken.some(t => t.includes('Pole 1.') && t.includes('Gdańsk'))).toBe(true);
  expect(spoken.some(t => t.includes('Pole 2.') && t.includes('Jan'))).toBe(true);
  expect(words).toHaveLength(0);
});

it('wyczyszczenie odpowiedzi pozostawia znacznik do późniejszego uzupełnienia', async () => {
  start(['list dalej', 'pomiń', 'swobodny dalej', 'Lublin dalej', 'dzisiaj dalej', 'Anna dalej',
    'Pozdrawiam dalej', 'pomiń', 'utwórz z szablonu i wypełnij pola',
    'Jan dalej', 'wyczyść pole 1', 'wstaw pola']);
  await vi.waitFor(() => expect(document.querySelector('.wiz, .fillfields')).toBeNull());
  expect(editor.getText()).toContain('[wpisz: podpis');
  expect(editor.getText()).not.toContain('Jan');
});

it('rozpoznaje cały rok wypowiedziany po polsku i daty ISO', () => {
  expect(parseSpokenDate('dnia dwudziestego dziewiątego lutego dwa tysiące dwudziestego ósmego roku')).toBe('2028-02-29');
  expect(parseSpokenDate('trzydziesty pierwszy grudnia dwa tysiące trzydziesty drugi rok')).toBe('2032-12-31');
  expect(parseSpokenDate('trzeciego maja dwa tysiące trzeciego')).toBe('2003-05-03');
  expect(parseSpokenDate('drugiego marca dwutysięcznego roku')).toBe('2000-03-02');
  expect(parseSpokenDate('2028-02-29')).toBe('2028-02-29');
  expect(parseSpokenDate('29 lutego dwa tysiące dwudziestego siódmego')).toBeNull();
  expect(parseSpokenDate('1 marca dwa tysiące dwudziestego jedenastego')).toBeNull();
});

it('ręczna korekta po pauzie usuwa tylko szkic edytowanego pola', async () => {
  const words = ['list dalej', 'stary adresat', 'zatrzymaj'];
  const voice = start(words);
  await vi.waitFor(() => expect(document.querySelector('.wiz-vstat')?.textContent).toContain('Wstrzymano'));
  const input = document.querySelector<HTMLInputElement>('#w-to')!;
  input.value = 'Nowy adresat';
  input.dispatchEvent(new Event('input', { bubbles: true }));
  words.push('dalej', 'zatrzymaj');
  voice.click();
  await vi.waitFor(() => expect(words).toHaveLength(0));
  expect(input.value).toBe('Nowy adresat');
});

it('Alt+M zaczyna od wskazanego pola i nie przywraca ręcznie zastąpionego szkicu', async () => {
  const words = ['list dalej', 'pomiń', 'swobodny dalej', 'pomiń', 'dzisiaj dalej', 'Anna dalej',
    'Pozdrawiam dalej', 'pomiń', 'utwórz z szablonu i wypełnij pola', 'Kraków', 'zatrzymaj'];
  start(words);
  await vi.waitFor(() => expect(document.querySelector('.fillfields .wiz-note')?.textContent).toContain('Alt+M'));
  const [place, sign] = document.querySelectorAll<HTMLInputElement>('.fillfields input');
  place.value = 'Łódź';
  place.dispatchEvent(new Event('input', { bubbles: true }));
  // A background Electron window may deliver the key without a focusin event.
  words.push('Anna Kowalska dalej', 'wstecz', 'wstecz', 'dalej', 'dalej', 'wstaw pola');
  sign.dispatchEvent(new KeyboardEvent('keydown', { code: 'KeyM', altKey: true, bubbles: true }));
  await vi.waitFor(() => expect(editor.getText()).toContain('Anna Kowalska'));
  expect(editor.getText()).toContain('Łódź');
  expect(editor.getText()).not.toContain('Kraków');
});

it('wstawia wielowierszowe dane kontaktowe nadawcy do listu', async () => {
  start(['list dalej', 'pomiń', 'swobodny dalej', 'Łódź dalej', 'dzisiaj dalej',
    'Jan Nowak nowa linia telefon plus 48 501 002 003 nowa linia email Jan kropka Nowak małpa example kropka org dalej',
    'Pozdrawiam dalej', 'pomiń', 'utwórz z szablonu']);
  await vi.waitFor(() => expect(editor.getText()).toContain('Jan.Nowak@example.org'));
  expect(editor.getText()).toContain('telefon: +48501002003');
  expect(editor.getText()).toContain('Jan Nowak');
});

it('przy dopisywaniu listu głos wypełnia tylko nowe pola', async () => {
  start(['list dalej', 'pomiń', 'swobodny dalej', 'Gdańsk dalej', 'dzisiaj dalej', 'Jan dalej',
    'Pozdrawiam dalej', 'pomiń', 'utwórz z szablonu i wypełnij pola', 'Jan Nowak dalej', 'wstaw pola'],
    '<p>Poprzednie pismo [wpisz: podpis (imię i nazwisko)]</p>');
  await vi.waitFor(() => expect(editor.getText()).toContain('Jan Nowak'));
  expect(editor.getText()).toContain('Poprzednie pismo [wpisz: podpis (imię i nazwisko)]');
  expect(document.querySelector('.fillfields')).toBeNull();
});

it.each([
  ['umowa sprzedaży samochodu', 'Sprzedający', 'Kupujący'],
  ['umowa najmu', 'Wynajmujący', 'Najemca'],
  ['umowa zlecenia', 'Zleceniodawca', 'Zleceniobiorca'],
])('umieszcza dane obu stron tylko raz w szablonie %s', async (kind, first, second) => {
  start([kind + ' dalej', 'Jan Nowak dalej', 'formalny dalej', 'Kielce dalej', 'dzisiaj dalej',
    'Anna Lis nowa linia Rynek 1 dalej', 'pomiń', 'pomiń', 'utwórz z szablonu']);
  await vi.waitFor(() => expect(document.querySelector('.wiz')).toBeNull());
  const text = editor.getText();
  for (const value of ['Anna Lis', 'Rynek 1', 'Kielce', 'Jan Nowak']) expect(text.split(value)).toHaveLength(2);
  expect(text.indexOf('Anna Lis')).toBeLessThan(text.indexOf('Jan Nowak'));
  expect(text).toContain(first);
  expect(text).toContain(second);
  expect(text).not.toContain('adres adresata');
});

it('odrzuca niepewne dane i nie wykonuje niepewnego polecenia utworzenia', async () => {
  const words = ['list dalej', 'Błędny adresat dalej', 'Anna Nowak dalej', ...Array(6).fill('dalej'), 'utwórz z szablonu', 'zatrzymaj'];
  start(words, '<p></p>', [0.98, 0.21, 0.95, ...Array(6).fill(0), 0.33, 0.98]);
  await vi.waitFor(() => expect(words).toHaveLength(0));
  expect(editor.isEmpty).toBe(true);
  expect(document.querySelector<HTMLInputElement>('#w-to')?.value).toBe('Anna Nowak');
});

it('rozdziela dane stron, pojazdu i podpisów po poprawieniu błędnej transkrypcji', async () => {
  start(['umowa sprzedaży samochodu dalej', 'To wszystkie te naprawdę dalej', 'Jan Nowak dalej',
    'formalny dalej', 'Włóż to, by.. dalej', 'Kielce dalej', '15 grudnia 2026 dalej',
    'Anna Lis nowa linia Rynek 1 dalej', 'pomiń', 'pomiń', 'utwórz z szablonu']);
  await vi.waitFor(() => expect(document.querySelector('.fillfields')).toBeTruthy());
  const host = document.createElement('div');
  host.innerHTML = editor.getHTML();
  const tables = host.querySelectorAll('table');
  expect(tables).toHaveLength(3);
  expect(tables[0].rows[1].cells[0].textContent).toBe('Anna Lis');
  expect(tables[0].rows[1].cells[1].textContent).toBe('Jan Nowak');
  expect(tables[1].rows[3].cells[0].textContent).toBe('VIN');
  expect(tables[2].rows[0].cells).toHaveLength(2);
  expect(editor.getText()).not.toMatch(/Włóż to|To wszystkie/);
  const fields = document.querySelectorAll<HTMLInputElement>('.fillfields input[placeholder=PESEL]');
  expect(Array.from(fields, input => input.dataset.prompt)).toEqual(['Sprzedający — PESEL', 'Kupujący — PESEL']);
});

it('po prośbie o wynajem auta ponownie pyta o dokument zamiast wybierać najem mieszkania', async () => {
  start(['umowa wynajmu samochodu dalej', 'reklamacja dalej', 'zatrzymaj']);
  await vi.waitFor(() => expect(document.querySelector<HTMLSelectElement>('#w-type')?.value).toBe('reklamacja'));
  expect(editor.isEmpty).toBe(true);
});

it.each(['umowa sprzedaży auta', 'umowa najmu', 'umowa zlecenia'])('rozdziela adresy obu stron w szablonie %s', async kind => {
  start([kind + ' dalej', 'Jan Nowak nowa linia Polna 4 nowa linia Opole dalej',
    'formalny dalej', 'Kielce dalej', 'dzisiaj dalej', 'Anna Lis nowa linia Rynek 1 nowa linia Kielce dalej',
    'pomiń', 'pomiń', 'utwórz z szablonu']);
  await vi.waitFor(() => expect(document.querySelector('.wiz')).toBeNull());
  const host = document.createElement('div');
  host.innerHTML = editor.getHTML();
  const rows = host.querySelector('table')!.rows;
  expect(Array.from(rows[1].cells, cell => cell.textContent)).toEqual(['Anna Lis','Jan Nowak']);
  expect(rows[2].cells[0].innerHTML).toContain('Rynek 1<br>Kielce');
  expect(rows[2].cells[1].innerHTML).toContain('Polna 4<br>Opole');
  expect(rows[2].textContent).not.toContain('[wpisz');
  expect(host.querySelector('p[data-keep-next="1"]')?.textContent).toContain('Data zawarcia');
});

it.each([
  ['umowa sprzedaży auta','sprzedającego','kupującego'],
  ['umowa najmu','wynajmującego','najemcy'],
  ['umowa zlecenia','zleceniodawcy','zleceniobiorcy'],
])('poprawia oddzielnie adres i nazwę strony bez utraty pozostałych danych w %s', async (kind, first, second) => {
  start([kind + ' dalej', 'Jan Nowak nowa linia Polna 4 dalej', 'formalny dalej', 'Opole dalej', 'dzisiaj dalej',
    'Anna Lis nowa linia Rynek 1 dalej', 'pomiń', 'pomiń',
    'zmień adres ' + second + ' na Leśna 5 nowa linia Toruń',
    'popraw imię i nazwisko ' + first + ' na Ewa Kowalska',
    'popraw adres świadka na Obca 9', 'utwórz z szablonu']);
  await vi.waitFor(() => expect(document.querySelector('.wiz')).toBeNull());
  const host = document.createElement('div');
  host.innerHTML = editor.getHTML();
  const rows = host.querySelector('table')!.rows;
  expect(Array.from(rows[1].cells, cell => cell.textContent)).toEqual(['Ewa Kowalska','Jan Nowak']);
  expect(rows[2].cells[0].textContent).toBe('Rynek 1');
  expect(rows[2].cells[1].innerHTML).toContain('Leśna 5<br>Toruń');
});

it('odczytuje szkic i brakujące pola bez dopisywania poleceń do podpisu', async () => {
  const spoken: string[] = [];
  vi.stubGlobal('SpeechSynthesisUtterance', class { constructor(public text: string) {} });
  vi.stubGlobal('speechSynthesis', {
    cancel() {}, getVoices: () => [],
    speak(u: SpeechSynthesisUtterance) { spoken.push(u.text); u.onend?.call(u, {} as SpeechSynthesisEvent); },
  });
  start(['list dalej','pomiń','swobodny dalej','pomiń','dzisiaj dalej','Anna dalej',
    'Pozdrawiam dalej','pomiń','utwórz z szablonu i wypełnij pola',
    'Gdańsk dalej','Marek','odczytaj odpowiedź','odczytaj puste pola','Kowal dalej',
    'odczytaj puste pola','wstaw pola']);
  await vi.waitFor(() => expect(editor.getText()).toContain('Marek Kowal'));
  expect(spoken).toContain('Marek');
  expect(spoken.some(t => t.includes('Pole 2.') && t.includes('Puste.'))).toBe(true);
  expect(spoken.some(t => t.includes('Pole 1.') && t.includes('Gdańsk'))).toBe(false);
  expect(spoken).toContain('Wszystkie pola są wypełnione.');
  expect(editor.getText()).not.toContain('odczytaj');
});

it('rozpoznaje terminy względne także przy zmianie roku', () => {
  const now = new Date(2026,11,30);
  expect(parseSpokenDate('za trzy dni',now)).toBe('2027-01-02');
  expect(parseSpokenDate('za tydzień',now)).toBe('2027-01-06');
  expect(parseSpokenDate('dwa tygodnie temu',now)).toBe('2026-12-16');
  expect(parseSpokenDate('za 14 dni',now)).toBe('2027-01-13');
  expect(parseSpokenDate('za dni',now)).toBeNull();
  expect(parseSpokenDate('za kilka tygodni',now)).toBeNull();
});

it('wraca do pierwszego pustego pola i rozumie liczebniki porządkowe', async () => {
  const words = ['list dalej','pomiń','swobodny dalej','pomiń','dzisiaj dalej','Anna dalej',
    'Pozdrawiam dalej','pomiń','utwórz z szablonu i wypełnij pola',
    'pomiń','Jan dalej','zmień drugie pole na Marek Lis','uzupełnij puste pole',
    'Łódź dalej','uzupełnij puste pole','wstaw pola'];
  start(words);
  await vi.waitFor(() => expect(editor.getText()).toContain('Marek Lis'));
  expect(editor.getText()).toContain('Łódź');
  expect(editor.getText()).not.toContain('Jan');
  expect(words).toHaveLength(0);
});

it('rozpoznaje termin w dzień tygodnia i pełne miesiące z końcem lutego', () => {
  const d = new Date(2028,0,31);
  expect(parseSpokenDate('we wtorek',d)).toBe('2028-02-01');
  expect(parseSpokenDate('w środę',d)).toBe('2028-02-02');
  expect(parseSpokenDate('za miesiąc',d)).toBe('2028-02-29');
  expect(parseSpokenDate('dwa miesiące temu',d)).toBe('2027-11-30');
});
it('usuwa dane w podsumowaniu i wstawia dodatkową interpunkcję', async () => {
  start(['list dalej','Jan dalej','swobodny dalej','Kraków dalej','dzisiaj dalej','Anna dalej',
    'Plan średnik termin myślnik jutro wielokropek dalej','pomiń','wyczyść miejscowość','utwórz z szablonu']);
  await vi.waitFor(() => expect(editor.getText()).toContain('Plan; termin — jutro…'));
  expect(editor.getText()).not.toContain('Kraków');
});
it('cofa głosową zmianę wartości w formularzu', async () => {
  start(['list dalej','Jan dalej','swobodny dalej','Kraków dalej','dzisiaj dalej','Anna dalej',
    'Test dalej','pomiń','utwórz z szablonu i wypełnij pola','Adam dalej','zmień pole 1 na Marek','cofnij zmianę','wstaw pola']);
  await vi.waitFor(() => expect(editor.getText()).toContain('Adam'));
  expect(editor.getText()).not.toContain('Marek');
});

it('zaczyna odpowiedź od nowa i uzupełnia treść oraz listę załączników w podsumowaniu', async () => {
  const words = ['list dalej','Jan dalej','swobodny dalej','Kraków dalej','dzisiaj dalej','Anna dalej',
    'Błędny fragment','drugi fragment','wyczyść odpowiedź','Spotkanie dalej','Plan dalej',
    'dopisz do treści jutro rano','dodaj załącznik Raport','dodaj załącznik Mapa','usuń ostatni załącznik','zatrzymaj'];
  start(words);
  await vi.waitFor(() => expect(words).toHaveLength(0));
  expect(document.querySelector<HTMLTextAreaElement>('#w-topic')!.value).toBe('Spotkanie jutro rano');
  expect(document.querySelector<HTMLInputElement>('#w-att')!.value).toBe('Plan, Raport');
});

it.each([
  ['zamień strony umowy', 'Jan Nowak\nPolna 4\nToruń', 'Anna Lis; Rynek 1'],
  ['wyczyść adres kupującego', 'Anna Lis\nRynek 1', 'Jan Nowak'],
  ['wyczyść dane sprzedającego', '', 'Jan Nowak; Polna 4; Toruń'],
  ['skopiuj adres do sprzedającego', 'Anna Lis\nPolna 4\nToruń', 'Jan Nowak; Polna 4; Toruń'],
])('podsumowanie umowy: %s', async (command, from, to) => {
  const words = ['umowa sprzedaży auta dalej','Jan Nowak nowa linia Polna 4 nowa linia Toruń dalej',
    'formalny dalej','Opole dalej','dzisiaj dalej','Anna Lis nowa linia Rynek 1 dalej','pomiń','pomiń',command,'zatrzymaj'];
  start(words);
  await vi.waitFor(() => expect(words).toHaveLength(0));
  expect(document.querySelector<HTMLTextAreaElement>('#w-from')!.value).toBe(from);
  expect(document.querySelector<HTMLInputElement>('#w-to')!.value).toBe(to);
});
it('cofa dwie korekty umowy w odwrotnej kolejności', async () => {
  const words = ['umowa najmu dalej','Jan dalej','formalny dalej','Opole dalej','dzisiaj dalej','Anna dalej',
    'pomiń','pomiń','zamień strony umowy','wyczyść dane najemcy','cofnij zmianę','cofnij zmianę','zatrzymaj'];
  start(words);
  await vi.waitFor(() => expect(words).toHaveLength(0));
  expect(document.querySelector<HTMLTextAreaElement>('#w-from')!.value).toBe('Anna');
  expect(document.querySelector<HTMLInputElement>('#w-to')!.value).toBe('Jan');
});

it('odczytuje na życzenie jedną stronę i pole bez ponownego czytania całej umowy', async () => {
  const spoken: string[] = [];
  vi.stubGlobal('SpeechSynthesisUtterance', class { constructor(public text: string) {} });
  vi.stubGlobal('speechSynthesis', {
    cancel() {}, getVoices: () => [],
    speak(u: SpeechSynthesisUtterance) { spoken.push(u.text); u.onend?.call(u, {} as SpeechSynthesisEvent); },
  });
  const words = ['umowa najmu dalej','Jan dalej','formalny dalej','Opole dalej','dzisiaj dalej','Anna dalej',
    'pomiń','pomiń','odczytaj dane najemcy','odczytaj miejscowość','zatrzymaj'];
  start(words);
  await vi.waitFor(() => expect(words).toHaveLength(0));
  expect(spoken).toContain('Najemca. Jan');
  expect(spoken).toContain('Opole');
  expect(spoken.slice(spoken.indexOf('Najemca. Jan')).join(' ')).not.toContain('Anna');
});

it('uzupełnia najem po nazwach pól, rozróżnia strony i nie zgaduje kwoty',async()=>{
  const words=['umowa najmu dalej','Jan Nowak dalej','formalny dalej','Opole dalej','dzisiaj dalej',
    'Anna Lis dalej','pomiń','pomiń','utwórz z szablonu i wypełnij pola',
    'zmień pole powierzchnia na pięćdziesiąt przecinek zero pięć metrów kwadratowych',
    'zmień pole dzień na dwudziestego piątego',
    'zmień pole najemca PESEL na zero zero jeden 234 567 89',
    'zmień pole kwota na 999','zatrzymaj'];
  start(words);
  await vi.waitFor(()=>expect(words).toHaveLength(0));
  const fields=Array.from(document.querySelectorAll<HTMLInputElement>('.fillfields input'));
  const read=(name:string)=>fields.find(f=>f.dataset.prompt===name)?.value;
  expect(read('m²')).toBe('50,05');
  expect(read('dzień')).toBe('25');
  expect(read('Najemca — PESEL')).toBe('00123456789');
  expect(read('Wynajmujący — PESEL')).toBe('');
  expect(fields.filter(f=>f.placeholder==='kwota').map(f=>f.value)).toEqual(['','']);
});

it('odrzuca zanegowaną dzisiejszą datę i przyjmuje poprawioną datę urzędową', async () => {
  start(['list dalej', 'Jan dalej', 'formalny dalej', 'Warszawa dalej',
    'nie dzisiaj dalej', 'z dnia 5 kwietnia 2029 roku dalej', 'Anna dalej',
    'Potwierdzam odbiór dalej', 'dalej', 'utwórz z szablonu']);
  await vi.waitFor(() => expect(document.querySelector('.wiz')).toBeNull());
  expect(editor.getText()).toContain('5 kwietnia 2029');
  expect(editor.getText()).toContain('Potwierdzam odbiór');
});

it('rozpoznaje wielowyrazowe nazwy pól i zmienia datę bez zmiany danych stron',async()=>{
  start(['umowa najmu dalej','Jan dalej','formalny dalej','Opole dalej','dzisiaj dalej','Anna dalej','pomiń','pomiń',
    'zmień datę zawarcia umowy na 17 maja 2028','popraw miejsce zawarcia umowy na Zielona Góra',
    'zmień styl dokumentu na swobodny','popraw treść dokumentu na nowy opis','zatrzymaj']);
  await vi.waitFor(()=>expect(document.querySelector('.wiz-vstat')?.textContent).toContain('Wstrzymano'));
  const field = (id:string)=>document.querySelector<HTMLInputElement>('#w-'+id)!.value;
  expect(field('dpick')).toBe('2028-05-17');
  expect(field('place')).toBe('Zielona Góra');
  expect(field('tone')).toBe('n');
  expect(field('topic')).toBe('Nowy opis');
});
it('nie wstawia drugiego polecenia do danych strony ani nie kasuje wartości pustą korektą',async()=>{
  start(['umowa najmu dalej','Jan dalej','formalny dalej','Opole dalej','dzisiaj dalej','Anna nowa linia Rynek 1 dalej','pomiń','pomiń',
    'zmień adres wynajmującego na Polna 4 i popraw adres najemcy na Mostowa 2',
    'zmień adresata na nowa linia','zatrzymaj']);
  await vi.waitFor(()=>expect(document.querySelector('.wiz-vstat')?.textContent).toContain('Wstrzymano'));
  expect(document.querySelector<HTMLTextAreaElement>('#w-from')!.value).toBe('Anna\nRynek 1');
  expect(document.querySelector<HTMLInputElement>('#w-to')!.value).toBe('Jan');
});
it.each([['nie formalny dalej','n'],['formalny dalej','f']])('rozpoznaje %s i odrzuca sprzeczne style',async(tone,expected)=>{
  start(['list dalej','Jan dalej',tone,...(expected==='f'?['zmień styl na formalny albo swobodny']:[]),'zatrzymaj']);
  await vi.waitFor(()=>expect(document.querySelector('.wiz-vstat')?.textContent).toContain('Wstrzymano'));
  expect(document.querySelector<HTMLSelectElement>('#w-tone')!.value).toBe(expected);
});

const reviewWords = ['list dalej','Jan dalej','formalny dalej','Kraków dalej','dzisiaj dalej','Anna dalej','Spotkanie dalej','Plan dalej'];
async function pausedVoice(words: string[]) {
  const voice = start(words);
  await vi.waitFor(() => {
    expect(words).toHaveLength(0);
    expect(voice.textContent).toContain('Kreator');
  });
  return voice;
}
const fieldValue = (id: string) => document.querySelector<HTMLInputElement>('#w-'+id)!.value;

it('po pauzie cofa korektę bez zastępowania ręcznie wpisanych danych', async () => {
  const words = [...reviewWords,'popraw adresata na Adam','zatrzymaj'];
  const voice = await pausedVoice(words);
  const city = document.querySelector<HTMLInputElement>('#w-place')!;
  city.value = 'Poznań';
  city.dispatchEvent(new Event('input',{bubbles:true}));
  words.push('cofnij zmianę','zatrzymaj');
  voice.click();
  await vi.waitFor(()=>expect(words).toHaveLength(0));
  expect(fieldValue('to')).toBe('Jan');
  expect(fieldValue('place')).toBe('Poznań');
});

it('ponawia cofniętą zmianę podsumowania', async () => {
  await pausedVoice([...reviewWords,'dodaj załącznik Mapa','cofnij zmianę','ponów zmianę','zatrzymaj']);
  expect(fieldValue('att')).toBe('Plan, Mapa');
});

it('korekta późniejszego pola wraca do rozpoczętej odpowiedzi', async () => {
  await pausedVoice(['list dalej','Jan','popraw miejscowość','Toruń dalej','Lis dalej','zatrzymaj']);
  expect(fieldValue('to')).toBe('Jan Lis');
  expect(fieldValue('place')).toBe('Toruń');
});

it('pusta korekta po zamianie komend formatowania zachowuje treść', async () => {
  await pausedVoice([...reviewWords,'popraw treść na nowa linia','zatrzymaj']);
  expect(fieldValue('topic')).toBe('Spotkanie');
});

it.each([['anuluj',1],['zatrzymaj',1],['odczytaj dane',1],['Adam',0.2]] as const)('mikrofon pojedynczego pola chroni adresata: %s', async (word,confidence) => {
  const words = ['list dalej','Jan dalej','zatrzymaj'];
  const scores = [1,1,1];
  const voice = start(words, '<p></p>', scores);
  await vi.waitFor(()=>expect(voice.textContent).toContain('Kreator'));
  words.push(word);
  scores.push(confidence);
  document.querySelector<HTMLButtonElement>('#w-to + .wiz-mic')!.click();
  await vi.waitFor(()=>expect(document.querySelector('#w-to + .wiz-mic')!.textContent).toBe('🎤'));
  expect(fieldValue('to')).toBe('Jan');
});

it('nowa poprawka unieważnia ponawianie starej zmiany', async () => {
  await pausedVoice([...reviewWords,'popraw adresata na Adam','cofnij zmianę','popraw adresata na Ewa','ponów zmianę','zatrzymaj']);
  expect(fieldValue('to')).toBe('Ewa');
});

it('ponawia wybraną datę wraz z widocznością kalendarza', async () => {
  await pausedVoice([...reviewWords,'popraw datę na 15 maja 2028','cofnij zmianę','ponów zmianę','zatrzymaj']);
  expect(fieldValue('date')).toBe('pick');
  expect(fieldValue('dpick')).toBe('2028-05-15');
  expect(document.querySelector<HTMLInputElement>('#w-dpick')!.hidden).toBe(false);
});
it.each([['tone','n'],['date','none']])('zachowuje wybór %s przy samym zdarzeniu change po cofnięciu',async(id,value)=>{
  const words=[...reviewWords,'popraw adresata na Adam','zatrzymaj'];
  const voice=await pausedVoice(words);
  const el=document.querySelector<HTMLSelectElement>('#w-'+id)!;
  el.value=value;
  el.dispatchEvent(new Event('change',{bubbles:true}));
  words.push('cofnij zmianę','zatrzymaj');
  voice.click();
  await vi.waitFor(()=>expect(words).toHaveLength(0));
  expect(fieldValue('to')).toBe('Jan');
  expect(el.value).toBe(value);
});
