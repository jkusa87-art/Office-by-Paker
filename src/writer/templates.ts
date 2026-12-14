// Szablony nowych dokumentów. Pola w [nawiasach] użytkownik zastępuje własnymi danymi.
export interface Template { id: string; name: string; desc: string; html: string }

const t = (s: string) => `<p data-pstyle="title">${s}</p>`;
const sub = (s: string) => `<p data-pstyle="subtitle">${s}</p>`;
const p = (s = '', align = '') => `<p${align ? ` style="text-align:${align}"` : ''}>${s}</p>`;
const h = (s: string) => `<h2>${s}</h2>`;
const ul = (...i: string[]) => `<ul>${i.map((x) => `<li><p>${x}</p></li>`).join('')}</ul>`;
const ol = (...i: string[]) => `<ol>${i.map((x) => `<li><p>${x}</p></li>`).join('')}</ol>`;
const table = (head: string[], rows: string[][]) => `<table><tbody><tr>${head.map((c) => `<th><p>${c}</p></th>`).join('')}</tr>${rows.map((r) => `<tr>${r.map((c) => `<td><p>${c}</p></td>`).join('')}</tr>`).join('')}</tbody></table>`;
const signatures = (a: string, b: string) => p() + table([a, b], [['<br>', '<br>']]);

export const TEMPLATES: Template[] = [
  { id: 'cv', name: 'CV', desc: 'Życiorys zawodowy', html:
    t('[Imię i nazwisko]') + sub('[Stanowisko, o które się ubiegasz]') + p('tel. [numer] · e-mail: [adres] · [miejscowość]')
    + h('Doświadczenie') + p('<strong>[Stanowisko]</strong>, [firma], [od – do]') + ul('[Zakres obowiązków]', '[Najważniejsze osiągnięcie]')
    + h('Wykształcenie') + p('<strong>[Kierunek]</strong>, [szkoła lub uczelnia], [lata]')
    + h('Umiejętności') + ul('[Umiejętność]', '[Języki obce i poziom]', '[Uprawnienia, prawo jazdy]')
    + p() + p('<em>Wyrażam zgodę na przetwarzanie moich danych osobowych na potrzeby tej rekrutacji.</em>') },
  { id: 'pismo', name: 'Pismo urzędowe', desc: 'Wniosek lub podanie', html:
    p('[Miejscowość], [data]', 'right') + p('[Imię i nazwisko]<br>[Adres]<br>[Telefon]') + p('<strong>[Nazwa urzędu lub firmy]</strong><br>[Adres]', 'right')
    + t('Wniosek') + sub('w sprawie [czego dotyczy]') + p('Zwracam się z prośbą o [treść prośby].', 'justify') + p('Uzasadnienie: [dlaczego].', 'justify')
    + p() + p('Z poważaniem', 'right') + p('.......................................', 'right') + p('Załączniki:') + ol('[Załącznik]') },
  { id: 'umowa', name: 'Umowa o świadczenie usług', desc: 'Wzór do uzupełnienia', html:
    t('Umowa o świadczenie usług') + p('zawarta w dniu [data] w [miejscowość] pomiędzy:')
    + p('<strong>[Zleceniodawca]</strong>, [adres, NIP], zwanym dalej „Zleceniodawcą”,') + p('a') + p('<strong>[Wykonawca]</strong>, [adres, NIP], zwanym dalej „Wykonawcą”.')
    + h('§ 1. Przedmiot umowy') + p('Wykonawca zobowiązuje się do [opis usługi].', 'justify')
    + h('§ 2. Termin') + p('Usługa zostanie wykonana do dnia [data].')
    + h('§ 3. Wynagrodzenie') + p('Za wykonanie usługi Zleceniodawca zapłaci [kwota] zł w terminie [liczba] dni od otrzymania rachunku lub faktury.', 'justify')
    + h('§ 4. Postanowienia końcowe') + ol('Zmiany umowy wymagają formy pisemnej.', 'W sprawach nieuregulowanych stosuje się przepisy Kodeksu cywilnego.', 'Umowę sporządzono w dwóch egzemplarzach, po jednym dla każdej ze stron.')
    + signatures('Zleceniodawca', 'Wykonawca') },
  { id: 'oferta', name: 'Oferta handlowa', desc: 'Z tabelą cen', html:
    p('[Miejscowość], [data]', 'right') + p('<strong>[Nazwa firmy]</strong><br>[Adres]<br>[Telefon, e-mail]')
    + t('Oferta') + sub('dla: [klient]') + p('Dziękujemy za zapytanie. Przedstawiamy naszą propozycję:')
    + table(['Pozycja', 'Ilość', 'Cena brutto', 'Wartość'], [['[Towar lub usługa]', '1', '[cena]', '[wartość]'], ['', '', '', ''], ['', '', '<strong>Razem</strong>', '[suma]']])
    + p('Termin realizacji: [termin]. Gwarancja: [okres]. Oferta ważna do [data].') + p() + p('Zapraszamy do kontaktu', 'right') },
  { id: 'serwis', name: 'Przyjęcie sprzętu do serwisu', desc: 'Protokół z podpisami', html:
    p('[Nazwa serwisu], [adres], tel. [numer]', 'right') + t('Protokół przyjęcia sprzętu') + sub('nr [numer] z dnia [data]')
    + table(['Pole', 'Dane'], [['Klient', '[imię i nazwisko]'], ['Telefon', '[numer]'], ['Sprzęt', '[rodzaj, marka, model]'], ['Numer seryjny / IMEI', '[numer]'], ['Akcesoria', '[zasilacz, etui…]'], ['Stan obudowy', '[rysy, pęknięcia]'], ['Zgłoszona usterka', '[opis]'], ['Wstępna wycena', '[kwota] zł']])
    + h('Warunki') + ul('Za dane zapisane na urządzeniu odpowiada klient; zalecamy wcześniejszą kopię.', 'Naprawa droższa niż wycena wymaga zgody klienta.')
    + signatures('Podpis klienta', 'Podpis przyjmującego') },
];
