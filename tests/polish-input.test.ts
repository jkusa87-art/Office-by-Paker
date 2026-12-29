import { expect, it } from 'vitest';
import { identifierWarning, spokenField } from '../src/writer/formfields';
import { parseInput, newWorkbook } from '../src/sheets/model';
import { formatValue } from '../src/sheets/format';
import { Evaluator } from '../src/sheets/formula';

it('zachowuje zera początkowe i cyfry w długich numerach', () => {
  expect(spokenField('numer konta', 'zero jeden 2345 6789 0123 4567 8901 2345 67')).toBe('0123456789012345678901234567');
  expect(spokenField('PESEL', 'zero zero 1234 pięć sześć 789')).toBe('00123456789');
  expect(spokenField('PESEL', 'zero zero brak')).toBe('zero zero brak');
  expect(spokenField('adres', 'jeden dwa')).toBe('jeden dwa');
});

it('rozróżnia grosze i ułamki dziesiętne', () => {
  expect(spokenField('kwota', '125 złotych pięć groszy')).toBe('125,05');
  expect(spokenField('kwota', '125 przecinek pięć')).toBe('125,50');
  expect(spokenField('cena', '1 250,5 zł')).toBe('1250,50');
  expect(spokenField('kwota słownie', 'dwa złote')).toBe('dwa złote');
  expect(spokenField('kwota', '125 przecinek 123')).toBe('125 przecinek 123');
});

it('oblicza różnicę między datami z godziną w roku przestępnym', () => {
  const wb = newWorkbook();
  const cells = wb.sheets[0].cells;
  cells['0,0'] = parseInput('28.02.2028 18:30')!;
  cells['1,0'] = parseInput('2028-03-01T00:45:00')!;
  cells['2,0'] = parseInput('=A2-A1')!;
  expect(formatValue(new Evaluator(wb).value(0, 2, 0), '[hh]:mm')).toBe('30:15');
  expect(parseInput('-30:15')?.v).toBeCloseTo(-30.25 / 24);
  expect(parseInput('9:00')?.v).toBe(0.375);
});

it('pozostawia błędne daty i jawnie tekstowe dane bez zmian', () => {
  for (const text of ['29.02.2027', '31.04.2028', '15:99', '2028-01-01 25:00']) expect(parseInput(text)?.v).toBe(text);
  expect(parseInput('00123', { s: { fmt: '@' } })?.v).toBe('00123');
  expect(parseInput('30:00', { s: { fmt: '@' } })?.v).toBe('30:00');
});

it('rozpoznaje liczebniki w kwotach, bez częściowego przeliczania błędnych fraz', () => {
  expect(spokenField('kwota', 'dwa tysiące trzysta czterdzieści pięć złotych i piętnaście groszy')).toBe('2345,15');
  expect(spokenField('cena', 'milion pięćset tysięcy dziewięćset złotych')).toBe('1500900');
  expect(spokenField('kwota', 'tysiąc jeden złotych osiem groszy')).toBe('1001,08');
  expect(spokenField('kwota', 'sześćdziesiąt przecinek pięć')).toBe('60,50');
  expect(spokenField('kwota', '125,5 złotych')).toBe('125,50');
  for (const text of ['sto sto', 'dwadzieścia jedenaście', 'tysiąc milion', 'sto złotych sto groszy', 'około pięćset']) {
    expect(spokenField('kwota', text)).toBe(text);
  }
  expect(spokenField('numer konta', 'dwadzieścia trzy')).toBe('dwadzieścia trzy');
});

it('zapisuje pełną datę w polach szablonu bez zgadywania roku zakupu', () => {
  expect(spokenField('data zakupu', 'trzeciego maja dwa tysiące dwudziestego piątego roku')).toBe('03.05.2025');
  expect(spokenField('data decyzji', 'trzeciego maja')).toBe('trzeciego maja');
  expect(spokenField('data zakończenia', '2029-01-02')).toBe('02.01.2029');
  expect(spokenField('data zawarcia', '31 lutego 2027')).toBe('31 lutego 2027');
  expect(spokenField('tytuł', '2029-01-02')).toBe('2029-01-02');
});

it('rozpoznaje kontakt i nie zmienia niepełnych adresów ani opisów', () => {
  expect(spokenField('telefon / e-mail', 'plus 48 pięć zero jeden 002 003')).toBe('+48501002003');
  expect(spokenField('telefon', '+48 501-002-003')).toBe('+48501002003');
  expect(spokenField('e-mail', 'Jan kropka test plus biuro małpa Firma myślnik Test kropka PL')).toBe('Jan.test+biuro@firma-test.pl');
  expect(spokenField('adres email', 'a podkreślenie b małpa example kropka org')).toBe('a_b@example.org');
  expect(spokenField('e-mail', 'Jan małpa firma')).toBe('Jan małpa firma');
  expect(spokenField('e-mail', 'Jan Kowalski małpa example kropka org')).toBe('Jan Kowalski małpa example kropka org');
  expect(spokenField('telefon', '501 lub 502')).toBe('501 lub 502');
});

it('rozróżnia części dziesiętne ceny od pojedynczych groszy w umowie', () => {
  expect(spokenField('cena', 'dwa tysiące przecinek pięć złotych.')).toBe('2000,50');
  expect(spokenField('cena', 'dwa tysiące złotych i pięć groszy')).toBe('2000,05');
  expect(spokenField('kwota', 'sto, zero pięć zł')).toBe('100,05');
  expect(spokenField('cena', 'sto przecinek 125 zł')).toBe('sto przecinek 125 zł');
  expect(spokenField('cena słownie', 'sto przecinek pięć złotych')).toBe('sto przecinek pięć złotych');
});

it('zachowuje zera w polu NIP lub PESEL zleceniodawcy', () => {
  expect(spokenField('NIP lub PESEL', 'zero zero jeden 234 567 89')).toBe('00123456789');
  expect(spokenField('NIP lub PESEL', 'zero brak')).toBe('zero brak');
});

it('uzupełnia głosowo dane auta bez powtarzania jednostki w umowie', () => {
  expect(spokenField('przebieg w km', 'sto dwadzieścia tysięcy pięćset kilometrów.')).toBe('120500');
  expect(spokenField('przebieg w km', '80 000 km')).toBe('80000');
  expect(spokenField('przebieg w km', 'około sto kilometrów')).toBe('około sto kilometrów');
  expect(spokenField('rok', 'dwa tysiące dziewiętnaście rok')).toBe('2019');
  expect(spokenField('rok produkcji', 'dziewiętnaście')).toBe('dziewiętnaście');
});

it('łączy grupy VIN tylko przy kompletnym zapisie bez niejednoznacznych liter', () => {
  expect(spokenField('VIN', 'wvw zzz 1jz xw zero zero zero zero zero jeden')).toBe('WVWZZZ1JZXW000001');
  expect(spokenField('VIN', 'wvw zzz 1jz xw O00001')).toBe('wvw zzz 1jz xw O00001');
  expect(spokenField('VIN', 'wvw zzz')).toBe('wvw zzz');
});

it('sprawdza liczbę cyfr identyfikatora bez uzupełniania brakujących cyfr', () => {
  expect(spokenField('NIP lub PESEL', '001-234-56-78')).toBe('0012345678');
  expect(spokenField('NIP', '123-45')).toBe('123-45');
  expect(identifierWarning('NIP', '123-45')).toContain('10 cyfr');
  expect(identifierWarning('PESEL', '0012345678')).toContain('11 cyfr');
  // Complete length is not a valid checksum; warnings remain advisory.
  expect(identifierWarning('NIP lub PESEL', '0012345678')).toContain('kontrolną');
  expect(identifierWarning('PESEL', '00123456789')).not.toBe('');
  expect(identifierWarning('NIP lub PESEL', '1234567802')).toBe('');
  expect(identifierWarning('PESEL', '02070803628')).toBe('');
  expect(identifierWarning('NIP lub PESEL', 'brak')).toContain('PESEL');
  expect(identifierWarning('PESEL', '')).toBe('');
  expect(identifierWarning('telefon', '123')).toBe('');
});

it('zaokrągla małe liczby i obcina grosze bez przesuwania granic o stały ułamek', () => {
  const wb = newWorkbook();
  const formulas = [
    '=ROUNDUP(1/10000000000;0)', '=ROUNDDOWN(9999999999/10000000000;0)',
    '=ROUND(4999999999/10000000000;0)', '=ROUND(-1005/1000;2)',
    '=TRUNC(29/100;2)', '=ROUNDUP(-123;-1)', '=ROUND(125;-1)',
    '=ROUNDUP(1/10+2/10;1)', '=ROUND(123;350)', '=TRUNC(1234567890123455/10;0)',
  ];
  formulas.forEach((f,i) => { wb.sheets[0].cells[i + ',0'] = parseInput(f)!; });
  const evaluator = new Evaluator(wb);
  expect(formulas.map((_,i) => evaluator.value(0,i,0))).toEqual([1,0,0,-1.01,0.29,-130,130,0.3,123,123456789012345]);
});

it('oblicza iloraz całkowity, czyści importowany tekst i ogranicza nadmierne powtórzenia', () => {
  const wb = newWorkbook();
  const formulas = ['=ILORAZ(-7;2)', '=QUOTIENT(3;0)', '=CLEAN(A8)', '=OCZYŚĆ(A8)',
    '=REPT("ab";3)', '=REPT("x";1000000000)', '=REPT("ab";16384)'];
  formulas.forEach((f,i) => { wb.sheets[0].cells[i + ',0'] = parseInput(f)!; });
  wb.sheets[0].cells['7,0'] = {v: 'A\tB\nŁódź'};
  const ev = new Evaluator(wb);
  expect(formulas.map((_,i) => String(ev.value(0,i,0)))).toEqual([
    '-3','#DZIEL/0!','ABŁódź','ABŁódź','ababab','#ARG!','#ARG!']);
});

it('zapisuje głosowo podany kod, tablicę rejestracyjną i polski rachunek', () => {
  expect(spokenField('adres','Rynek 2 kod pocztowy 00 001 Warszawa')).toBe('Rynek 2 00-001 Warszawa');
  expect(spokenField('numer rejestracyjny','w a jeden dwa trzy cztery pięć')).toBe('WA12345');
  expect(spokenField('numer rachunku','pe el 00 1111 2222 3333 4444 5555 6666')).toBe('PL00111122223333444455556666');
  expect(spokenField('numer konta','PL 123')).toBe('PL 123');
});

it('rozpoznaje dane najmu i termin zapłaty bez dopisywania jednostek',()=>{
  expect(spokenField('dzień','dwudziestego piątego')).toBe('25');
  expect(spokenField('dzień','trzydziestego pierwszego')).toBe('31');
  expect(spokenField('dzień','trzydziestego drugiego')).toBe('trzydziestego drugiego');
  expect(spokenField('dzień','-5')).toBe('-5');
  expect(spokenField('liczba','trzydzieści dni')).toBe('30');
  expect(spokenField('7 / 14','czternaście dni')).toBe('14');
  expect(spokenField('7 / 14','osiem dni')).toBe('osiem dni');
  expect(spokenField('m²','pięćdziesiąt przecinek zero pięć metrów kwadratowych')).toBe('50,05');
  expect(spokenField('m²','około 60 m²')).toBe('około 60 m²');
  expect(spokenField('adres lokalu','Rynek 2 kod pocztowy zero zero jeden dwa trzy Warszawa')).toBe('Rynek 2 00-123 Warszawa');
  expect(spokenField('kwota','pięć groszy')).toBe('0,05');
  expect(spokenField('cena','99 gr')).toBe('0,99');
});
it('zachowuje pełne numery i ostrzega o niepełnych polach',()=>{
  expect(spokenField('seria i numer','a b c zero zero jeden 234')).toBe('ABC001234');
  expect(spokenField('seria i numer','abc zero 12')).toBe('abc zero 12');
  expect(spokenField('numer konta','pe el zero zero 1111 2222 3333 4444 5555 6666')).toBe('PL00111122223333444455556666');
  expect(identifierWarning('numer rachunku','PL00111122223333444455556666')).toContain('kontrolną');
  for(const [label,valid,invalid] of [
    ['numer rachunku','PL67160000030002000111111001','PL123'],
    ['seria i numer','ABC001234','AB12'],
    ['kod pocztowy','00-123','00-12'],
    ['dzień','31','32'],
    ['VIN','WVWZZZ1JZXW000001','WVWZZZ1JZXWO00001']
  ]){
    expect(identifierWarning(label,valid)).toBe('');
    expect(identifierWarning(label,invalid)).not.toBe('');
    expect(identifierWarning(label,'')).toBe('');
  }
});
