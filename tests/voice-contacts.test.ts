import { expect, test } from 'vitest';
import { senderLine, spokenField } from '../src/writer/formfields';

test.each([
  ['telefon', 'numer telefonu: plus 48 501 002 003', '+48501002003'],
  ['telefon komórkowy', '501 – 002‑003', '501002003'],
  ['tel.', '(22) 123 45 67', '221234567'],
  ['telefon', 'pięćset jeden, dwieście trzy, czterysta pięć', '501203405'],
  ['telefon / e-mail', 'plus 48 501 trzy razy zero 123', '+48501000123'],
  ['telefon kontaktowy', '501 dwa razy zero 1234', '501001234'],
  ['adres e-mail', 'adres e mail: jan małpka Firma kropka pe el', 'jan@firma.pl'],
  ['email', 'a dolny myślnik b małpa test minus sklep kropka com', 'a_b@test-sklep.com'],
  ['email', 'a dolna kreska b malpka firma kropka pl', 'a_b@firma.pl'],
  ['NIP lub PESEL', 'numer NIP: 001-234-56-78', '0012345678'],
  ['PESEL', 'PESEL dwa razy zero 123456789', '00123456789'],
  ['kod pocztowy', 'kod pocztowy zero jeden myślnik dwa trzy cztery', '01-234'],
  ['kod pocztowy', 'dwa razy zero kreska trzy razy jeden', '00-111'],
  ['seria i numer', 'abc trzy razy zero 123', 'ABC000123'],
  ['numer konta', 'pe el dwa razy zero 1111 2222 3333 4444 5555 6666', 'PL00111122223333444455556666'],
] as const)('%s: %s', (label, text, expected) => expect(spokenField(label, text)).toBe(expected));

test.each([
  ['telefon', '501, lub, 123'], ['telefon', 'pięćset jeden, , 123456'],
  ['kod pocztowy', '1 kreska 2345'], ['NIP', 'PESEL 00123456789'],
  ['NIP lub PESEL', 'NIP 12345678901'], ['PESEL', 'numer PESEL 123'],
  ['kwota', 'trzy razy zero'], ['e-mail', 'jan małpka firma'],
  ['telefon', '501 dwa razy 123'], ['e-mail', 'a małpa b małpka pl'],
] as const)('preserve ambiguous input %s: %s', (label, text) => expect(spokenField(label, text)).toBe(text));

test('sender labels survive contact normalization', () => {
  expect(senderLine('Numer telefonu (22) 123 45 67')).toBe('Numer telefonu: 221234567');
  expect(senderLine('Adres e mail Jan małpka firma kropka pe el')).toBe('Adres e mail: Jan@firma.pl');
  expect(senderLine('Telefon kontaktowy: nie znam')).toBe('Telefon kontaktowy: nie znam');
});
test('partial repeated identifier remains unchanged', () => expect(spokenField('PESEL', 'trzy razy zero 123')).toBe('trzy razy zero 123'));
