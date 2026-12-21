import { expect, test } from 'vitest';
import { spokenField } from '../src/writer/formfields';

test.each([
  ['VIN','numer VIN: wvw zzz 1jz xw pięć razy zero jeden','WVWZZZ1JZXW000001'],
  ['VIN','VIN WVWZZZ1JZXW000001','WVWZZZ1JZXW000001'],
  ['numer rejestracyjny','numer rejestracyjny: w a trzy razy jeden 2 a','WA1112A'],
  ['numer rejestracyjny','nr rejestracyjny KR 12345','KR12345'],
  ['seria i numer','seria i numer dowodu osobistego: a b c sześć razy zero','ABC000000'],
  ['seria i numer','dowód osobisty ABC 123456','ABC123456'],
  ['numer konta','numer konta: pe el 00 1111 2222 3333 4444 5555 6666','PL00111122223333444455556666'],
  ['numer rachunku','numer rachunku bankowego 00 1111 2222 3333 4444 5555 6666','00111122223333444455556666'],
  ['PESEL','pięć razy zero sześć razy jeden','00000111111'],
  ['adres','Rynek 1, kod pocztowy zero jeden myślnik dwa trzy cztery Warszawa','Rynek 1, 01-234 Warszawa'],
  ['kod pocztowy','kod pocztowy: zero jeden kreska 234','01-234'],
])('formats complete %s: %s',(label,input,output)=>expect(spokenField(label,input)).toBe(output));

test.each([
  ['VIN','numer VIN: WVWZZZ1JZXWO00001'],
  ['VIN','VIN 12345678901234'],
  ['numer rejestracyjny','WA dwa razy 123'],
  ['seria i numer','dowód osobisty ABC pięć razy zero'],
  ['numer konta','numer konta 123'],
  ['adres','Rynek 1 kod pocztowy zero kreska 1234 Kraków'],
  ['adres','kod pocztowy 01 kreska 123 cztery Kraków'],
  ['kwota','pięć razy zero'],
])('keeps ambiguous %s intact: %s',(label,input)=>expect(spokenField(label,input)).toBe(input));
