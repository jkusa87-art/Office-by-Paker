import { expect, test } from 'vitest';
import { spokenField } from '../src/writer/formfields';

test.each([
  ['kwota', 'kwota wynosi dwa tysiące złotych', '2000'],
  ['cena', 'cena: 3500 PLN', '3500'],
  ['kwota', 'PLN 1 234,50', '1234,50'],
  ['kwota', '125zł', '125'],
  ['kwota', 'sto zlotych i piec groszy', '100,05'],
  ['cena', 'sto złotych, pięć groszy', '100,05'],
  ['kwota brutto / netto', 'sto złotych i 05/100', '100,05'],
  ['kwota netto', '4 500 25/100 zł', '4500,25'],
  ['cena brutto', 'trzy i pół złotego', '3,50'],
  ['kwota', '2 tys. 500 złotych', '2500'],
  ['kwota', 'pół miliona złotych', '500000'],
  ['kwota', 'półtora tysiąca złotych', '1500'],
  ['kwota', '1,25 mln PLN', '1250000'],
  ['cena', '0,05 tys. zł', '50'],
  ['przebieg w km', 'przebieg wynosi 145,5 tys. km', '145500'],
  ['przebieg w km', 'przebieg: sto kilometrów', '100'],
  ['rok produkcji', 'rocznik dwa tysiące dwudziesty pierwszy', '2021'],
  ['rok produkcji', 'rok produkcji 2005', '2005'],
  ['m²', 'powierzchnia lokalu 42 i pół metra kwadratowego', '42,5'],
  ['m²', 'powierzchnia pięćdziesiąt i pół m²', '50,5'],
] as const)('dictated %s: %s', (label, text, expected) => expect(spokenField(label, text)).toBe(expected));

test.each([
  ['kwota', '1,2345 tys. zł'], ['cena', '50 zł i 101 groszy'], ['kwota', '100 5/10 zł'],
  ['kwota', 'około pół miliona złotych'], ['kwota', 'kwota nieznana'],
  ['cena', '1,2,3 PLN'], ['cena', '100 euro'], ['kwota słownie', 'dwa tysiące złotych'],
  ['przebieg w km', 'około 140 tys. km'], ['rok produkcji', 'rocznik dwudziesty'],
  ['m²', 'około pięć i pół m²'], ['numer konta', 'dwa tysiące'],
] as const)('keep ambiguous %s: %s', (label, text) => expect(spokenField(label, text)).toBe(text));
