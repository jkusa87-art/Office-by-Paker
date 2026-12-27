/** Tekst w języku programu. Klucz to tekst polski ze słownika public/i18n.js; {0}, {1}… to kolejne wartości. */
export function T(key: string, ...args: (string | number)[]): string {
  const i = (globalThis as { PakerI18n?: { T?: (k: string, ...a: string[]) => string } }).PakerI18n;
  return i?.T ? i.T(key, ...args.map(String)) : key.replace(/\{(\d)\}/g, (m, n) => args[+n] === undefined ? m : String(args[+n]));
}
