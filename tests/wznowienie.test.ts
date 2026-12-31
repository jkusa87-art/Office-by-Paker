import { afterEach, expect, it } from 'vitest';
import { documentGuard, returnKeptDraft } from '../src/navigation';

const host = window as Window & {pakerZapiszPrace?: () => string | null};
const KEY = 'obp.writer.draft.v1';
afterEach(() => { window.dispatchEvent(new Event('paker:leave')); localStorage.clear(); });
const open = (dirty: boolean, content = 'nowy') => documentGuard(document.body, {
  dirty: () => dirty, draftKey: KEY, discard: () => {}, saveDraft: () => { localStorage.setItem(KEY, content); },
});

it('zapisuje pracę przed aktualizacją i podaje, co potem otworzyć', () => {
  location.hash = '#/dokumenty'; open(true);
  expect(host.pakerZapiszPrace!()).toBe('#/dokumenty');
  expect(localStorage.getItem(KEY)).toBe('nowy');
});
it('plik otwarty bez zmian nie zastępuje wcześniejszego szkicu', () => {
  localStorage.setItem(KEY, 'stary szkic'); open(false);
  expect(host.pakerZapiszPrace!()).not.toBeNull();
  expect(localStorage.getItem(KEY)).toBe('nowy');
  returnKeptDraft();
  expect(localStorage.getItem(KEY)).toBe('stary szkic');
  returnKeptDraft();
  expect(localStorage.getItem(KEY)).toBe('stary szkic');
});
it('odmawia zamknięcia, gdy szkicu nie da się zapisać', () => {
  documentGuard(document.body, { dirty: () => true, discard: () => {}, saveDraft: () => { throw new Error('full'); } });
  expect(host.pakerZapiszPrace!()).toBeNull();
});
it('po wyjściu z dokumentu nie trzyma jego zapisu', () => {
  open(true); window.dispatchEvent(new Event('paker:leave'));
  expect(host.pakerZapiszPrace).toBeUndefined();
});
