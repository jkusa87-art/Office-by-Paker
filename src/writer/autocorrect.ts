// Autokorekta podczas pisania: polskie cudzysłowy, półpauza, wielokropek i proste symbole.
import { Extension, InputRule } from '@tiptap/core';

const KEY = 'obp.autocorrect';
const load = () => { try { return localStorage.getItem(KEY) !== '0'; } catch { return true; } };

/** [wzorzec, zamiennik, długość przedrostka, który zostaje] */
export const RULES: [RegExp, string][] = [
  [/(^|[\s([{–—])"$/, '„'], [/()"$/, '”'], [/()\.\.\.$/, '…'], [/(\s)- $/, '– '],
  [/()\(c\)$/i, '©'], [/()\(r\)$/i, '®'], [/()\(tm\)$/i, '™'], [/()->$/, '→'], [/()<-$/, '←'], [/()!=$/, '≠'], [/()\+-$/, '±'],
];

export const AutoCorrect = Extension.create<object, { enabled: boolean }>({
  name: 'autoCorrect',
  addStorage() { return { enabled: load() }; },
  addInputRules() {
    return RULES.map(([find, to]) => new InputRule({
      find,
      handler: ({ state, range, match }) => {
        if (!this.storage.enabled) return null;
        state.tr.insertText(to, range.from + (match[1]?.length ?? 0), range.to);
        return undefined;
      },
    }));
  },
});

export function toggleAutoCorrect(storage: { enabled: boolean }) {
  storage.enabled = !storage.enabled;
  try { localStorage.setItem(KEY, storage.enabled ? '1' : '0'); } catch { /* brak */ }
}
