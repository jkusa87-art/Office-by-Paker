import { describe, it, expect } from 'vitest';
import { Editor } from '@tiptap/core';
import { createExtensions } from '../src/writer/extensions';
import { writerFindAdapter } from '../src/writer/find';
import { makeRegex, expandRepl } from '../src/findbar';

describe('znajdź i zamień: wyrażenia regularne', () => {
  it('niepoprawny wzorzec nie wywala', () => { expect(makeRegex('(', { matchCase: false, whole: false, regex: true })).toBeNull(); });
  it('grupy w zamianie', () => { expect(expandRepl('(\\d+)-(\\d+)', { matchCase: false, whole: false, regex: true }, '12-34', '$2/$1')).toBe('34/12'); });
  it('Dokumenty: zamień wszystko', () => {
    const ed = new Editor({ extensions: createExtensions(), content: '<p>nr 12-34 oraz 5-6</p>' });
    const ad = writerFindAdapter(ed);
    const o = { matchCase: false, whole: false, regex: true };
    expect(ad.search('(\\d+)-(\\d+)', o)).toBe(2);
    ad.replaceAll('$2/$1');
    expect(ed.getText()).toBe('nr 34/12 oraz 6/5');
    ed.destroy();
  });
  it('zwykły tekst nadal dosłowny', () => {
    const ed = new Editor({ extensions: createExtensions(), content: '<p>a.b axb</p>' });
    expect(writerFindAdapter(ed).search('a.b', { matchCase: false, whole: false })).toBe(1);
    ed.destroy();
  });
});
