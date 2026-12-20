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

it('matches whole Unicode words without consuming spaces or changing captures', () => {
  const re = makeRegex('(kot)', {matchCase:false,whole:true,regex:true})!;
  const text = 'żkot kot kot_kot 🐈KOT kot2 kot';
  expect(text.replace(re,'[$1]')).toBe('żkot [kot] kot_kot 🐈[KOT] kot2 [kot]');
  expect(makeRegex('kot',{matchCase:false,whole:true})!.exec('🐈kot')?.index).toBe(2);
});

it('skips zero-length results on non-BMP characters', () => {
  const ed = new Editor({extensions:createExtensions(),content:'<p>🐈 kot</p>'});
  expect(writerFindAdapter(ed).search('(?=.)',{regex:true,whole:false,matchCase:true})).toBe(0);
  ed.destroy();
});

import { mountFindBar } from '../src/findbar';
it('starts at nearest hit, focuses replacement and reports invalid expressions', () => {
  const root = document.body.appendChild(document.createElement('div'));
  const ed = new Editor({extensions:createExtensions(),content:'<p>kot i kot</p>'});
  const bar = mountFindBar(root,writerFindAdapter(ed));
  bar.open();
  const q = root.querySelector<HTMLInputElement>('.fb-q')!;
  q.value = 'kot'; q.dispatchEvent(new Event('input'));
  expect(root.querySelector('.fb-count')?.textContent).toBe('1/2');
  bar.open(true);
  expect(document.activeElement).toBe(root.querySelector('.fb-r'));
  root.querySelector<HTMLButtonElement>('[data-a=regex]')!.click();
  q.value = '('; q.dispatchEvent(new Event('input'));
  expect(q.getAttribute('aria-invalid')).toBe('true');
  expect(root.querySelector<HTMLButtonElement>('[data-a=repall]')!.disabled).toBe(true);
  bar.close(); root.remove(); ed.destroy();
});
it('keeps lookahead captures and matches manual breaks without deleting inline images', () => {
  const ed = new Editor({extensions:createExtensions(),content:'<p>A12 zł<br>B</p>'});
  const ad = writerFindAdapter(ed), opts = {matchCase:false,whole:false,regex:true};
  expect(ad.search('(12)(?= zł)',opts)).toBe(1);
  ad.replaceAll('[$1]');
  expect(ed.getText()).toContain('A[12] zł');
  expect(ad.search('zł\\nB',opts)).toBe(1);
  ed.commands.setContent('<p>A<img src="data:image/png;base64,AA==" />B</p>');
  expect(ed.getHTML()).toContain('<img');
  ad.search('.',opts);
  ad.replaceAll('X');
  expect(ed.getHTML()).toContain('<img');
  ed.destroy();
});
