import { afterEach, expect, it, vi } from 'vitest';
import { Editor } from '@tiptap/core';
import { createExtensions } from '../src/writer/extensions';
import { toggleDictation } from '../src/writer/extras';
import { createVoice } from '../src/voicecmd';

const root = document.createElement('main');
let editor: Editor;
function simulate(words: string[], scores: number[] = []) {
  vi.stubGlobal('SpeechRecognition', class {
    onresult!: (e: unknown) => void;
    onend!: () => void;
    start() { queueMicrotask(() => {
      this.onresult({results:[[{transcript:words.shift() ?? 'stop',confidence:scores.shift() ?? 1}]]});
      this.onend();
    }); }
    abort() { this.onend(); }
  });
}
async function dictate(...words:string[]) {
  simulate(words);
  editor = new Editor({extensions:createExtensions(),content:'<p></p>'});
  await toggleDictation(root,editor);
  return editor.getHTML();
}
afterEach(() => {
  window.dispatchEvent(new Event('paker:leave'));
  editor?.destroy(); root.replaceChildren(); vi.unstubAllGlobals();
});

it('does not execute uncertain commands or interpret literal markup', async () => {
  simulate(['usuń','wpisz dosłownie stop','to jeszcze nie koniec dyktowania','stop'],[0.3]);
  const text = vi.fn(), command = vi.fn(()=>false);
  await createVoice({root,command,text,hint:'Test'}).toggle();
  expect(command).toHaveBeenCalledOnce();
  expect(text.mock.calls.map(c=>c[0])).toEqual(['stop','to jeszcze nie koniec dyktowania']);
  expect(await dictate('wpisz dosłownie <b>kropka</b>')).toContain('&lt;b&gt;kropka&lt;/b&gt;');
});
it('stops listening on leaving and rejects late results', async () => {
  simulate(['usuń']);
  const command = vi.fn(()=>true);
  const voice = createVoice({root,command,text:vi.fn(),hint:'Test'});
  const p = voice.toggle();
  window.dispatchEvent(new Event('paker:leave'));
  await p;
  expect(command).not.toHaveBeenCalled();
  expect(voice.isOn()).toBe(false);
});
it('distinguishes manual line breaks, paragraphs and punctuation', async () => {
  const html = await dictate('plan średnik test','nowa linia','drugi','nowy akapit','trzeci');
  expect(html).toContain('Plan; test<br>Drugi</p><p>Trzeci');
});
it('formats text and clears formatting by voice', async () => {
  const html = await dictate('indeks górny','test','indeks dolny','kolejny','wyczyść formatowanie','zakreśl','ostatni');
  expect(html).toContain('<sup>');
  expect(html).toContain('<sub>');
  expect(html).toContain('<mark');
});
it('creates task lists and separators', async () => {
  expect(await dictate('lista zadań','praca')).toContain('taskList');
  editor.destroy();
  expect(await dictate('linia pozioma')).toContain('<hr');
});
it('navigates and grows a table while rejecting oversized requests', async () => {
  const html = await dictate('tabela 99999 na 99999','tabela 2 na 2','dodaj wiersz','dodaj kolumnę','następna komórka','test','poprzednia komórka','opis');
  root.innerHTML=html;
  const table=root.querySelector('table')!;
  expect(table.rows).toHaveLength(3);
  expect(table.rows[0].cells).toHaveLength(3);
  expect(table.rows[0].cells[1].textContent).toBe('Test');
  expect(table.rows[0].cells[0].textContent).toBe('opis');
});
it('moves to both document edges', async () => {
  const html = await dictate('test','początek dokumentu','start','koniec dokumentu','finisz');
  expect(html).toContain('startTest finisz');
});
