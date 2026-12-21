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

async function say(...words:string[]) {
  simulate(words);
  await toggleDictation(root,editor);
}
it('formats a single selected paragraph without touching its neighbors',async()=>{
  await dictate('pierwszy','nowy akapit','drugi','zaznacz akapit','pogrub','interlinia półtora','zwiększ wcięcie','odstęp po akapicie 12 punktów');
  const blocks=editor.getJSON().content!;
  expect(blocks[0].content![0].marks).toBeUndefined();
  expect(blocks[1].content![0].marks![0].type).toBe('bold');
  expect(blocks[1].attrs).toMatchObject({lineHeight:'1.5',spaceAfter:12});
  expect(blocks[1].attrs!.indentLeft).toBeGreaterThan(0);
  await say('początek akapitu');
  expect(editor.state.selection.$from.parentOffset).toBe(0);
  await say('koniec akapitu');
  expect(editor.state.selection.$from.parentOffset).toBe(5);
});
it('sets font and independently clears color and highlighting',async()=>{
  await dictate('test','zaznacz wszystko','rozmiar czcionki czternaście','czcionka times new roman','kolor czerwony','zakreśl');
  expect(editor.getHTML()).toContain('<mark');
  await say('domyślny kolor tekstu','usuń zakreślenie');
  expect(editor.getHTML()).not.toContain('<mark');
  expect(editor.getHTML()).not.toContain('color:');
  expect(editor.getHTML()).toContain('14pt');
  expect(editor.getHTML()).toContain('Times New Roman');
});
it('dictates whitespace, time and a block quotation',async()=>{
  await dictate('cytat blokowy','A','wstaw twardą spację','B','wstaw tabulator','wstaw godzinę');
  expect(editor.getHTML()).toContain('blockquote');
  expect(editor.getText()).toMatch(/A\u00a0B\t\d{1,2}:\d{2}/);
});
it('goes back to a merge placeholder and removes a link under cursor',async()=>{
  editor=new Editor({extensions:createExtensions(),content:'<p><a href="https://example.org">Link</a> [wpisz: A] [wpisz: B]</p>'});
  editor.commands.setTextSelection(2);
  await say('usuń łącze','poprzednie pole');
  expect(editor.getHTML()).not.toContain('href=');
  const {from,to}=editor.state.selection;
  expect(editor.state.doc.textBetween(from,to)).toBe('[wpisz: B]');
});
it('deletes a complete long word and respects paragraph boundaries',async()=>{
  await dictate('a'.repeat(90),'usuń ostatnie słowo');
  expect(editor.getText()).toBe('');
  await say('test','nowy akapit','usuń ostatnie słowo');
  expect(editor.state.doc.firstChild?.textContent).toBe('Test');
});
it('uses normal page breaks and does not split a table cell',async()=>{
  await dictate('tekst','nowa strona','drugi');
  expect(editor.getJSON().content!.map(n=>n.type)).toEqual(['paragraph','pageBreak','paragraph']);
  await say('tabela 2 na 2','nowa strona','przełącz nagłówek tabeli','test','wstaw wiersz powyżej','wstaw kolumnę po lewej');
  root.innerHTML=editor.getHTML();
  expect(root.querySelectorAll('[data-page-break]')).toHaveLength(1);
  const table=root.querySelector('table')!;
  expect(table.rows).toHaveLength(3);
  expect(table.querySelectorAll('th')).toHaveLength(0);
  expect(table.rows[1].cells[1].textContent).toBe('Test');
});
it('merges and splits the selected table cells',async()=>{
  await dictate('tabela 2 na 2');
  const positions:number[]=[];
  editor.state.doc.descendants((node,pos)=>{if(node.type.name==='tableCell')positions.push(pos);});
  editor.commands.setCellSelection({anchorCell:positions[0],headCell:positions[1]});
  await say('scal zaznaczone komórki');
  expect(editor.getHTML()).toContain('colspan="2"');
  await say('podziel komórkę');
  expect(editor.getHTML()).not.toContain('colspan="2"');
});
