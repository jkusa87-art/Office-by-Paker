import { afterEach, expect, it, vi } from 'vitest';
import { openTableWizard } from '../src/sheets/wizard';
import { openSlideWizard } from '../src/slides/wizard';

afterEach(() => { document.body.replaceChildren(); vi.unstubAllGlobals(); });
function setup(table = false) {
  const words: string[] = [];
  const apply = vi.fn();
  vi.stubGlobal('SpeechRecognition', class {
    onresult!: (e: unknown) => void;
    onend!: () => void;
    start() {
      queueMicrotask(() => {
        const transcript = words.shift() ?? '';
        this.onresult({results:[[{transcript,confidence:transcript === 'szum' ? .1 : .9}]]});
        this.onend();
      });
    }
    abort() { this.onend(); }
  });
  const root = document.body.appendChild(document.createElement('div'));
  if (table) openTableWizard(root,apply);
  else openSlideWizard(root,[{id:'a',name:'A'}],apply);
  const voice = root.querySelector<HTMLButtonElement>('[data-x=voice]')!;
  async function say(...parts: string[]) {
    words.push(...parts);
    voice.click();
    await vi.waitFor(()=>expect(voice.textContent).toContain('Kreator'));
  }
  return {say,apply,words};
}

it('silence pauses slides and preserves the partial topic', async()=>{
  const {say,apply}=setup();
  await say('Zabytki');
  expect(apply).not.toHaveBeenCalled();
  await say('Krakowa dalej','trzy dalej','dalej','dalej','nie dalej');
  expect(apply.mock.calls[0][0].title).toBe('Zabytki Krakowa');
});
it('resumes custom columns after a spoken pause', async()=>{
  const {say,apply}=setup(true);
  await say('własna dalej','Kod','zatrzymaj');
  expect(apply).not.toHaveBeenCalled();
  await say('Nazwa dalej','4 dalej','Katalog dalej');
  expect(apply.mock.calls[0][0].cols.map((c:any)=>c.name)).toEqual(['Kod','Nazwa']);
});
it('undoes a fragment and clears a mistaken answer',async()=>{
  const {say,apply}=setup();
  await say('Błąd','wyczyść odpowiedź','Sport','test','cofnij fragment','dalej','dalej','dalej','dalej','dalej');
  expect(apply.mock.calls[0][0].title).toBe('Sport');
});
it('does not split a compound header added to a preset',async()=>{
  const {say,apply}=setup(true);
  await say('lista klientów dalej','Imię i nazwisko dalej','5 dalej','dalej');
  expect(apply.mock.calls[0][0].cols.at(-1).name).toBe('Imię i nazwisko');
});
it('recognizes spoken row counts',async()=>{
  const {say,apply}=setup(true);
  await say('własna dalej','Kod dalej','dwadzieścia pięć wierszy dalej','dalej');
  expect(apply.mock.calls[0][0].emptyRows).toBe(25);
});
it.each(['anuluj','dalej','szum'])('protects the title against %s',async word=>{
  const {words}=setup(true);
  const input=document.querySelector<HTMLInputElement>('#t-title')!;
  input.value='Dane';
  words.push(word);
  const mic=input.parentElement!.querySelector('button')!;
  mic.click();
  await vi.waitFor(()=>expect(mic.textContent).toBe('🎤'));
  expect(input.value).toBe('Dane');
});
it('does not treat a positive response as negative because it contains nie',async()=>{
  const {say}=setup();
  const notes=document.querySelector<HTMLSelectElement>('#p-notes')!;
  await say('Podróże dalej','dalej','dalej','dalej','oczywiście koniecznie dalej');
  expect(notes.value).toBe('y');
});
it('manual changes supersede an unfinished voice draft',async()=>{
  const {say,apply}=setup();
  await say('Stary temat','zatrzymaj');
  const topic=document.querySelector<HTMLInputElement>('#p-topic')!;
  topic.value='Własny temat';
  topic.dispatchEvent(new Event('input',{bubbles:true}));
  await say('dalej','dalej','dalej','dalej','dalej');
  expect(apply.mock.calls[0][0].title).toBe('Własny temat');
});
it('cancel at the last question does not create a table',async()=>{
  const {say,apply}=setup(true);
  await say('własna dalej','Kod dalej','3 dalej','anuluj');
  expect(apply).not.toHaveBeenCalled();
});
it('preserves a manually chosen table and edited columns on skip',async()=>{
  const {say}=setup(true);
  const preset=document.querySelector<HTMLSelectElement>('#t-pre')!;
  preset.selectedIndex=1;
  const cols=document.querySelector<HTMLTextAreaElement>('#t-cols')!;
  cols.value='Nazwa, Kwota';
  await say('pomiń','stop');
  expect(cols.value).toBe('Nazwa, Kwota');
  expect(preset.selectedIndex).toBe(1);
});
it('splits dictated custom columns while preserving compound names',async()=>{
  const {say,apply}=setup(true);
  await say('własna dalej','Imię i nazwisko i Numer telefonu dalej','3 dalej','dalej');
  expect(apply.mock.calls[0][0].cols.map((c:any)=>c.name)).toEqual(['Imię i nazwisko','Numer telefonu']);
});
it('does not enter voice navigation as a slide topic',async()=>{
  const {words}=setup();
  const topic=document.querySelector<HTMLInputElement>('#p-topic')!;
  topic.value='Dane'; words.push('powtórz pytanie');
  const mic=topic.parentElement!.querySelector('button')!;
  mic.click(); await vi.waitFor(()=>expect(mic.textContent).toBe('🎤'));
  expect(topic.value).toBe('Dane');
});
it('returns to the previous question without mixing fields',async()=>{
  const {say,apply}=setup();
  await say('Sport dalej','błąd','wstecz','Historia dalej','trzy dalej','dalej','dalej','dalej');
  expect(apply.mock.calls[0][0].title).toBe('Historia');
  expect(apply.mock.calls[0][0].slides).toHaveLength(3);
});
it('repeats a question without adding the command to the topic',async()=>{
  const {say,apply}=setup();
  await say('Historia','powtórz','Polski dalej','dalej','dalej','dalej','dalej');
  expect(apply.mock.calls[0][0].title).toBe('Historia Polski');
});
it('retries missing custom columns without a manual restart',async()=>{
  const {say,apply}=setup(true);
  await say('własna dalej','dalej','Kod dalej','3 dalej','dalej');
  expect(apply.mock.calls[0]?.[0].cols[0].name).toBe('Kod');
});
it('understands hundreds in row counts',async()=>{
  const {say,apply}=setup(true);
  await say('własna dalej','Kod dalej','dwieście trzydzieści pięć wierszy dalej','dalej');
  expect(apply.mock.calls[0][0].emptyRows).toBe(235);
});
it.each(['-3','pięć i pół','12,5','501','dwa lub trzy','minus siedem','dużo'])('retries invalid row count %s',async bad=>{
  const {say,apply}=setup(true);
  await say('własna dalej','Kod dalej',bad+' dalej','zero dalej','Dane dalej');
  expect(apply.mock.calls[0][0].emptyRows).toBe(0);
});
it('does not silently clamp slide counts and resumes after pause',async()=>{
  const {say,apply}=setup();
  await say('Sport dalej','dwadzieścia jeden dalej','stop');
  await say('pięć dalej','dalej','dalej','dalej');
  expect(apply.mock.calls[0][0].slides).toHaveLength(5);
});
it('protects the previous number from invalid direct dictation',async()=>{
  const {words}=setup();
  const field=document.querySelector<HTMLInputElement>('#p-n')!;
  field.value='7'; words.push('zero');
  const mic=field.parentElement!.querySelector('button')!;
  mic.click(); await vi.waitFor(()=>expect(mic.textContent).toBe('🎤'));
  expect(field.value).toBe('7');
});
it('replaces only the last dictated details on going back',async()=>{
  const {say,apply}=setup();
  document.querySelector<HTMLTextAreaElement>('#p-det')!.value='Wstęp';
  await say('Sport dalej','trzy dalej','dalej','Stary punkt dalej','wstecz','Nowy punkt dalej','nie dalej');
  expect(apply.mock.calls[0][0].slides.map((s:any)=>s.title)).toEqual(['Wstęp','Nowy punkt','Slajd 3']);
});
it('keeps the slide count when the speaker does not know',async()=>{
  const {say,apply}=setup();
  await say('Sport dalej','nie wiem dalej','formalny dalej','dalej','nie dalej');
  expect(apply.mock.calls[0]?.[0].slides).toHaveLength(6);
});
it.each([['p-tone','1','nie rozumiem'],['p-notes','1','chyba'],['p-tone','3','formalny albo luźny']])('protects %s against unclear speech: %s %s',async(id,index,word)=>{
  const {words}=setup();
  const field=document.querySelector<HTMLSelectElement>('#'+id)!;
  field.selectedIndex=Number(index); words.push(word);
  const mic=field.parentElement!.querySelector('button')!;
  mic.click(); await vi.waitFor(()=>expect(mic.textContent).toBe('🎤'));
  expect(field.selectedIndex).toBe(Number(index));
});
it('retries unclear style and notes without advancing to creation',async()=>{
  const {say,apply}=setup();
  await say('Sport dalej','trzy dalej','jakiś dalej','edukacyjny dalej','Plan dalej','może dalej','stop');
  expect(apply).not.toHaveBeenCalled();
  await say('nie dalej');
  expect(apply.mock.calls[0][0].slides[0].title).toBe('Plan');
});
it('understands a request for no notes without the word nie',async()=>{
  const {say}=setup();
  const field=document.querySelector<HTMLSelectElement>('#p-notes')!;
  await say('Sport dalej','trzy dalej','formalny dalej','dalej','żadnych notatek dalej');
  expect(field.value).toBe('n');
});
