import { spokenCount, isWizardCommand, askUntilNext, listen, NEXT_INTRO, norm, speak, speechInSupported, splitNext, stopListening, stopSpeaking } from './speech';
import { toast } from './ui';

type Question = {
  id: string;
  prompt: () => string;
  separator?: string;
  words?: string;
  accept: (answer: string) => void | false;
};

export function guidedVoice(root: HTMLElement, bg: HTMLElement, questions: Question[],
  fill: (id: string, value: string) => void, finish: (alive: () => boolean) => Promise<void>) {
  const button = bg.querySelector<HTMLButtonElement>('[data-x=voice]')!;
  const status = bg.querySelector<HTMLElement>('.wiz-vstat')!;
  let session = 0, index = 0, active = false;
  let mic: HTMLButtonElement | null = null;
  let draft: string[] = [];
  const appended = new Map<string,{before:string; after:string}>();
  function stop() {
    session++;
    if (mic || active) stopListening();
    if (active) stopSpeaking();
    if (mic) { mic.classList.remove('rec'); mic.textContent = '🎤'; mic = null; }
    active = false;
    status.textContent = '';
    button.textContent = '🎙 Kreator głosowy';
  }
  function edited(id: string) {
    appended.delete(id);
    if (questions[index]?.id === id) draft = [];
  }
  bg.addEventListener('input', e => { stop(); edited((e.target as HTMLElement).id); });
  function checkedAnswer(id: string, text: string): string | null {
    const field = bg.querySelector<HTMLInputElement>('#' + id);
    if (!text || field?.type !== 'number') return text;
    if (/^(nic|nie wiem)$/.test(norm(text))) return '';
    const count = spokenCount(text);
    if (count !== null && count >= Number(field.min) && count <= Number(field.max)) return String(count);
    toast(root, 'Podaj liczbę całkowitą od ' + field.min + ' do ' + field.max + '.');
    return null;
  }
  async function single(id: string, b: HTMLButtonElement) {
    const cancel = mic === b;
    stop();
    if (cancel) return;
    const token = session;
    mic = b; b.classList.add('rec'); b.textContent = '⏺';
    try {
      let uncertain = false;
      const said = await listen('pl-PL', () => { uncertain = true; });
      if (token !== session || !bg.isConnected) return;
      if (!said) { toast(root, uncertain ? 'Powtórz odpowiedź.' : 'Nic nie usłyszałem.'); return; }
      const text = splitNext(said).text;
      if (!text || isWizardCommand(text)) return;
      const value = checkedAnswer(id,text);
      if (!value) return;
      fill(id,value);
      edited(id);
    } catch (e) { if (token === session) toast(root,(e as Error).message); }
    finally { if (token === session) stop(); }
  }
  button.addEventListener('click', async () => {
    if (active) { stop(); return; }
    if (!speechInSupported()) { toast(root,'Ta przeglądarka nie obsługuje rozpoznawania mowy. Użyj Chrome lub Edge.'); return; }
    stop();
    const token = session;
    const alive = () => token === session && bg.isConnected;
    active = true;
    button.textContent = '⏹ Zatrzymaj';
    try {
      if (!index && !draft.length) await speak(NEXT_INTRO);
      while (alive() && index < questions.length) {
        const q = questions[index];
        let command = '';
        const parts = await askUntilNext(q.prompt(), {
          alive, draft, words:q.words, status:t=>{ if (alive()) status.textContent = t; },
          onSilence:()=>{ command = 'zatrzymaj'; },
          interrupt:said=>{
            const n = norm(splitNext(said,q.words).text);
            if (!/^(stop|zatrzymaj|anuluj|cofnij fragment|wyczysc odpowiedz|powtorz( pytanie)?|wstecz|pomin)$/.test(n)) return false;
            command = n;
            return true;
          }
        });
        if (!alive()) return;
        if (command === 'stop' || command === 'zatrzymaj') return;
        if (command === 'anuluj') { appended.clear(); index = 0; draft = []; return; }
        if (command === 'cofnij fragment') { draft.pop(); continue; }
        if (command === 'wyczysc odpowiedz') { draft = []; continue; }
        if (command === 'powtorz pytanie' || command === 'powtorz') continue;
        if (command === 'wstecz') {
          if (index > 0) { index--; draft = []; }
          continue;
        }
        draft = [];
        const answer = checkedAnswer(q.id, parts.join(q.separator ?? ' '));
        if (answer === null) continue;
        // Correct a dictated addition without clearing earlier manual text.
        const area = bg.querySelector<HTMLTextAreaElement>('textarea#' + q.id);
        const previous = appended.get(q.id);
        if (answer && area && previous && area.value === previous.after) area.value = previous.before;
        const before = area?.value ?? '';
        if (q.accept(answer) === false) continue;
        if (area && answer) appended.set(q.id, {before, after:area.value});
        index++;
      }
      if (!alive()) return;
      index = 0;
      appended.clear();
      await finish(alive);
    } catch (e) { if (alive()) toast(root,(e as Error).message); }
    finally { if (token === session) stop(); }
  });
  return {stop,single};
}
