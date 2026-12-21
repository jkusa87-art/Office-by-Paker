import { askUntilNext, listen, NEXT_INTRO, norm, speak, speechInSupported, splitNext, stopListening, stopSpeaking } from './speech';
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
    if (questions[index]?.id === id) draft = [];
  }
  bg.addEventListener('input', e => { stop(); edited((e.target as HTMLElement).id); });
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
      if (!text || /^(stop|zatrzymaj|anuluj|pomin)$/.test(norm(text))) return;
      fill(id,text);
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
            if (!/^(stop|zatrzymaj|anuluj|cofnij fragment|wyczysc odpowiedz|powtorz pytanie|pomin)$/.test(n)) return false;
            command = n;
            return true;
          }
        });
        if (!alive()) return;
        if (command === 'stop' || command === 'zatrzymaj') return;
        if (command === 'anuluj') { index = 0; draft = []; return; }
        if (command === 'cofnij fragment') { draft.pop(); continue; }
        if (command === 'wyczysc odpowiedz') { draft = []; continue; }
        if (command === 'powtorz pytanie') continue;
        draft = [];
        if (q.accept(parts.join(q.separator ?? ' ')) === false) return;
        index++;
      }
      if (!alive()) return;
      index = 0;
      await finish(alive);
    } catch (e) { if (alive()) toast(root,(e as Error).message); }
    finally { if (token === session) stop(); }
  });
  return {stop,single};
}
