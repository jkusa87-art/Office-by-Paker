// Wspólna pętla poleceń głosowych: nasłuchuje wypowiedzi, rozpoznaje polecenia, a resztę przekazuje jako tekst (dyktowanie / wpisywanie danych).
import { toast } from './ui';
import { listen, stopListening, speechInSupported, norm } from './speech';

const WORDS: Record<string, number> = { zero: 0, jeden: 1, jedna: 1, jedno: 1, dwa: 2, dwie: 2, trzy: 3, cztery: 4, piec: 5, szesc: 6, siedem: 7, osiem: 8, dziewiec: 9, dziesiec: 10, jedenascie: 11, dwanascie: 12, trzynascie: 13, czternascie: 14, pietnascie: 15, szesnascie: 16, siedemnascie: 17, osiemnascie: 18, dziewietnascie: 19, dwadziescia: 20 };
/** Liczba z cyfr lub słowa („3”, „trzy”). */
export const toNum = (w: string): number | null => { const n = norm(w); if (/^\d+$/.test(n)) return Number(n); return n in WORDS ? WORDS[n] : null; };

export interface VoiceHost {
  root: HTMLElement;
  /** Zwraca true, jeśli wypowiedź była poleceniem. n = tekst znormalizowany (małe litery, bez ogonków). */
  command(n: string, said: string): boolean;
  /** Wypowiedź, która nie była poleceniem (dyktowanie / dane). */
  text(said: string, literal?: boolean): void;
  onState?(on: boolean): void;
  hint: string;
}
let releaseVoice: (() => void) | undefined;
export function createVoice(host: VoiceHost) {
  let on = false, session = 0;
  function stop() {
    if (!on) return;
    on = false; session++;
    window.removeEventListener('paker:leave', stop);
    if (releaseVoice === stop) { releaseVoice = undefined; stopListening(); }
    host.onState?.(false);
  }
  async function toggle() {
    if (on) { stop(); return; }
    if (!speechInSupported()) { toast(host.root, 'Ta przeglądarka nie obsługuje rozpoznawania mowy. Użyj Chrome lub Edge.'); return; }
    releaseVoice?.();
    releaseVoice = stop;
    const token = ++session;
    window.addEventListener('paker:leave', stop, {once:true});
    on = true; host.onState?.(true); toast(host.root, host.hint);
    let silent = 0;
    while (on && token === session) {
      let said = '';
      try {
        said = await listen('pl-PL', () => {
          if (token === session) toast(host.root, 'Niepewne rozpoznanie. Powtórz wypowiedź.');
        });
      } catch (e) { if (token === session) toast(host.root, (e as Error).message); break; }
      if (!on || token !== session) return;
      if (!said) { if (++silent > 8) { toast(host.root, 'Polecenia głosowe wyłączone (cisza).'); break; } continue; }
      silent = 0;
      const n = norm(said);
      if (/^(koniec|zakoncz|stop|wylacz)( dyktowani\w*| polecen\w*| mikrofon)?$/.test(n)) break;
      try {
        const literal = /^wpisz dosłownie\s+(.+)$/i.exec(said);
        if (literal) host.text(literal[1], true);
        else if (!host.command(n, said)) host.text(said);
      } catch (e) { toast(host.root, (e as Error).message); }
    }
    if (token === session) stop();
  }
  return { toggle, isOn: () => on };
}
