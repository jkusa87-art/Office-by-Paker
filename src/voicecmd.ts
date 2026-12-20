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
  text(said: string): void;
  onState?(on: boolean): void;
  hint: string;
}
export function createVoice(host: VoiceHost) {
  let on = false;
  let revision = 0;
  async function toggle() {
    if (on) { revision++; on = false; stopListening(); host.onState?.(false); return; }
    if (!speechInSupported()) { toast(host.root, 'Ta przeglądarka nie obsługuje rozpoznawania mowy. Użyj Chrome lub Edge.'); return; }
    const rev = ++revision;
    on = true; host.onState?.(true); toast(host.root, host.hint);
    let silent = 0;
    while (on && rev === revision) {
      let said = '';
      try { said = await listen(); } catch (e) { if (rev === revision && (e as Error).name !== 'AbortError') toast(host.root, (e as Error).message); break; }
      if (!on || rev !== revision) break;
      if (!said) { if (++silent > 8) { toast(host.root, 'Polecenia głosowe wyłączone (cisza).'); break; } continue; }
      silent = 0;
      const n = norm(said);
      if (/^(koniec|zakoncz|stop|wylacz)( dyktowani\w*| polecen\w*| mikrofon)?$/.test(n) || /koniec dyktowania/.test(n)) break;
      try { if (!host.command(n, said)) host.text(said); } catch (e) { toast(host.root, (e as Error).message); }
    }
    if (rev === revision) { on = false; stopListening(); host.onState?.(false); }
  }
  return { toggle, isOn: () => on };
}
