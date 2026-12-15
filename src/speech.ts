// Rozpoznawanie i synteza mowy przeglądarki (Web Speech API). Wymaga mikrofonu; w części przeglądarek/aplikacji może być niedostępne.
type SR = { lang: string; interimResults: boolean; maxAlternatives: number; continuous: boolean; start(): void; stop(): void; abort(): void; onresult: ((e: any) => void) | null; onerror: ((e: any) => void) | null; onend: (() => void) | null };
const Ctor = (): (new () => SR) | null => (window as any).SpeechRecognition ?? (window as any).webkitSpeechRecognition ?? null;
export const speechInSupported = () => !!Ctor();
export const speechOutSupported = () => 'speechSynthesis' in window;

let active: SR | null = null;
export function stopListening() { try { active?.abort(); } catch { /* nic */ } active = null; }

/** Nasłuchuje jednej wypowiedzi i zwraca rozpoznany tekst ('' gdy nic nie powiedziano). Rzuca błąd z czytelnym komunikatem. */
export function listen(lang = 'pl-PL'): Promise<string> {
  const C = Ctor();
  if (!C) return Promise.reject(new Error('Ta przeglądarka nie obsługuje rozpoznawania mowy. Użyj Chrome lub Edge albo wpisz tekst ręcznie.'));
  stopListening();
  return new Promise((resolve, reject) => {
    const r = new C(); active = r; r.lang = lang; r.interimResults = false; r.maxAlternatives = 1; r.continuous = false;
    let got = '', fail: Error | null = null;
    r.onresult = (e) => { got = Array.from(e.results as ArrayLike<any>).map((x) => x[0]?.transcript ?? '').join(' ').trim(); };
    r.onerror = (e) => {
      const m: Record<string, string> = { 'not-allowed': 'Brak zgody na mikrofon. Zezwól na dostęp do mikrofonu w ustawieniach przeglądarki.', 'service-not-allowed': 'Rozpoznawanie mowy jest zablokowane w tej przeglądarce.', network: 'Rozpoznawanie mowy wymaga połączenia z internetem.', 'audio-capture': 'Nie znaleziono mikrofonu.' };
      if (e.error !== 'no-speech' && e.error !== 'aborted') fail = new Error(m[e.error] ?? `Błąd rozpoznawania mowy: ${e.error}`);
    };
    r.onend = () => { if (active === r) active = null; fail ? reject(fail) : resolve(got); };
    try { r.start(); } catch (e) { reject(e as Error); }
  });
}

export function speak(text: string, lang = 'pl-PL'): Promise<void> {
  if (!speechOutSupported()) return Promise.resolve();
  return new Promise((res) => {
    const u = new SpeechSynthesisUtterance(text); u.lang = lang;
    const v = speechSynthesis.getVoices().find((x) => x.lang.toLowerCase().startsWith('pl')); if (v) u.voice = v;
    const t = setTimeout(res, Math.max(2500, text.length * 110));
    u.onend = () => { clearTimeout(t); res(); }; u.onerror = () => { clearTimeout(t); res(); };
    speechSynthesis.cancel(); speechSynthesis.speak(u);
  });
}
export const stopSpeaking = () => { try { speechSynthesis.cancel(); } catch { /* nic */ } };

export const norm = (t: string) => t.toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/ł/g, 'l').replace(/[^a-z0-9 ]/g, ' ').replace(/\s+/g, ' ').trim();
const MONTHS = ['stycznia', 'lutego', 'marca', 'kwietnia', 'maja', 'czerwca', 'lipca', 'sierpnia', 'wrzesnia', 'pazdziernika', 'listopada', 'grudnia'];
/** „20 grudnia”, „5 marca 2027” → data ISO (YYYY-MM-DD) albo null. */
export function parseSpokenDate(t: string, now = new Date()): string | null {
  const n = norm(t); const m = /(\d{1,2})\s+([a-z]+)(?:\s+(\d{4}))?/.exec(n); if (!m) return null;
  const mi = MONTHS.findIndex((x) => x.startsWith(m[2].slice(0, 4))); if (mi < 0) return null;
  let y = m[3] ? +m[3] : now.getFullYear(); const d = +m[1];
  if (!m[3] && new Date(y, mi, d) < new Date(now.getFullYear(), now.getMonth(), now.getDate())) y++;
  return `${y}-${String(mi + 1).padStart(2, '0')}-${String(d).padStart(2, '0')}`;
}
/** Wybiera opcję o największej liczbie wspólnych słów kluczowych z wypowiedzią. */
export function pickBest(t: string, opts: { value: string; keys: string }[]): string | null {
  const w = new Set(norm(t).split(' ').filter((x) => x.length > 2)); let best: string | null = null, bs = 0;
  for (const o of opts) { let sc = 0; for (const k of norm(o.keys).split(' ')) if (k.length > 2 && [...w].some((x) => x.startsWith(k.slice(0, 5)) || k.startsWith(x.slice(0, 5)))) sc++; if (sc > bs) { bs = sc; best = o.value; } }
  return best;
}
