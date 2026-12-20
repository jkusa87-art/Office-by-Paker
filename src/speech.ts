import { loadAiSettings, apiBase } from './ai/core';
type SR = { lang: string; processLocally: boolean; interimResults: boolean; maxAlternatives: number; continuous: boolean; start(): void; abort(): void; onresult: ((e: any) => void) | null; onerror: ((e: any) => void) | null; onend: (() => void) | null };
type SRCtor = { new(): SR; available?: (options: { langs: string[]; processLocally: boolean }) => Promise<string> };
const Ctor = (): SRCtor | null => (window as any).SpeechRecognition ?? (window as any).webkitSpeechRecognition ?? null;
const canRec = () => typeof navigator.mediaDevices?.getUserMedia === 'function' && typeof MediaRecorder !== 'undefined';
function audioSettings() {
  const s = loadAiSettings();
  return s.consent && s.audioConsent && s.key && (s.provider === 'openai' || s.provider === 'gemini') ? s : null;
}
export const speechInSupported = () => !!Ctor()?.available || (!!audioSettings() && canRec());
export const speechOutSupported = () => 'speechSynthesis' in window;
let session: AbortController | null = null;
export function stopListening() { session?.abort(); session = null; status(''); }
function cancelled(signal: AbortSignal) { if (signal.aborted) throw new DOMException('Przerwano.', 'AbortError'); }
function foreground() { return typeof document === 'undefined' || document.visibilityState !== 'hidden'; }
if (typeof document !== 'undefined') document.addEventListener('visibilitychange', () => { if (!foreground()) { stopListening(); stopSpeaking(); } });

export async function listen(lang = 'pl-PL'): Promise<string> {
  stopListening();
  if (!foreground()) throw new Error('Nasłuch jest dostępny tylko na pierwszym planie.');
  const ac = new AbortController(); session = ac;
  try {
    const s = audioSettings();
    if (s) {
      if (!canRec()) throw new Error('Nagrywanie niedostępne. Wpisz tekst ręcznie.');
      const said = await listenRec(s, ac.signal); cancelled(ac.signal); return said;
    }
    const C = Ctor();
    if (!C?.available || await C.available({ langs: [lang], processLocally: true }) !== 'available')
      throw new Error('Brak lokalnego rozpoznawania mowy dla tego języka. Wpisz tekst lub skonfiguruj osobno transkrypcję API.');
    cancelled(ac.signal);
    const said = await listenNative(C, lang, ac.signal); cancelled(ac.signal); return said;
  } finally { if (session === ac) session = null; }
}
function listenNative(C: SRCtor, lang: string, signal: AbortSignal): Promise<string> {
  return new Promise((resolve, reject) => {
    const r = new C();
    if (!('processLocally' in r)) { reject(new Error('Rozpoznawanie lokalne niedostępne.')); return; }
    r.processLocally = true; r.lang = lang; r.interimResults = false; r.maxAlternatives = 1; r.continuous = false;
    let got = '', ended = false;
    const finish = (error?: Error) => {
      if (ended) return; ended = true; clearTimeout(timer);
      signal.removeEventListener('abort', abort);
      r.onresult = r.onerror = r.onend = null;
      try { r.abort(); } catch { /* już zakończone */ }
      error ? reject(error) : resolve(signal.aborted ? '' : got);
    };
    const abort = () => finish();
    const timer = setTimeout(() => finish(), 30000);
    signal.addEventListener('abort', abort, { once: true });
    r.onresult = (e) => { got = Array.from(e.results as ArrayLike<any>).filter(x => x.isFinal === true).map(x => x[0]?.transcript ?? '').join(' ').trim(); };
    r.onerror = (e) => finish(e.error === 'no-speech' || e.error === 'aborted' ? undefined : new Error('Lokalne rozpoznawanie mowy: ' + e.error));
    r.onend = () => finish();
    try { if (signal.aborted) finish(); else r.start(); } catch (e) { finish(e as Error); }
  });
}
let pill: HTMLElement | null = null;
function status(t: string) {
  if (!t) { pill?.remove(); pill = null; return; }
  if (!pill) { pill = document.createElement('div'); pill.style.cssText = 'position:fixed;left:50%;bottom:28px;transform:translateX(-50%);background:#1f2937;color:#fff;padding:8px 16px;border-radius:20px;font:14px system-ui;z-index:99999;pointer-events:none'; pill.setAttribute('role','status'); document.body.appendChild(pill); }
  pill.textContent = t;
}
type AudioSettings = NonNullable<ReturnType<typeof audioSettings>>;
async function listenRec(s: AudioSettings, signal: AbortSignal): Promise<string> {
  const stream = await navigator.mediaDevices.getUserMedia({ audio: { echoCancellation: true, noiseSuppression: true } });
  let ctx: AudioContext | undefined;
  let mr: MediaRecorder | undefined;
  try {
    cancelled(signal);
    const AC = (window as any).AudioContext ?? (window as any).webkitAudioContext;
    const audio: AudioContext = new AC(); ctx = audio;
    const an = audio.createAnalyser(); an.fftSize = 1024; audio.createMediaStreamSource(stream).connect(an);
    void audio.resume();
    const buf = new Float32Array(an.fftSize);
    const recorder = new MediaRecorder(stream); mr = recorder;
    const chunks: Blob[] = [];
    recorder.ondataavailable = e => { if (e.data.size) chunks.push(e.data); };
    const blob = await new Promise<Blob>((resolve, reject) => {
      const t0 = Date.now(); let heard = false, lastVoice = t0; let timer: ReturnType<typeof setTimeout>;
      const finish = () => { clearTimeout(timer); if (recorder.state !== 'inactive') recorder.stop(); };
      const cleanup = () => { clearTimeout(timer); signal.removeEventListener('abort', finish); };
      recorder.onstop = () => { cleanup(); resolve(new Blob(heard && !signal.aborted ? chunks : [], { type: recorder.mimeType || 'audio/webm' })); };
      recorder.onerror = () => { cleanup(); reject(new Error('Błąd nagrywania.')); };
      const tick = () => {
        if (signal.aborted) return finish();
        an.getFloatTimeDomainData(buf);
        let sum = 0; for (const v of buf) sum += v*v;
        if (Math.sqrt(sum / buf.length) > 0.012) { heard = true; lastVoice = Date.now(); }
        const now = Date.now();
        if ((heard && now-lastVoice>1300) || (!heard && now-t0>9000) || now-t0>30000) return finish();
        timer = setTimeout(tick, 80);
      };
      signal.addEventListener('abort', finish, { once: true });
      try { recorder.start(); status('🎤 Nagrywam — transkrypcja przez wybrane API'); tick(); }
      catch (e) { cleanup(); reject(e); }
    });
    stream.getTracks().forEach(t => t.stop());
    if (signal.aborted || !blob.size) return '';
    status('⏳ Transkrypcja przez wybrane API…');
    return clean(await transcribe(blob, s, signal));
  } finally {
    if (mr && mr.state !== 'inactive') try { mr.stop(); } catch { /* zakończone */ }
    stream.getTracks().forEach(t => t.stop());
    if (ctx) void ctx.close().catch(() => {});
    if (session?.signal === signal) status('');
  }
}
const clean = (t: string) => t.replace(/\[[^\]]*\]|\*[^*]*\*/g, ' ').replace(/^\s*\([^)]*\)\s*$/, '').replace(/\s+/g, ' ').trim();

async function transcribe(blob: Blob, s: AudioSettings, signal: AbortSignal): Promise<string> {
  const base = apiBase(s.baseUrl);
  const check = () => {
    cancelled(signal);
    if (JSON.stringify(audioSettings()) !== JSON.stringify(s)) throw new Error('Zgoda lub ustawienia transkrypcji uległy zmianie.');
  };
  check();
  let res: Response;
  if (s.provider === 'gemini') {
    const b64 = await new Promise<string>((resolve, reject) => { const f = new FileReader(); f.onload = () => resolve(String(f.result).split(',')[1]); f.onerror = reject; f.readAsDataURL(blob); });
    check();
    res = await fetch(base + '/models/' + encodeURIComponent(s.model) + ':generateContent', { method: 'POST', redirect: 'error', signal, headers: { 'content-type': 'application/json', 'x-goog-api-key': s.key }, body: JSON.stringify({ contents: [{ role: 'user', parts: [{ inline_data: { mime_type: blob.type.split(';')[0], data: b64 } }, { text: 'Przepisz dokładnie wypowiedź, bez komentarzy.' }] }] }) });
  } else {
    const fd = new FormData(); fd.append('file', blob, 'mowa.webm'); fd.append('model', 'whisper-1');
    res = await fetch(base + '/audio/transcriptions', { method: 'POST', redirect: 'error', signal, headers: { authorization: 'Bearer ' + s.key }, body: fd });
  }
  check();
  if (!res.ok) throw new Error('Transkrypcja API nie powiodła się (' + res.status + '). Nie użyto innej usługi.');
  const j = await res.json(); check();
  return s.provider === 'gemini' ? (j?.candidates?.[0]?.content?.parts ?? []).map((c: { text?: string }) => c.text ?? '').join('') : String(j.text ?? '');
}

let finishSpeech: (() => void) | undefined;
export function stopSpeaking() { finishSpeech?.(); try { if (speechOutSupported()) speechSynthesis.cancel(); } catch { /* niedostępne */ } }
export function speak(text: string, lang = 'pl-PL'): Promise<void> {
  if (!speechOutSupported() || !foreground()) return Promise.resolve();
  const v = speechSynthesis.getVoices().find(x => x.localService === true && x.lang.toLowerCase().split('-')[0] === lang.toLowerCase().split('-')[0]);
  if (!v) return Promise.resolve();
  stopSpeaking(); stopListening();
  return new Promise(resolve => {
    const u = new SpeechSynthesisUtterance(text); u.lang = lang; u.voice = v;
    const finish = () => { clearTimeout(t); if (finishSpeech === finish) finishSpeech = undefined; resolve(); };
    const t = setTimeout(() => { speechSynthesis.cancel(); finish(); }, Math.max(2500, text.length * 110));
    finishSpeech = finish; u.onend = finish; u.onerror = finish;
    speechSynthesis.speak(u);
  });
}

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

// ---------- kreatory głosowe: „dalej” kończy odpowiedź, samo „dalej” pomija pytanie
export const NEXT_HINT = '„dalej” = następne, samo „dalej” = pomiń';
export const NEXT_INTRO = 'Po każdej odpowiedzi powiedz: dalej. Aby pominąć pytanie, powiedz samo: dalej.';
/** Odcina słowo kończące z końca wypowiedzi („Jan Kowalski, dalej.” → „Jan Kowalski”). Liczy się tylko ostatnie słowo. */
export function splitNext(said: string, words = 'dalej'): { text: string; next: boolean } {
  const m = new RegExp(`(^|[\\s,.;:!?…–-])(?:${words})[\\s.!?,…]*$`, 'i').exec(said);
  return m ? { text: said.slice(0, m.index).replace(/[\s,;:–-]+$/, '').trim(), next: true } : { text: said.trim(), next: false };
}
/**
 * Zbiera odpowiedź z kolejnych wypowiedzi, aż padnie „dalej”. Przerwy w mówieniu nie kończą odpowiedzi.
 * Po dłuższej ciszy przypomina o „dalej”, a potem i tak idzie dalej, żeby kreator nie utknął. Pusta lista = pominięte.
 */
export async function collectAnswer(hear: () => Promise<string>, o: { alive: () => boolean; heard?: (all: string) => void; remind?: (has: boolean) => Promise<void>; words?: string }): Promise<string[]> {
  const parts: string[] = [];
  for (let silent = 0; o.alive();) {
    const said = await hear(); if (!o.alive()) return [];
    if (!said.trim()) { if (++silent >= 4) break; if (silent === 2) await o.remind?.(parts.length > 0); continue; }
    silent = 0;
    const r = splitNext(said, o.words); if (r.text) parts.push(r.text);
    o.heard?.(parts.join(' '));
    if (r.next) break;
  }
  return o.alive() ? parts : [];
}
/** Pyta na głos i zbiera odpowiedź zakończoną słowem „dalej”. */
export async function askUntilNext(q: string, o: { alive: () => boolean; status: (t: string) => void; words?: string }): Promise<string[]> {
  o.status('🔊 ' + q); await speak(q); if (!o.alive()) return [];
  o.status(`🎤 Słucham… ${q} (${NEXT_HINT})`);
  return collectAnswer(() => listen(), {
    alive: o.alive, words: o.words,
    heard: (all) => o.status(all ? `Mam: „${all}” (${NEXT_HINT})` : `🎤 Słucham… ${q}`),
    remind: (has) => speak(has ? 'Powiedz: dalej, aby przejść do następnego pytania.' : 'Powiedz odpowiedź i słowo dalej, albo samo dalej, aby pominąć.'),
  });
}
