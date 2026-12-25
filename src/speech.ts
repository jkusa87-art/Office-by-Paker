import { loadAiSettings, apiBase } from './ai/core';
// Rozpoznawanie i synteza mowy przeglądarki (Web Speech API). Wymaga mikrofonu; w części przeglądarek/aplikacji może być niedostępne.
type SR = { lang: string; interimResults: boolean; maxAlternatives: number; continuous: boolean; start(): void; stop(): void; abort(): void; onresult: ((e: any) => void) | null; onerror: ((e: any) => void) | null; onend: (() => void) | null };
const Ctor = (): (new () => SR) | null => (window as any).SpeechRecognition ?? (window as any).webkitSpeechRecognition ?? null;
const canRec = () => typeof navigator.mediaDevices?.getUserMedia === 'function' && !!(window as any).MediaRecorder;
export const speechInSupported = () => !!Ctor() || canRec();
export const speechOutSupported = () => 'speechSynthesis' in window;

let active: SR | null = null;
export function stopListening() {
  const prior = active;
  active = null;
  recording++;
  cancelCapture?.();
  cancelCapture = null;
  recStop?.();
  recStop = null;
  status('');
  try { prior?.abort(); } catch { /* already stopped */ }
}

// Po nieudanej próbie rozpoznawania przeglądarki do końca sesji nagrywamy i rozpoznajemy sami.
let useRec = false;

/** Nasłuchuje jednej wypowiedzi i zwraca rozpoznany tekst ('' gdy nic nie powiedziano). Rzuca błąd z czytelnym komunikatem. */
export async function listen(lang = 'pl-PL', uncertain?: () => void): Promise<string> {
  // W aplikacji desktopowej (Electron) rozpoznawanie przeglądarki nie działa, więc od razu nagrywamy.
  if (canRec() && (useRec || !Ctor() || !!(window as any).paker)) return listenRec();
  if (!Ctor()) throw new Error('Ta przeglądarka nie obsługuje rozpoznawania mowy. Użyj Chrome lub Edge albo wpisz tekst ręcznie.');
  const native = listenNative(lang, uncertain);
  const token = recording;
  try { return await native; }
  catch (e) {
    if (token !== recording) return '';
    const code = (e as Error & { code?: string }).code;
    if (code && /network|service-not-allowed/.test(code) && canRec()) { useRec = true; return listenRec(); }
    throw e;
  }
}

function listenNative(lang: string, uncertain?: () => void): Promise<string> {
  const C = Ctor()!;
  stopListening();
  return new Promise((resolve, reject) => {
    const r = new C(); active = r; recStop = () => resolve(''); r.lang = lang; r.interimResults = false; r.maxAlternatives = 1; r.continuous = false;
    let got = '', fail: Error | null = null;
    let lowConfidence = false;
    r.onresult = e => {
      const results = Array.from(e.results as ArrayLike<any>);
      // Some engines report zero when confidence is unavailable.
      lowConfidence = results.some(x => x[0]?.confidence > 0 && x[0].confidence < 0.55);
      got = results.map(x => x[0]?.transcript ?? '').join(' ').trim();
    };
    r.onerror = (e) => {
      if (active !== r) return;
      const m: Record<string, string> = { 'not-allowed': 'Brak zgody na mikrofon. Zezwól na dostęp do mikrofonu w ustawieniach przeglądarki.', 'service-not-allowed': 'Rozpoznawanie mowy jest zablokowane w tej przeglądarce.', network: 'Rozpoznawanie mowy wymaga połączenia z internetem.', 'audio-capture': 'Nie znaleziono mikrofonu.' };
      if (e.error !== 'no-speech' && e.error !== 'aborted') { fail = new Error(m[e.error] ?? `Błąd rozpoznawania mowy: ${e.error}`); (fail as Error & { code?: string }).code = e.error; }
      else got = '';
      r.onend?.();
    };
    r.onend = () => { if (active !== r) return resolve(''); active = null; recStop = null; if (!fail && uncertain && lowConfidence) { uncertain(); resolve(''); return; } fail ? reject(fail) : resolve(got); };
    try { r.start(); } catch (e) { active = null; recStop = null; reject(e as Error); }
  });
}

// ---- Zapasowe rozpoznawanie: nagranie z mikrofonu (z wykrywaniem ciszy) + transkrypcja przez Whisper (klucz AI) lub lokalnie w przeglądarce.
let pill: HTMLElement | null = null;
function status(t: string) {
  if (!t) { pill?.remove(); pill = null; return; }
  if (!pill) { pill = document.createElement('div'); pill.style.cssText = 'position:fixed;left:50%;bottom:28px;transform:translateX(-50%);background:#1f2937;color:#fff;padding:8px 16px;border-radius:20px;font:14px system-ui;z-index:99999;box-shadow:0 4px 16px #0005;pointer-events:none'; document.body.appendChild(pill); }
  pill.textContent = t;
}
let recStop: (() => void) | null = null;
let recording = 0;
let cancelCapture: (() => void) | null = null;
async function listenRec(): Promise<string> {
  stopListening();
  const token = recording;
  const controller = typeof AbortController === 'function' ? new AbortController() : undefined;
  const cancelled = new Promise<string>(resolve => {
    cancelCapture = () => { resolve(''); controller?.abort(); };
  });
  // Permission dialogs and local inference may not support cancellation.
  try { return await Promise.race([capture(token, controller?.signal), cancelled]); }
  finally { if (token === recording) cancelCapture = null; }
}

async function capture(token: number, signal?: AbortSignal): Promise<string> {
  let stream: MediaStream;
  try { stream = await navigator.mediaDevices.getUserMedia({ audio: { echoCancellation: true, noiseSuppression: true } }); }
  catch { if (token !== recording) return ''; throw new Error('Brak zgody na mikrofon albo nie znaleziono mikrofonu. Sprawdź ustawienia prywatności systemu (Mikrofon).'); }
  if (token !== recording) { stream.getTracks().forEach(t => t.stop()); return ''; }
  const AC = (window as any).AudioContext ?? (window as any).webkitAudioContext;
  let ctx: AudioContext | undefined;
  let heard = false;
  const chunks: Blob[] = [];
  let mr: MediaRecorder;
  try {
    ctx = new AC() as AudioContext; const an = ctx.createAnalyser(); an.fftSize = 1024; ctx.createMediaStreamSource(stream).connect(an);
    const buf = new Float32Array(an.fftSize);
    const bytes = typeof an.getFloatTimeDomainData === 'function' ? null : new Uint8Array(an.fftSize);
    mr = new MediaRecorder(stream);
    mr.ondataavailable = e => { if (e.data.size) chunks.push(e.data); };
    const t0 = Date.now(); let lastVoice = t0; let floor = Infinity, peak = -Infinity;
    await new Promise<void>((resolve, reject) => {
      let timer: ReturnType<typeof setTimeout>;
      let finished = false;
      const finish = (error?: Error) => {
        if (finished) return;
        finished = true;
        clearTimeout(timer);
        mr.onstop = mr.onerror = mr.ondataavailable = null;
        if (error) reject(error); else resolve();
      };
      recStop = () => finish();
      mr.onstop = () => finish();
      mr.onerror = () => finish(new Error('Błąd nagrywania. Sprawdź mikrofon i spróbuj ponownie.'));
      const tick = () => {
        if (finished) return;
        if (token !== recording) return finish();
        try {
          if (bytes) {
            an.getByteTimeDomainData(bytes);
            for (let i = 0; i < bytes.length; i++) buf[i] = (bytes[i] - 128) / 128;
          } else an.getFloatTimeDomainData(buf);
          let sum = 0; for (const v of buf) sum += v * v;
          const rms = Math.sqrt(sum / buf.length);
          // Poziom tła to najcichszy dotąd fragment; limit progu sprawia, że słychać też kogoś, kto mówi od pierwszej chwili.
          if (rms > 0) floor = Math.min(floor, rms);
          const thr = Math.min(0.03, Math.max(0.008, (floor === Infinity ? 0 : floor) * 2.5));
          if (rms > thr) {
            const now = Date.now();
            // Ignore isolated clicks, but retain the start of the utterance in the recording.
            if (heard || now - peak <= 240) { heard = true; lastVoice = now; }
            peak = now;
          }
          const el = Date.now() - t0;
          if ((heard && Date.now() - lastVoice > 1550) || (!heard && el > 9000) || el > 30000) {
            // Wait for the final dataavailable event, but never block on a missing stop.
            timer = setTimeout(() => finish(new Error('Nie udało się zakończyć nagrania. Spróbuj ponownie.')), 4000);
            if (mr.state !== 'inactive') mr.stop();
            return;
          }
          timer = setTimeout(tick, 40);
        } catch { finish(new Error('Błąd nagrywania. Sprawdź mikrofon.')); }
      };
      ctx?.resume?.()?.catch(() => finish(new Error('Nie udało się uruchomić mikrofonu.')));
      mr.start();
      if (!finished) status('🎤 Mów… (nagrywam)');
      tick();
    });
  } finally {
    if (token === recording) { recStop = null; status(''); }
    stream.getTracks().forEach(t => t.stop());
    void ctx?.close();
  }
  if (token !== recording || !heard) return '';
  if (!chunks.length) throw new Error('Nagranie jest puste. Sprawdź mikrofon i spróbuj ponownie.');
  status('⏳ Rozpoznaję…');
  try {
    const text = await transcribe(new Blob(chunks, { type: mr.mimeType || 'audio/webm' }), token, signal);
    return token === recording ? clean(text) : '';
  } catch (error) {
    if (token !== recording) return '';
    throw error;
  }
  finally { if (token === recording) status(''); }
}

// Modele mowy opisują odgłosy w nawiasach („[muzyka]”, „*kaszel*”): to nie są wypowiedziane słowa.
const clean = (t: string) => t.replace(/\[[^\]]*\]|\*[^*]*\*/g, ' ').replace(/^\s*\([^)]*\)\s*$/, '').replace(/\s+/g, ' ').trim();

async function transcribe(blob: Blob, token: number, signal?: AbortSignal): Promise<string> {
  const s = loadAiSettings();
  if (s?.consent && s.key) {
    try {
      const base = apiBase(s.baseUrl);
      if (s.provider === 'gemini') {
        const b64 = await new Promise<string>((resolve, reject) => {
          const f = new FileReader();
          f.onload = () => resolve(String(f.result).split(',')[1]);
          f.onerror = f.onabort = () => reject(f.error ?? new Error('Błąd odczytu nagrania'));
          f.readAsDataURL(blob);
        });
        if (token !== recording) return '';
        const res = await fetch(`${base}/models/${encodeURIComponent(s.model)}:generateContent`, { method: 'POST', signal, redirect: 'error', headers: { 'content-type': 'application/json', 'x-goog-api-key': s.key }, body: JSON.stringify({ contents: [{ role: 'user', parts: [{ inline_data: { mime_type: blob.type.split(';')[0], data: b64 } }, { text: 'Przepisz dokładnie, co zostało powiedziane po polsku. Zwróć tylko tekst, bez komentarzy. Jeśli nic nie słychać, zwróć pusty tekst.' }] }] }) });
        if (res.ok) { const j = await res.json(); return (j?.candidates?.[0]?.content?.parts ?? []).map((c: { text?: string }) => c.text ?? '').join(''); }
      } else if (s.provider === 'openai') {
        const extensions: Record<string,string> = { 'audio/mp4':'mp4', 'audio/x-m4a':'m4a', 'audio/ogg':'ogg', 'audio/wav':'wav', 'audio/mpeg':'mp3' };
        const ext = extensions[blob.type.split(';')[0]] ?? 'webm';
        const fd = new FormData(); fd.append('file', blob, 'mowa.' + ext); fd.append('model', 'whisper-1'); fd.append('language', 'pl');
        const res = await fetch(`${base}/audio/transcriptions`, { method: 'POST', signal, redirect: 'error', headers: { authorization: `Bearer ${s.key}` }, body: fd });
        if (res.ok) { const j = await res.json(); return String(j.text ?? ''); }
      }
    } catch { /* spróbujemy lokalnie */ }
  }
  return token === recording ? transcribeLocal(blob, token) : '';
}

let asr: Promise<(a: Float32Array, o: object) => Promise<{ text: string }>> | null = null;
async function transcribeLocal(blob: Blob, token: number): Promise<string> {
  const AC = (window as any).AudioContext ?? (window as any).webkitAudioContext;
  const c = new AC();
  let dec: AudioBuffer;
  try { dec = await c.decodeAudioData(await blob.arrayBuffer()); }
  finally { void c.close(); }
  if (token !== recording) return '';
  const off = new OfflineAudioContext(1, Math.max(1, Math.ceil(dec.duration * 16000)), 16000);
  const src = off.createBufferSource(); src.buffer = dec; src.connect(off.destination); src.start();
  const pcm = (await off.startRendering()).getChannelData(0);
  if (token !== recording) return '';
  if (!asr) {
    status('⏳ Pierwsze użycie: pobieram model rozpoznawania mowy (ok. 80 MB)…');
    asr = (async () => {
      const mod = await (new Function('u', 'return import(u)') as (u: string) => Promise<any>)('https://cdn.jsdelivr.net/npm/@huggingface/transformers@3/+esm');
      return await mod.pipeline('automatic-speech-recognition', 'Xenova/whisper-base', { dtype: 'q8', progress_callback: (p: { status?: string; progress?: number }) => { if (token === recording && p.status === 'progress' && p.progress != null) status(`⏳ Pobieram model mowy… ${Math.round(p.progress)}%`); } });
    })();
    asr.catch(() => { asr = null; });
  }
  let pipe; try { pipe = await asr; } catch { throw new Error('Nie udało się pobrać modelu rozpoznawania mowy (potrzebny internet przy pierwszym użyciu). Możesz też podać klucz OpenAI/Gemini w ustawieniach Asystenta AI.'); }
  if (token !== recording) return '';
  status('⏳ Rozpoznaję…');
  const out = await pipe(pcm, { language: 'polish', task: 'transcribe' });
  return out.text ?? '';
}

let finishSpeech: (() => void) | undefined;

export function stopSpeaking() {
  finishSpeech?.();
  try { speechSynthesis.cancel(); } catch { /* unavailable */ }
}

export async function speak(text: string, lang = 'pl-PL'): Promise<void> {
  if (!speechOutSupported() || !text.trim()) return;
  stopSpeaking();
  return new Promise<void>((resolve) => {
    const finish = () => {
      clearTimeout(timer);
      if (finishSpeech === finish) finishSpeech = undefined;
      resolve();
    };
    const timer = setTimeout(stopSpeaking, Math.max(2500, text.length * 110));
    finishSpeech = finish;
    try {
      const u = new SpeechSynthesisUtterance(text);
      u.lang = lang;
      const voices = speechSynthesis.getVoices();
      const locale = lang.toLowerCase().replace('_', '-');
      const language = locale.split('-')[0];
      const voice = voices.find(v => v.lang.toLowerCase().replace('_', '-') === locale)
        ?? voices.find(v => v.lang.toLowerCase().split(/[-_]/)[0] === language);
      if (voice) u.voice = voice;
      u.onend = u.onerror = finish;
      speechSynthesis.speak(u);
    } catch { finish(); }
  });
}

export const norm = (t: string) => t.toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/ł/g, 'l').replace(/[^a-z0-9 ]/g, ' ').replace(/\s+/g, ' ').trim();
const MONTHS = ['stycznia', 'lutego', 'marca', 'kwietnia', 'maja', 'czerwca', 'lipca', 'sierpnia', 'wrzesnia', 'pazdziernika', 'listopada', 'grudnia'];
const monthNames = 'styczen luty marzec kwiecien maj czerwiec lipiec sierpien wrzesien pazdziernik listopad grudzien'.split(' ');
const cardinalUnits = 'zero jeden dwa trzy cztery piec szesc siedem osiem dziewiec dziesiec jedenascie dwanascie trzynascie czternascie pietnascie szesnascie siedemnascie osiemnascie dziewietnascie'.split(' ');
const cardinalTens = 'dwadziescia trzydziesci czterdziesci piecdziesiat szescdziesiat siedemdziesiat osiemdziesiat dziewiecdziesiat'.split(' ');
const ordinalUnits = 'zero pierwszy drugi trzeci czwarty piaty szosty siodmy osmy dziewiaty dziesiaty jedenasty dwunasty trzynasty czternasty pietnasty szesnasty siedemnasty osiemnasty dziewietnasty'.split(' ');
const ordinalTens = 'dwudziesty trzydziesty czterdziesty piecdziesiaty szescdziesiaty siedemdziesiaty osiemdziesiaty dziewiecdziesiaty'.split(' ');

export function spokenCount(text: string): number | null {
  if (/[-\u2212\u2013\u2014]|\d\s*[.,]\s*\d/.test(text)) return null;
  const words = norm(text).replace(/\b(jedna|jedno)\b/g, 'jeden').replace(/\bdwie\b/g, 'dwa')
    .split(' ').filter(w => !/^(prosze|przygotuj|chce|poprosze|dodaj|utworz|zrob|niech|bedzie|pustych|puste|pusty|wierszy|wiersze|wiersz|slajdow|slajdy|slajd|z|trescia)$/.test(w));
  if (words.length === 1 && /^\d+$/.test(words[0])) {
    const n = Number(words[0]);
    return Number.isSafeInteger(n) ? n : null;
  }
  if (words.length === 1 && words[0] === 'zero') return 0;
  const hundreds = ['sto','dwiescie','trzysta','czterysta','piecset','szescset','siedemset','osiemset','dziewiecset'];
  const base = (hundreds.indexOf(words[0]) + 1) * 100;
  if (base) words.shift();
  if (!words.length) return base || null;
  if (!cardinalUnits.includes(words[0]) && !cardinalTens.includes(words[0])) return null;
  const tail = spokenNumber(words);
  return tail === null ? null : base + tail;
}

function spokenNumber(words: string[]): number | null {
  if (words.length < 1 || words.length > 2) return null;
  const cardinal = cardinalUnits.includes(words[0]) || cardinalTens.includes(words[0]);
  const units = cardinal ? cardinalUnits : ordinalUnits;
  const [first, second] = cardinal ? words : words.map(word => word.replace(/^(drug|trzec)iego$/, '$1i').replace(/ego$/, 'y'));
  const unit = units.indexOf(first);
  if (unit > 0 && !second) return unit;
  const tens = (cardinal ? cardinalTens : ordinalTens).indexOf(first);
  if (tens < 0) return null;
  const last = second ? units.indexOf(second) : 0;
  if (last < 0 || last > 9 || (second && !last)) return null;
  return (tens + 2) * 10 + last;
}

export function spokenToday(text: string): boolean {
  return /^(?:(?:na |z )?(?:dzis|dzisiaj)|(?:data )?(?:dzisiejsza|obecna|aktualna)(?: dat[ae])?|z dzisiejsza data)$/.test(norm(text));
}

/** „20 grudnia”, „5 marca 2027” → data ISO (YYYY-MM-DD) albo null. */
export function parseSpokenDate(t: string, now = new Date()): string | null {
  const iso = (y: number, m: number, d: number) => [y, String(m).padStart(2, '0'), String(d).padStart(2, '0')].join('-');
  let n = norm(t).replace(/^(?:z dnia|w dniu|dnia|na dzien|data z dnia) /, '');
  if (spokenToday(n)) return iso(now.getFullYear(), now.getMonth() + 1, now.getDate());
  n = n.replace(/^na (jutro|pojutrze)$/, '$1').replace(/^po jutrze$/, 'pojutrze');
  const boundary = /^(poczatek|koniec|pierwszy dzien|ostatni dzien) (?:(tego|biezacego|przyszlego|nastepnego|poprzedniego|zeszlego) )?(miesiaca|kwartalu|roku)$/.exec(n);
  if (boundary) {
    const span = boundary[3] === 'roku' ? 12 : boundary[3] === 'kwartalu' ? 3 : 1;
    const shift = /^(przyszlego|nastepnego)$/.test(boundary[2]) ? 1 : /^(poprzedniego|zeszlego)$/.test(boundary[2]) ? -1 : 0;
    const end = boundary[1] === 'koniec' || boundary[1] === 'ostatni dzien';
    const month = (Math.floor(now.getMonth() / span) + shift + Number(end)) * span;
    const date = new Date(now.getFullYear(), month, end ? 0 : 1);
    return iso(date.getFullYear(), date.getMonth() + 1, date.getDate());
  }
  const qualified = /^(.+) (tego|biezacego|przyszlego|nastepnego|zeszlego|poprzedniego) roku$/.exec(n);
  if (qualified) {
    const delta = /^(przyszlego|nastepnego)$/.test(qualified[2]) ? 1 : /^(zeszlego|poprzedniego)$/.test(qualified[2]) ? -1 : 0;
    n = qualified[1] + ' ' + (now.getFullYear() + delta);
  }
  if (!/^za /.test(n)) n = n.replace(/ (roku|rok|r)$/, '');
  n = n.replace(/^(\d{4}) (\d{1,2}) (\d{1,2})$/, '$3 $2 $1');
  const spokenYear = / (?:dwa tysiace (.+)|dwutysieczn(?:y|ego))$/.exec(n);
  if (spokenYear) {
    const suffix = spokenYear[1] ? spokenNumber(spokenYear[1].split(' ')) : 0;
    if (suffix === null) return null;
    n = n.slice(0, spokenYear.index) + ' ' + (2000 + suffix);
  }

  const weekday = /^(?:w |we |na )?(?:(?:najblizsz[ya]|ostatnia?|zeszl[ya]|minion[ya]) )?(poniedzialek|wtorek|sroda|srode|czwartek|piatek|sobota|sobote|niedziela|niedziele)$/.exec(n);
  if (weekday) {
    const day = ['niedziel','poniedzial','wtor','srod','czwart','piat','sobot'].findIndex(prefix => weekday[1].startsWith(prefix));
    const date = new Date(now);
    const past = /(?:^| )(?:ostatni|zeszl|minion)/.test(n);
    const difference = past ? -((now.getDay() - day + 7) % 7 || 7) : ((day - now.getDay() + 7) % 7 || 7);
    date.setDate(now.getDate() + difference);
    return iso(date.getFullYear(), date.getMonth() + 1, date.getDate());
  }
  n = n.replace(/^za pol roku$/, 'za 6 miesiecy').replace(/^pol roku temu$/, '6 miesiecy temu')
    .replace(/^za poltora roku$/, 'za 18 miesiecy').replace(/^poltora roku temu$/, '18 miesiecy temu');
  const months = /^(?:za (.+)|(.+) temu)$/.exec(n);
  if (months) {
    const unit = /^(?:(.+) )?(miesiac|miesiace|miesiecy|rok|lata|lat)$/.exec(months[1] || months[2]);
    if (unit) {
      const count = unit[1] ? (/^\d{1,2}$/.test(unit[1]) ? Number(unit[1]) : spokenNumber(unit[1].split(' '))) : /^(miesiac|rok)$/.test(unit[2]) ? 1 : 0;
      if (!count) return null;
      const date = new Date(now.getFullYear(), now.getMonth() + (months[1] ? count : -count) * (unit[2].startsWith('mies') ? 1 : 12), 1);
      const last = new Date(date.getFullYear(), date.getMonth() + 1, 0).getDate();
      return iso(date.getFullYear(), date.getMonth() + 1, Math.min(last, now.getDate()));
    }
  }
  const relative = /^(?:za (.+)|(.+) temu)$/.exec(n);
  if (relative) {
    const phrase = relative[1] || relative[2];
    const unit = /^(?:(.+) )?(dzien|dni|tydzien|tygodnie|tygodni)$/.exec(phrase);
    if (!unit) return null;
    const count = unit[1] == null ? (/^(dzien|tydzien)$/.test(unit[2]) ? 1 : null)
      : /^\d{1,3}$/.test(unit[1]) ? Number(unit[1])
      : cardinalUnits.includes(unit[1].split(' ')[0]) || cardinalTens.includes(unit[1].split(' ')[0])
        ? spokenNumber(unit[1].split(' ')) : null;
    if (!count) return null;
    const date = new Date(now);
    date.setDate(now.getDate() + count * (unit[2].startsWith('ty') ? 7 : 1) * (relative[1] ? 1 : -1));
    return iso(date.getFullYear(), date.getMonth() + 1, date.getDate());
  }
  if (['jutro', 'pojutrze', 'wczoraj', 'przedwczoraj', 'przed wczoraj'].includes(n)) {
    const date = new Date(now);
    date.setDate(now.getDate() + (n === 'jutro' ? 1 : n === 'pojutrze' ? 2 : n === 'wczoraj' ? -1 : -2));
    return iso(date.getFullYear(), date.getMonth() + 1, date.getDate());
  }
  const parts = n.split(' ');
  const year = /^\d{4}$/.test(parts[parts.length - 1]) ? Number(parts.pop()) : undefined;
  const month = parts.pop() ?? '';
  const m = /^\d{1,2}$/.test(month) ? Number(month) : Math.max(MONTHS.indexOf(month), monthNames.indexOf(month)) + 1;
  if (!m || m > 12 || !parts.length) return null;
  const d = parts.length === 1 && /^\d{1,2}$/.test(parts[0]) ? Number(parts[0]) : spokenNumber(parts);
  if (!d) return null;
  let y = year ?? now.getFullYear();
  if (year === undefined && (m < now.getMonth() + 1 || (m === now.getMonth() + 1 && d < now.getDate()))) y++;
  if (y < 1000 || d < 1 || d > new Date(y, m, 0).getDate()) return null;
  return iso(y, m, d);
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
export function isWizardCommand(text: string): boolean {
  return /^(stop|zatrzymaj|anuluj|pomin|wstecz|powtorz( pytanie)?|odczytaj (dane|odpowiedz)|cofnij (fragment|zmiane)|ponow zmiane|wyczysc odpowiedz)$/.test(norm(text));
}

/** Odcina słowo kończące z końca wypowiedzi („Jan Kowalski, dalej.” → „Jan Kowalski”). Liczy się tylko ostatnie słowo. */
export function splitNext(said: string, words = 'dalej'): { text: string; next: boolean } {
  const m = new RegExp(`(^|[\\s,.;:!?…–-])(?:${words})[\\s.!?,…]*$`, 'i').exec(said);
  return m ? { text: said.slice(0, m.index).replace(/[\s,;:–-]+$/, '').trim(), next: true } : { text: said.trim(), next: false };
}
/**
 * Zbiera odpowiedź z kolejnych wypowiedzi, aż padnie „dalej”. Przerwy w mówieniu nie kończą odpowiedzi.
 * Po dłuższej ciszy przypomina o „dalej”, a potem i tak idzie dalej, żeby kreator nie utknął. Pusta lista = pominięte.
 */
export async function collectAnswer(hear: () => Promise<string>, o: { alive: () => boolean; heard?: (all: string) => void; remind?: (has: boolean) => Promise<void>; words?: string; interrupt?: (said: string) => boolean; draft?: string[]; onSilence?: () => void }): Promise<string[]> {
  const parts = o.draft ?? [];
  for (let silent = 0; o.alive();) {
    const said = await hear(); if (!o.alive()) return [];
    if (!said.trim()) { if (++silent >= 4) { o.onSilence?.(); break; } if (silent === 2) await o.remind?.(parts.length > 0); continue; }
    silent = 0;
    if (o.interrupt?.(said)) return [];
    const r = splitNext(said, o.words); if (r.text) parts.push(r.text);
    o.heard?.(parts.join(' '));
    if (r.next) break;
  }
  return o.alive() ? parts : [];
}
/** Pyta na głos i zbiera odpowiedź zakończoną słowem „dalej”. */
export async function askUntilNext(q: string, o: { alive: () => boolean; status: (t: string) => void; words?: string; interrupt?: (said: string) => boolean; draft?: string[]; onSilence?: () => void }): Promise<string[]> {
  o.status('🔊 ' + q); await speak(q); if (!o.alive()) return [];
  o.status(`🎤 Słucham… ${q} (${NEXT_HINT})`);
  return collectAnswer(async () => {
    let retry = false;
    const text = await listen('pl-PL', () => { retry = true; });
    if (retry && o.alive()) {
      const message = 'Nie mam pewności, czy dobrze słyszę. Powtórz ostatni fragment.';
      o.status(message);
      await speak(message);
      if (o.alive()) o.status('🎤 ' + q);
    }
    return text;
  }, {
    alive: o.alive, words: o.words, interrupt: o.interrupt, draft: o.draft, onSilence: o.onSilence,
    heard: (all) => o.status(all ? `Mam: „${all}” (${NEXT_HINT})` : `🎤 Słucham… ${q}`),
    remind: (has) => speak(has ? 'Powiedz: dalej, aby przejść do następnego pytania.' : 'Powiedz odpowiedź i słowo dalej, albo samo dalej, aby pominąć.'),
  });
}
