import { parseCsv } from '../io/delimited';
// Asystent AI: klient trzech rodzajów API (własny klucz użytkownika) i pomocnicze parsery odpowiedzi.
export type Provider = 'openai' | 'anthropic' | 'gemini';
export interface AiSettings { provider: Provider; baseUrl: string; model: string; key: string; consent: boolean }
export interface Msg { role: 'user' | 'assistant'; text: string }

export const DEFAULTS: Record<Provider, { label: string; baseUrl: string; model: string; hint: string }> = {
  openai: { label: 'OpenAI i zgodne (też lokalne: Ollama, LM Studio)', baseUrl: 'https://api.openai.com/v1', model: 'gpt-4o-mini', hint: 'Dla lokalnego modelu wpisz np. http://localhost:11434/v1 (Ollama) i dowolny klucz.' },
  anthropic: { label: 'Claude (Anthropic)', baseUrl: 'https://api.anthropic.com/v1', model: 'claude-sonnet-5-5', hint: 'Klucz z console.anthropic.com.' },
  gemini: { label: 'Gemini (Google)', baseUrl: 'https://generativelanguage.googleapis.com/v1beta', model: 'gemini-2.0-flash', hint: 'Klucz z aistudio.google.com.' },
};
export const defaultSettings = (): AiSettings => ({ provider: 'openai', baseUrl: DEFAULTS.openai.baseUrl, model: DEFAULTS.openai.model, key: '', consent: false });

// Trwałe ustawienia zawierają wyłącznie dostawcę, adres i model. Klucz oraz
// zgoda żyją w pamięci bieżącego procesu/strony i nie trafiają do Web Storage.
const AI_KEY = 'obp.ai.v1';
let activeSettings: AiSettings | undefined;
export function apiBase(raw: string): string {
  let u: URL;
  try { u = new URL(raw.trim()); } catch { throw new Error('Niepoprawny adres API.'); }
  const loopback = ['localhost', '127.0.0.1', '[::1]'].includes(u.hostname);
  if (!(u.protocol === 'https:' || (u.protocol === 'http:' && loopback)) || u.username || u.password || u.search || u.hash) {
    throw new Error('Adres API musi używać HTTPS (HTTP tylko dla localhost), bez loginu, hasła, parametrów i fragmentu.');
  }
  return u.href.replace(/\/+$/, '');
}
function publicSettings(s: AiSettings) {
  return { provider: s.provider, baseUrl: s.baseUrl, model: s.model };
}
export function loadAiSettings(): AiSettings {
  if (!activeSettings) {
    activeSettings = defaultSettings();
    try {
      const raw = localStorage.getItem(AI_KEY);
      const old = JSON.parse(raw ?? '{}');
      if (raw !== null) localStorage.removeItem(AI_KEY); // usuń również stare klucze i zgodę
      if (old && Object.prototype.hasOwnProperty.call(DEFAULTS, old.provider)) {
        const provider = old.provider as Provider;
        const baseUrl = apiBase(typeof old.baseUrl === 'string' ? old.baseUrl : DEFAULTS[provider].baseUrl);
        const model = typeof old.model === 'string' ? old.model : DEFAULTS[provider].model;
        activeSettings = { provider, baseUrl, model, key: '', consent: false };
        localStorage.setItem(AI_KEY, JSON.stringify(publicSettings(activeSettings)));
      }
    } catch { try { localStorage.removeItem(AI_KEY); } catch { /* magazyn niedostępny */ } }
  }
  return { ...activeSettings };
}
export function saveAiSettings(s: AiSettings): void {
  if (!Object.prototype.hasOwnProperty.call(DEFAULTS, s.provider)) throw new Error('Nieznany dostawca.');
  activeSettings = { ...s, baseUrl: apiBase(s.baseUrl) };
  try { localStorage.removeItem(AI_KEY); localStorage.setItem(AI_KEY, JSON.stringify(publicSettings(activeSettings))); } catch { /* ustawienia sesji działają bez magazynu */ }
}

export function buildRequest(s: AiSettings, system: string, msgs: Msg[]): { url: string; headers: Record<string, string>; body: unknown } {
  const base = apiBase(s.baseUrl);
  if (s.provider === 'anthropic') {
    return {
      url: `${base}/messages`,
      headers: { 'content-type': 'application/json', 'x-api-key': s.key, 'anthropic-version': '2023-06-01', 'anthropic-dangerous-direct-browser-access': 'true' },
      body: { model: s.model, max_tokens: 4096, system, messages: msgs.map((m) => ({ role: m.role, content: m.text })) },
    };
  }
  if (s.provider === 'gemini') {
    return {
      url: `${base}/models/${encodeURIComponent(s.model)}:generateContent`,
      headers: { 'content-type': 'application/json', 'x-goog-api-key': s.key },
      body: { systemInstruction: { parts: [{ text: system }] }, contents: msgs.map((m) => ({ role: m.role === 'assistant' ? 'model' : 'user', parts: [{ text: m.text }] })) },
    };
  }
  const headers: Record<string, string> = { 'content-type': 'application/json' };
  if (s.key) headers.authorization = `Bearer ${s.key}`;
  return { url: `${base}/chat/completions`, headers, body: { model: s.model, messages: [{ role: 'system', content: system }, ...msgs.map((m) => ({ role: m.role, content: m.text }))] } };
}

export interface ImgIn { mime: string; b64: string }
/** Jak ask(), ale z obrazami dołączonymi do ostatniej wiadomości użytkownika (zdjęcie/skan pisma). */
export async function askVision(s: AiSettings, system: string, text: string, imgs: ImgIn[], signal?: AbortSignal): Promise<string> {
  if (!s.consent) throw new Error('Najpierw zaznacz zgodę na wysyłanie treści do wybranego dostawcy.');
  if (!s.key && s.provider !== 'openai') throw new Error('Podaj klucz API w ustawieniach asystenta.');
  const base = apiBase(s.baseUrl);
  let url: string, headers: Record<string, string>, body: unknown;
  if (s.provider === 'anthropic') {
    url = `${base}/messages`;
    headers = { 'content-type': 'application/json', 'x-api-key': s.key, 'anthropic-version': '2023-06-01', 'anthropic-dangerous-direct-browser-access': 'true' };
    body = { model: s.model, max_tokens: 4096, system, messages: [{ role: 'user', content: [...imgs.map((i) => ({ type: 'image', source: { type: 'base64', media_type: i.mime, data: i.b64 } })), { type: 'text', text }] }] };
  } else if (s.provider === 'gemini') {
    url = `${base}/models/${encodeURIComponent(s.model)}:generateContent`;
    headers = { 'content-type': 'application/json', 'x-goog-api-key': s.key };
    body = { systemInstruction: { parts: [{ text: system }] }, contents: [{ role: 'user', parts: [...imgs.map((i) => ({ inline_data: { mime_type: i.mime, data: i.b64 } })), { text }] }] };
  } else {
    url = `${base}/chat/completions`; headers = { 'content-type': 'application/json' }; if (s.key) headers.authorization = `Bearer ${s.key}`;
    body = { model: s.model, messages: [{ role: 'system', content: system }, { role: 'user', content: [...imgs.map((i) => ({ type: 'image_url', image_url: { url: `data:${i.mime};base64,${i.b64}` } })), { type: 'text', text }] }] };
  }
  let res: Response;
  try { res = await fetch(url, { method: 'POST', redirect: 'error', headers, body: JSON.stringify(body), signal }); }
  catch (e) { if ((e as Error).name === 'AbortError') throw e; throw new Error(`Brak połączenia z ${new URL(url).host}.`); }
  const raw = await res.text(); let j: any = null; try { j = JSON.parse(raw); } catch { /* nie JSON */ }
  if (!res.ok) throw new Error(`Błąd ${res.status}: ${j?.error?.message ?? j?.error ?? raw.slice(0, 200)}`);
  const out = parseResponse(s.provider, j).trim(); if (!out) throw new Error('Pusta odpowiedź modelu.');
  return out;
}

export function parseResponse(p: Provider, j: any): string {
  if (p === 'anthropic') return (j?.content ?? []).map((c: any) => c?.text ?? '').join('');
  if (p === 'gemini') return (j?.candidates?.[0]?.content?.parts ?? []).map((c: any) => c?.text ?? '').join('');
  const c = j?.choices?.[0]?.message?.content;
  return typeof c === 'string' ? c : Array.isArray(c) ? c.map((x: any) => x?.text ?? '').join('') : '';
}

/** Asystent odpowiada w języku programu, a nie zawsze po polsku. */
export function inProgramLanguage(system: string): string {
  const i = (globalThis as { PakerI18n?: { lang?: string; names?: Record<string, string> } }).PakerI18n;
  const name = i?.lang && i.lang !== 'pl' ? i.names?.[i.lang] : undefined;
  return name ? system.replace('Odpowiadaj po polsku', `Odpowiadaj w języku: ${name}`)
    .replace('Projektujesz prezentacje po polsku', `Projektujesz prezentacje w języku: ${name}`)
    .replace('Kolumny po polsku', `Kolumny w języku: ${name}`) : system;
}
export async function ask(s: AiSettings, system: string, msgs: Msg[], signal?: AbortSignal): Promise<string> {
  if (!s.consent) throw new Error('Najpierw zaznacz zgodę na wysyłanie treści do wybranego dostawcy.');
  if (!s.key && s.provider !== 'openai') throw new Error('Podaj klucz API w ustawieniach asystenta.');
  const r = buildRequest(s, inProgramLanguage(system), msgs);
  let res: Response;
  try { res = await fetch(r.url, { method: 'POST', redirect: 'error', headers: r.headers, body: JSON.stringify(r.body), signal }); }
  catch (e) {
    if ((e as Error).name === 'AbortError') throw e;
    throw new Error(`Brak połączenia z ${new URL(r.url).host}. Sprawdź adres, internet i (dla modeli lokalnych) czy serwer zezwala na dostęp z przeglądarki (np. OLLAMA_ORIGINS=*).`);
  }
  const text = await res.text();
  let j: any = null; try { j = JSON.parse(text); } catch { /* nie JSON */ }
  if (!res.ok) throw new Error(`Błąd ${res.status}: ${j?.error?.message ?? j?.error ?? text.slice(0, 200)}`);
  const out = parseResponse(s.provider, j).trim();
  if (!out) throw new Error('Pusta odpowiedź modelu.');
  return out;
}

// ---------- pomocnicze: przekształcanie odpowiedzi ----------
const esc = (t: string) => t.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
const inline = (t: string) => esc(t).replace(/\*\*(.+?)\*\*/g, '<strong>$1</strong>').replace(/(^|[^*])\*(?!\s)(.+?)\*(?!\*)/g, '$1<em>$2</em>').replace(/`([^`]+)`/g, '<code>$1</code>');

/** Prosty Markdown → HTML (nagłówki, listy, pogrubienie/pochylenie, akapity). */
export function mdToHtml(md: string): string {
  const out: string[] = [];
  let list: 'ul' | 'ol' | null = null;
  const close = () => { if (list) { out.push(`</${list}>`); list = null; } };
  for (const raw of md.replace(/```[a-z]*\n?/gi, '').split('\n')) {
    const line = raw.trimEnd();
    let m: RegExpExecArray | null;
    if (!line.trim()) { close(); continue; }
    if ((m = /^(#{1,6})\s+(.*)$/.exec(line))) { close(); const n = Math.min(m[1].length, 3); out.push(`<h${n}>${inline(m[2])}</h${n}>`); }
    else if ((m = /^\s*[-*•]\s+(.*)$/.exec(line))) { if (list !== 'ul') { close(); out.push('<ul>'); list = 'ul'; } out.push(`<li><p>${inline(m[1])}</p></li>`); }
    else if ((m = /^\s*\d+[.)]\s+(.*)$/.exec(line))) { if (list !== 'ol') { close(); out.push('<ol>'); list = 'ol'; } out.push(`<li><p>${inline(m[1])}</p></li>`); }
    else { close(); out.push(`<p>${inline(line)}</p>`); }
  }
  close();
  return out.join('');
}

/** Wyciąga formułę arkusza (pierwsza linia zaczynająca się od „=”, także z bloku kodu). */
export function extractFormula(answer: string): string | null {
  for (const l of answer.replace(/`/g, '').split('\n')) { const t = l.trim(); const i = t.indexOf('='); if (t.startsWith('=')) return t; if (i > 0 && i < 4 && /^[A-Za-z]{1,3}\d*\s*:?\s*=/.test(t)) return t.slice(t.indexOf('=')); }
  return null;
}

/** Tabela z odpowiedzi (Markdown | a | b | albo TSV/CSV) → wiersze komórek. */
export function extractTable(answer: string): string[][] | null {
  const lines = answer.split(/\r\n?|\n/).filter(l => l.trim() && !/^\s*\x60{3}/.test(l));
  const md = lines.map(l=>l.trim()).filter(l => l.startsWith('|') && l.endsWith('|'));
  let rows: string[][];
  if (md.length >= 2) {
    rows = md.map(line => {
      const fields: string[] = [];
      let field = '';
      for (let i = 1; i < line.length; i++) {
        const ch = line[i];
        if (ch === '\\' && i + 1 < line.length - 1 && /[|\\]/.test(line[i+1])) field += line[++i];
        else if (ch === '|') { fields.push(field.trim()); field = ''; }
        else field += ch;
      }
      return fields;
    });
    if (rows[1].every(c => /^:?-+:?$/.test(c))) rows.splice(1,1);
  } else {
    const tab = lines.filter(l => l.includes('\t'));
    const data = tab.length >= 2 ? tab : lines.filter(l => /[;,]/.test(l) && !/[.!?]$/.test(l.trim()));
    rows = parseCsv(data.join('\n')).map(row => row.map(c => c.trim()));
    if (rows.some(row => row.length < 2)) return null;
  }
  return rows.length >= 2 ? rows : null;
}

/** Odpowiedź → plan slajdu: pierwsza linia jako tytuł, reszta jako punkty. */
export function extractSlides(answer: string): { title: string; bullets: string[] }[] {
  const slides: { title: string; bullets: string[] }[] = [];
  let cur: { title: string; bullets: string[] } | null = null;
  const clean = (t: string) => t.replace(/\*\*|__|`/g, '').trim();
  for (const raw of answer.replace(/```[a-z]*\n?/gi, '').split('\n')) {
    const l = raw.trimEnd(); if (!l.trim()) continue;
    let m: RegExpExecArray | null;
    if ((m = /^\s*#{1,6}\s+(.*)$/.exec(l)) || (m = /^\s*(?:slajd|slide)\s*\d*\s*[:.-]\s*(.*)$/i.exec(l)) || (m = /^\s*\d+[.)]\s+\*\*(.+?)\*\*:?\s*$/.exec(l))) { cur = { title: clean(m[1]), bullets: [] }; slides.push(cur); }
    else if ((m = /^\s*[-*•]\s+(.*)$/.exec(l)) || (m = /^\s*\d+[.)]\s+(.*)$/.exec(l))) { if (!cur) { cur = { title: 'Slajd', bullets: [] }; slides.push(cur); } cur.bullets.push(clean(m[1])); }
    else if (!cur) { cur = { title: clean(l), bullets: [] }; slides.push(cur); }
    else if (!cur.bullets.length && slides.length === 1 && false) { /* nieużywane */ }
    else cur.bullets.push(clean(l));
  }
  return slides;
}
