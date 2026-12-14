// Panel asystenta AI (przypięty z prawej strony). Klucz API i ustawienia zostają tylko na tym urządzeniu.
import { AiSettings, DEFAULTS, Msg, Provider, ask, defaultSettings } from './core';
import { esc } from '../io/util';
import { toast } from '../ui';

const KEY = 'obp.ai.v1';
export interface AiAction { label: string; run: (answer: string) => void; show?: (answer: string) => boolean }
export interface AiHost {
  app: 'dokumenty' | 'tabele' | 'prezentacje';
  system: string;
  /** Zaznaczony fragment (może być pusty) i cały dokument jako tekst. */
  context: () => { selection: string; document: string };
  actions: AiAction[];
  quick: { label: string; prompt: string }[];
  placeholder: string;
}

const load = (): AiSettings => { try { return { ...defaultSettings(), ...JSON.parse(localStorage.getItem(KEY) ?? '{}') }; } catch { return defaultSettings(); } };
const save = (s: AiSettings) => { try { localStorage.setItem(KEY, JSON.stringify(s)); } catch { /* brak miejsca */ } };

export function mountAiPanel(root: HTMLElement, host: AiHost): { toggle(): void } {
  let settings = load();
  const msgs: Msg[] = [];
  let busy: AbortController | null = null;
  const el = document.createElement('aside');
  el.className = 'ai-panel';
  el.hidden = true;
  el.innerHTML = `
    <div class="ai-head"><strong>✨ Asystent AI</strong><span class="spacer"></span><button class="tb" data-a="settings" title="Ustawienia">⚙</button><button class="tb" data-a="clear" title="Wyczyść rozmowę">🗑</button><button class="tb" data-a="close" title="Zamknij">✕</button></div>
    <div class="ai-set" hidden>
      <label>Dostawca<select data-f="provider">${(Object.keys(DEFAULTS) as Provider[]).map((p) => `<option value="${p}">${esc(DEFAULTS[p].label)}</option>`).join('')}</select></label>
      <label>Adres API<input data-f="baseUrl" spellcheck="false"></label>
      <label>Model<input data-f="model" spellcheck="false"></label>
      <label>Klucz API<input data-f="key" type="password" autocomplete="off" spellcheck="false" placeholder="wklej własny klucz"></label>
      <p class="ai-hint" data-f="hint"></p>
      <label class="ai-consent"><input type="checkbox" data-f="consent"> Rozumiem, że treść dokumentu wysyłana do asystenta trafia do wybranego dostawcy. Klucz zapisuję tylko na tym urządzeniu.</label>
      <button class="btn primary" data-a="saveset">Zapisz ustawienia</button>
    </div>
    <div class="ai-quick"></div>
    <div class="ai-log" role="log"></div>
    <div class="ai-in"><textarea rows="3" placeholder="${esc(host.placeholder)}"></textarea><div class="ai-row"><label class="ai-ctx"><input type="checkbox" data-f="usedoc"> cały dokument</label><span class="spacer"></span><button class="btn" data-a="stop" hidden>Stop</button><button class="btn primary" data-a="send">Wyślij</button></div></div>`;
  root.appendChild(el);
  const $ = <T extends HTMLElement>(s: string) => el.querySelector<T>(s)!;
  const log = $('.ai-log'), ta = $<HTMLTextAreaElement>('textarea'), setBox = $('.ai-set');
  const field = (f: string) => el.querySelector<HTMLInputElement & HTMLSelectElement>(`[data-f="${f}"]`)!;

  function fillSettings() {
    field('provider').value = settings.provider; field('baseUrl').value = settings.baseUrl; field('model').value = settings.model;
    field('key').value = settings.key; field('consent').checked = settings.consent; $('[data-f="hint"]').textContent = DEFAULTS[settings.provider].hint;
  }
  field('provider').addEventListener('change', () => {
    const p = field('provider').value as Provider;
    field('baseUrl').value = DEFAULTS[p].baseUrl; field('model').value = DEFAULTS[p].model; $('[data-f="hint"]').textContent = DEFAULTS[p].hint;
  });
  function readSettings() {
    settings = { provider: field('provider').value as Provider, baseUrl: field('baseUrl').value.trim(), model: field('model').value.trim(), key: field('key').value.trim(), consent: field('consent').checked };
    save(settings);
  }
  fillSettings();
  if (!settings.key && !settings.consent) setBox.hidden = false;

  const quick = $('.ai-quick');
  quick.innerHTML = host.quick.map((q, i) => `<button class="chip" data-q="${i}">${esc(q.label)}</button>`).join('');
  quick.addEventListener('click', (e) => { const b = (e.target as HTMLElement).closest<HTMLElement>('[data-q]'); if (b) void send(host.quick[+b.dataset.q!].prompt); });

  function bubble(role: 'user' | 'assistant' | 'err', text: string): HTMLElement {
    const d = document.createElement('div'); d.className = `ai-msg ${role}`;
    const t = document.createElement('div'); t.className = 'ai-text'; t.textContent = text; d.appendChild(t);
    log.appendChild(d); log.scrollTop = log.scrollHeight; return d;
  }
  function addActions(b: HTMLElement, answer: string) {
    const bar = document.createElement('div'); bar.className = 'ai-actions';
    for (const a of host.actions) {
      if (a.show && !a.show(answer)) continue;
      const btn = document.createElement('button'); btn.className = 'btn small'; btn.textContent = a.label;
      btn.addEventListener('click', () => { try { a.run(answer); toast(root, 'Zastosowano – cofniesz przez Ctrl+Z.'); } catch (e) { toast(root, (e as Error).message); } });
      bar.appendChild(btn);
    }
    const cp = document.createElement('button'); cp.className = 'btn small'; cp.textContent = 'Kopiuj';
    cp.addEventListener('click', () => { void navigator.clipboard?.writeText(answer); toast(root, 'Skopiowano'); }); bar.appendChild(cp);
    b.appendChild(bar);
  }

  async function send(prompt?: string) {
    const text = (prompt ?? ta.value).trim();
    if (!text || busy) return;
    const ctx = host.context();
    const useDoc = field('usedoc').checked || !ctx.selection;
    const body = ctx.selection ? (field('usedoc').checked ? ctx.document : ctx.selection) : ctx.document;
    const label = ctx.selection && !field('usedoc').checked ? 'Zaznaczony fragment' : 'Dokument';
    const full = body.trim() ? `${text}\n\n--- ${label} ---\n${body.slice(0, 24000)}` : text;
    void useDoc;
    bubble('user', text + (body.trim() ? `\n(${label.toLowerCase()}: ${Math.min(body.length, 24000)} znaków)` : ''));
    msgs.push({ role: 'user', text: full });
    ta.value = '';
    const wait = bubble('assistant', '…');
    busy = new AbortController(); $('[data-a="stop"]').hidden = false; $('[data-a="send"]').setAttribute('disabled', '');
    try {
      const answer = await ask(settings, host.system, msgs.slice(-12), busy.signal);
      msgs.push({ role: 'assistant', text: answer });
      wait.querySelector('.ai-text')!.textContent = answer;
      addActions(wait, answer);
    } catch (e) {
      msgs.pop();
      wait.className = 'ai-msg err'; wait.querySelector('.ai-text')!.textContent = (e as Error).name === 'AbortError' ? 'Przerwano.' : (e as Error).message;
      if (/zgodę|klucz/i.test((e as Error).message)) setBox.hidden = false;
    } finally { busy = null; $('[data-a="stop"]').hidden = true; $('[data-a="send"]').removeAttribute('disabled'); log.scrollTop = log.scrollHeight; }
  }

  el.addEventListener('click', (e) => {
    const a = (e.target as HTMLElement).closest<HTMLElement>('[data-a]')?.dataset.a;
    if (a === 'close') el.hidden = true;
    else if (a === 'settings') setBox.hidden = !setBox.hidden;
    else if (a === 'saveset') { readSettings(); setBox.hidden = true; toast(root, 'Ustawienia asystenta zapisane'); }
    else if (a === 'clear') { msgs.length = 0; log.innerHTML = ''; }
    else if (a === 'send') void send();
    else if (a === 'stop') busy?.abort();
  });
  ta.addEventListener('keydown', (e) => { if (e.key === 'Enter' && (e.ctrlKey || e.metaKey)) { e.preventDefault(); void send(); } e.stopPropagation(); });
  el.addEventListener('keydown', (e) => e.stopPropagation());
  return { toggle: () => { el.hidden = !el.hidden; if (!el.hidden) ta.focus(); } };
}
