// Panel asystenta AI (przypięty z prawej strony). Klucz API i ustawienia zostają tylko na tym urządzeniu.
import { AiSettings, DEFAULTS, Msg, Provider, ask, loadAiSettings, saveAiSettings } from './core';
import { esc } from '../io/util';
import { toast } from '../ui';
import { listen, stopListening, speak, stopSpeaking } from '../speech';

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

export function mountAiPanel(root: HTMLElement, host: AiHost): { toggle(): void } {
  let settings = loadAiSettings();
  const msgs: Msg[] = [];
  let busy: AbortController | null = null;
  let voiceRevision = 0;
  let listening = false;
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
      <label class="ai-consent"><input type="checkbox" data-f="consent"> Rozumiem, że zapytania i jawnie wybrane dane trafiają do wybranego dostawcy i mogą generować koszty. Klucz i zgoda obowiązują tylko do zamknięcia lub odświeżenia aplikacji.</label>
      <label class="ai-consent"><input type="checkbox" data-f="audioConsent"> Wybieram transkrypcję nagrania przez ustawione API (OpenAI/Gemini); nagranie opuszcza urządzenie, jeśli API jest zdalne. Bez tej zgody tylko lokalny STT.</label>
      <button class="btn primary" data-a="saveset">Zapisz ustawienia</button>
    </div>
    <div class="ai-quick"></div>
    <div class="ai-log" role="log"></div>
    <div class="ai-in"><div class="ai-row"><button class="btn" data-a="help">Pomoc offline</button><button class="btn" data-a="mic" aria-pressed="false">🎤 Mikrofon</button><span data-f="voiceStatus" role="status"></span></div><textarea rows="3" placeholder="${esc(host.placeholder)}"></textarea><div class="ai-row"><label class="ai-ctx">Kontekst tego zapytania: <select data-f="context"><option value="none">bez dokumentu</option><option value="selection">zaznaczenie</option><option value="document">cały dokument (do 24 tys. znaków)</option></select></label><label><input type="checkbox" data-f="history"> Dołącz historię (może zawierać dokument)</label><span class="spacer"></span><button class="btn" data-a="stop" hidden>Stop</button><button class="btn primary" data-a="send">Wyślij</button></div></div>`;
  root.appendChild(el);
  const $ = <T extends HTMLElement>(s: string) => el.querySelector<T>(s)!;
  const log = $('.ai-log'), ta = $<HTMLTextAreaElement>('textarea'), setBox = $('.ai-set');
  const field = (f: string) => el.querySelector<HTMLInputElement & HTMLSelectElement>(`[data-f="${f}"]`)!;

  function refreshSettings() {
    const current = loadAiSettings();
    if (JSON.stringify(current) !== JSON.stringify(settings)) { msgs.length = 0; log.innerHTML = ''; }
    settings = current;
  }
  function fillSettings() {
    field('provider').value = settings.provider; field('baseUrl').value = settings.baseUrl; field('model').value = settings.model;
    field('audioConsent').checked = !!settings.audioConsent; field('key').value = settings.key; field('consent').checked = settings.consent; $('[data-f="hint"]').textContent = DEFAULTS[settings.provider].hint;
  }
  function resetCredentials() { field('key').value = ''; field('consent').checked = false; field('audioConsent').checked = false; }
  field('baseUrl').addEventListener('input', resetCredentials);
  field('provider').addEventListener('change', () => {
    resetCredentials();
    const p = field('provider').value as Provider;
    field('baseUrl').value = DEFAULTS[p].baseUrl; field('model').value = DEFAULTS[p].model; $('[data-f="hint"]').textContent = DEFAULTS[p].hint;
  });
  function readSettings() {
    const next = { provider: field('provider').value as Provider, baseUrl: field('baseUrl').value.trim(), model: field('model').value.trim(), key: field('key').value.trim(), consent: field('consent').checked, audioConsent: field('audioConsent').checked };
    saveAiSettings(next); settings = loadAiSettings();
  }
  field('consent').addEventListener('change', () => { if (!field('consent').checked) field('audioConsent').checked = false; });
  fillSettings();
  if (!settings.consent) setBox.hidden = false;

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
    const say = document.createElement('button'); say.className = 'btn small'; say.textContent = 'Odczytaj lokalnie';
    say.addEventListener('click', () => { cancelVoice(); void speak(answer); }); bar.appendChild(say);
    const cp = document.createElement('button'); cp.className = 'btn small'; cp.textContent = 'Kopiuj';
    cp.addEventListener('click', () => { void navigator.clipboard?.writeText(answer); toast(root, 'Skopiowano'); }); bar.appendChild(cp);
    b.appendChild(bar);
  }

  async function send(prompt?: string) {
    const text = (prompt ?? ta.value).trim();
    if (!text || busy || listening) return;
    refreshSettings();
    const mode = field('context').value;
    const ctx = mode === 'none' ? { selection: '', document: '' } : host.context();
    const body = mode === 'selection' ? ctx.selection : mode === 'document' ? ctx.document : '';
    if (mode === 'selection' && !body.trim()) { toast(root, 'Najpierw zaznacz fragment dokumentu.'); return; }
    const label = mode === 'selection' ? 'Zaznaczony fragment' : 'Dokument';
    const full = body.trim() ? `${text}\n\n--- ${label} ---\n${body.slice(0, 24000)}` : text;
    bubble('user', text + (body.trim() ? `\n(${label.toLowerCase()}: ${Math.min(body.length, 24000)} znaków)` : ''));
    const includeHistory = field('history').checked;
    if (!includeHistory) msgs.length = 0;
    const request: Msg[] = [...msgs.slice(-11), { role: 'user', text: full }];
    field('context').value = 'none'; field('history').checked = false;
    ta.value = '';
    const wait = bubble('assistant', '…');
    const controller = new AbortController(); busy = controller; $('[data-a="stop"]').hidden = false; $('[data-a="send"]').setAttribute('disabled', '');
    try {
      const answer = await ask(settings, host.system, request, controller.signal);
      if (controller.signal.aborted || JSON.stringify(loadAiSettings()) !== JSON.stringify(settings)) { controller.abort(); return; }
      msgs.push({ role: 'user', text: full }, { role: 'assistant', text: answer });
      if (msgs.length > 12) msgs.splice(0, msgs.length - 12);
      wait.querySelector('.ai-text')!.textContent = answer;
      addActions(wait, answer);
    } catch (e) {
      if (controller.signal.aborted && !wait.isConnected) return;
      wait.className = 'ai-msg err'; wait.querySelector('.ai-text')!.textContent = (e as Error).name === 'AbortError' ? 'Przerwano.' : (e as Error).message;
      if (/zgodę|klucz/i.test((e as Error).message)) setBox.hidden = false;
    } finally { if (controller.signal.aborted && wait.isConnected && wait.querySelector('.ai-text')?.textContent === '…') wait.querySelector('.ai-text')!.textContent = 'Przerwano.'; busy = null; $('[data-a="stop"]').hidden = true; $('[data-a="send"]').removeAttribute('disabled'); log.scrollTop = log.scrollHeight; }
  }

  function cancelVoice() {
    voiceRevision++; listening = false; stopListening(); stopSpeaking();
    $('[data-a="mic"]').setAttribute('aria-pressed','false');
    $('[data-f="voiceStatus"]').textContent = '';
  }
  function closePanel() { cancelVoice(); busy?.abort(); el.hidden = true; }
  async function microphone() {
    if (listening) { cancelVoice(); return; }
    if (busy) return;
    stopSpeaking();
    const rev = ++voiceRevision; listening = true;
    $('[data-a="mic"]').setAttribute('aria-pressed','true');
    $('[data-f="voiceStatus"]').textContent = 'Słucham…';
    try {
      const phrase = await listen();
      if (rev === voiceRevision && !el.hidden && phrase) ta.value = phrase;
    } catch (e) {
      if (rev === voiceRevision && (e as Error).name !== 'AbortError') toast(root, (e as Error).message);
    } finally {
      if (rev === voiceRevision) { listening = false; $('[data-a="mic"]').setAttribute('aria-pressed','false'); $('[data-f="voiceStatus"]').textContent = ''; }
    }
  }
  el.addEventListener('click', (e) => {
    const a = (e.target as HTMLElement).closest<HTMLElement>('[data-a]')?.dataset.a;
    if (a === 'close') closePanel();
    else if (a === 'mic') void microphone();
    else if (a === 'help') bubble('assistant', 'Możesz wpisać lub podyktować zapytanie. Sprawdź transkrypcję i naciśnij Wyślij, aby użyć skonfigurowanego AI. Wybierz kontekst tylko wtedy, gdy jest potrzebny. Odpowiedź zastosujesz ręcznie przyciskiem pod nią. Bez dostawcy możesz nadal edytować pliki offline.');
    else if (a === 'settings') { if (setBox.hidden) { refreshSettings(); fillSettings(); } setBox.hidden = !setBox.hidden; }
    else if (a === 'saveset') {
      if (busy) { toast(root, 'Najpierw zatrzymaj bieżące zapytanie.'); return; }
      try { cancelVoice(); readSettings(); msgs.length = 0; log.innerHTML = ''; setBox.hidden = true; toast(root, 'Ustawienia asystenta zapisane'); }
      catch (err) { toast(root, (err as Error).message); }
    }
    else if (a === 'clear') { cancelVoice(); busy?.abort(); msgs.length = 0; log.innerHTML = ''; field('history').checked = false; field('context').value = 'none'; }
    else if (a === 'send') void send();
    else if (a === 'stop') busy?.abort();
  });
  ta.addEventListener('keydown', (e) => { if (e.key === 'Enter' && (e.ctrlKey || e.metaKey)) { e.preventDefault(); void send(); } e.stopPropagation(); });
  el.addEventListener('keydown', (e) => e.stopPropagation());
  return { toggle: () => { if (!el.hidden) closePanel(); else { el.hidden = false; refreshSettings(); fillSettings(); ta.focus(); } } };
}
