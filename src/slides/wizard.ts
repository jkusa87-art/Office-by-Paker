import { wizardRequest, wizardJson } from '../ai/wizardRequest';
// Kreator prezentacji: temat, liczba slajdów, styl → gotowy zestaw slajdów (AI lub szkic). Mikrofony przy polach i tryb głosowy.
import { toast } from '../ui';
import { T } from '../i18n';
import { ask, loadAiSettings } from '../ai/core';
import { speak, speechInSupported, pickBest, norm } from '../speech';
import { guidedVoice } from '../guidedVoice';

export interface SlideSpec { title: string; bullets: string[]; notes?: string }
export interface DeckSpec { title: string; subtitle: string; slides: SlideSpec[]; themeId: string }

export function openSlideWizard(root: HTMLElement, themes: { id: string; name: string }[], apply: (d: DeckSpec) => void) {
  const previousFocus=document.activeElement instanceof HTMLElement?document.activeElement:null;
  const bg = document.createElement('div'); bg.className = 'modal-bg';
  bg.innerHTML = `<form class="modal wide wiz" role="dialog" aria-modal="true" aria-label="Kreator prezentacji"><h3>🎞 Kreator prezentacji</h3>
    <div class="wiz-voice"><button type="button" class="btn" data-x="voice">🎙 Kreator głosowy</button><span class="wiz-vstat"></span></div>
    <p class="wiz-q"><label for="p-topic">Temat prezentacji</label></p><div class="wiz-f"><input id="p-topic" placeholder="np. Oferta serwisu komputerowego"></div>
    <p class="wiz-q"><label for="p-n">Ile slajdów z treścią? <small>(1–20, bez slajdu tytułowego)</small></label></p><div class="wiz-f"><input id="p-n" type="number" min="1" max="20" value="6"></div>
    <p class="wiz-q"><label for="p-tone">Dla kogo i w jakim stylu?</label></p><div class="wiz-f"><select id="p-tone"><option value="biznesowy, rzeczowy">Biznesowy</option><option value="edukacyjny, przystępny">Edukacyjny</option><option value="luźny, przyjazny">Luźny</option><option value="formalny, urzędowy">Formalny</option></select></div>
    <p class="wiz-q"><label for="p-det">Co koniecznie uwzględnić? <small>(opcjonalnie: punkty, dane, uwagi)</small></label></p><div class="wiz-f"><textarea id="p-det" rows="3"></textarea></div>
    <p class="wiz-q"><label for="p-theme">Motyw kolorystyczny</label></p><div class="wiz-f"><select id="p-theme"><option value="">Bez zmiany</option></select></div>
    <p class="wiz-q"><label for="p-notes">Notatki prelegenta</label></p><div class="wiz-f"><select id="p-notes"><option value="y">Dodaj do każdego slajdu</option><option value="n">Bez notatek</option></select></div>
    <p class="wiz-note">„Z AI” wymaga klucza w ustawieniach asystenta. „Szkic” tworzy slajdy z Twoich punktów (jeden slajd na linię w polu „Co uwzględnić”) lub puste.</p>
    <div class="row"><button type="button" class="btn" data-x="cancel">Anuluj</button><span class="spacer"></span><button type="button" class="btn" data-x="draft">Szkic bez AI</button><button type="button" class="btn primary" data-x="ai">✨ Generuj z AI</button></div></form>`;
  root.appendChild(bg);
  const g = <T extends HTMLElement>(id: string) => bg.querySelector<T>('#' + id)!;
  // Theme identifiers and labels are values, not markup.
  const themeSelect = g<HTMLSelectElement>('p-theme');
  for (const theme of themes) {
    const option = document.createElement('option');
    option.value = theme.id;
    option.textContent = theme.name;
    themeSelect.appendChild(option);
  }
  const btn = (x: string) => bg.querySelector<HTMLButtonElement>(`[data-x=${x}]`)!;
  const generation = wizardRequest(bg, btn('ai'), 'Generuję…');
  bg.addEventListener('submit', (e) => e.preventDefault());
  const vals = () => ({ topic: g<HTMLInputElement>('p-topic').value.trim(), n: Number(g<HTMLInputElement>('p-n').value), tone: g<HTMLSelectElement>('p-tone').value, det: g<HTMLTextAreaElement>('p-det').value.trim(), themeId: g<HTMLSelectElement>('p-theme').value, notes: g<HTMLSelectElement>('p-notes').value === 'y' });

  const validCount = (n:number) => {
    if(Number.isInteger(n)&&n>=1&&n<=20)return true;
    toast(root,'Podaj całkowitą liczbę slajdów od 1 do 20.');
    return false;
  };
  function draft(): DeckSpec | null {
    const v = vals(); if(!validCount(v.n))return null;
    const pts = v.det.split('\n').map((x) => x.trim()).filter(Boolean);
    if(pts.length>v.n){
      toast(root,'Podano więcej punktów niż slajdów. Zwiększ liczbę slajdów lub połącz punkty.');
      return null;
    }
    const slides: SlideSpec[] = Array.from({ length: v.n }, (_, i) => ({ title: pts[i] ?? T('Slajd {0}', i + 1), bullets: [''] }));
    return { title: v.topic || T('Tytuł prezentacji'), subtitle: '', slides, themeId: v.themeId };
  }
  async function viaAi(signal?: AbortSignal): Promise<DeckSpec | null> {
    const s = loadAiSettings(); const v = vals();
    if(!validCount(v.n))return null;
    if (!v.topic) { toast(root, 'Podaj temat prezentacji.'); return null; }
    if (!s.consent || (!s.key && s.provider !== 'openai')) { toast(root, 'Najpierw skonfiguruj Asystenta AI (✨ Asystent → ⚙) albo użyj „Szkic bez AI”.'); return null; }
    const out = await ask(s, 'Projektujesz prezentacje po polsku. Zwróć WYŁĄCZNIE JSON (bez komentarzy i bloku kodu): {"title":"","subtitle":"","slides":[{"title":"","bullets":["",""],"notes":""}]}. Każdy slajd ma krótki tytuł (do 7 słów) i 3–5 zwięzłych punktów (do 12 słów). "notes" to 2–3 zdania tego, co powiedzieć prelegentowi' + (v.notes ? '' : ' (pozostaw puste)') + '. Nie wymyślaj liczb ani faktów, których nie znasz; w takim miejscu napisz ogólnie.', [{ role: 'user', text: `Temat: ${v.topic}\nLiczba slajdów z treścią: ${v.n}\nStyl: ${v.tone}\nUwzględnić: ${v.det || '(dowolnie)'}` }], signal);
    const j = wizardJson(out) as { title?: string; subtitle?: string; slides?: SlideSpec[] };
    if (!Array.isArray(j?.slides) || !j.slides.length) throw new Error('Asystent nie zwrócił slajdów.');
    // Enforce the same maximum as the form before constructing the deck;
    // do not silently truncate content returned by the assistant.
    if (j.slides.length > 20) throw new Error('Asystent zwrócił więcej niż 20 slajdów z treścią. Spróbuj ponownie.');
    if (j.slides.length !== v.n) throw new Error('Asystent zwrócił ' + j.slides.length + ' slajdów z treścią zamiast ' + v.n + '. Spróbuj ponownie.');
    const slides = j.slides.map((slide, i) => {
      const bullets = slide?.bullets ?? [];
      if (typeof slide?.title !== 'string' || !slide.title.trim() ||
          !Array.isArray(bullets) || bullets.some(b => typeof b !== 'string') ||
          (v.notes && slide.notes != null && typeof slide.notes !== 'string')) {
        throw new Error('Asystent zwrócił nieprawidłowy slajd nr ' + (i + 1) + '. Spróbuj ponownie.');
      }
      return { title: slide.title.trim(), bullets, notes: v.notes ? slide.notes ?? undefined : undefined };
    });
    return { title: typeof j.title === 'string' && j.title.trim() || v.topic,
      subtitle: typeof j.subtitle === 'string' ? j.subtitle : '', slides, themeId: v.themeId };
  }
  const close = () => {
    window.removeEventListener('paker:leave', close); generation.cancel(); stopVoice();
    const restore=bg.contains(document.activeElement);
    bg.remove();
    if(restore&&previousFocus?.isConnected)previousFocus.focus();
  };
  bg.addEventListener('keydown',e=>{
    // Let the input method finish or cancel its own composition first.
    if(e.isComposing||e.keyCode===229)return;
    if(e.key==='Escape'){e.preventDefault();e.stopPropagation();close();return;}
    if(e.key==='Tab'){
      const controls=Array.from(bg.querySelectorAll<HTMLElement>('button:not([disabled]),input:not([disabled]):not([type=hidden]),select:not([disabled]),textarea:not([disabled])')).filter(el=>el.tabIndex>=0&&!el.closest('[hidden]'));
      if(!controls.length)return;
      const i=controls.indexOf(document.activeElement as HTMLElement);
      if(i<0||(e.shiftKey?i===0:i===controls.length-1)){
        e.preventDefault();e.stopPropagation();controls[e.shiftKey?controls.length-1:0].focus();
      }
    }
  });
  const finish = (d: DeckSpec) => { close(); apply(d); };
  btn('cancel').addEventListener('click', close);
  const finishDraft=()=>{const d=draft();if(d)finish(d);};
  btn('draft').addEventListener('click', finishDraft);
  function goAi() {
    return generation.run(viaAi, finish, message => toast(root,message));
  }
  btn('ai').addEventListener('click', () => void goAi());

  function fillSpoken(id: string, said: string) {
    if (id === 'p-tone') {
      const n = norm(said);
      const tones = [/\b(biznes|rzeczow|profesjonal)/, /\b(edukac|szkol|ucz|dydakty)/,
        /\b(lu[zs]n|przyjazn|nieformal|swobodn)/, /\b(formaln|urzed|oficjal)/];
      const choices = tones.map(pattern => pattern.test(n));
      if (choices.filter(Boolean).length !== 1 || /\bnie\b/.test(n)) {
        toast(root,'Wybierz jeden styl prezentacji.');
        return false;
      }
      g<HTMLSelectElement>('p-tone').selectedIndex = choices.indexOf(true);
      return;
    }
    if (id === 'p-n') { g<HTMLInputElement>('p-n').value = said; return; }
    if (id === 'p-theme') { const t = pickBest(said, themes.map((x) => ({ value: x.id, keys: x.name }))); if (t) g<HTMLSelectElement>('p-theme').value = t; return; }
    if (id === 'p-notes') {
      const n = norm(said);
      const no = /\b(nie|bez|zadnych|zadnej|pomin|brak|rezygnuje)\b/.test(n);
      const yes = /\b(tak|oczywiscie|koniecznie|jasne|owszem|pewnie|prosze dodac|z notatkami)\b/.test(n) ||
        /^(dodaj|dolacz|chce|poprosze)\b/.test(n);
      if (no === yes) {
        toast(root,'Powiedz tak lub nie.');
        return false;
      }
      g<HTMLSelectElement>('p-notes').value = no ? 'n' : 'y';
      return;
    }
    const el = g<HTMLInputElement & HTMLTextAreaElement>(id); const t = said.trim().replace(/[.!?]$/, '');
    el.value = el.tagName === 'TEXTAREA' && el.value ? el.value + '\n' + t : t;
  }
  for (const id of ['p-topic', 'p-n', 'p-tone', 'p-det', 'p-theme', 'p-notes']) {
    const w = g(id).parentElement!; const mb = document.createElement('button'); mb.type = 'button'; mb.className = 'wiz-mic'; mb.textContent = '🎤'; mb.title = 'Powiedz zamiast pisać';
    mb.setAttribute('aria-label', 'Dyktuj: ' + bg.querySelector(`label[for="${id}"]`)!.textContent);
    if (!speechInSupported()) { mb.disabled = true; mb.title = 'Rozpoznawanie mowy niedostępne w tej przeglądarce'; }
    mb.addEventListener('click', () => void micFor(id, mb)); w.appendChild(mb);
  }
  const flow: [string, string][] = [['p-topic', 'O czym ma być prezentacja?'], ['p-n', 'Ile slajdów z treścią przygotować?'], ['p-tone', 'Jaki ma być styl: biznesowy, edukacyjny, luźny czy formalny?'], ['p-det', 'Co koniecznie uwzględnić? Wymieniaj punkty, a na koniec powiedz: dalej.'], ['p-notes', 'Czy dodać notatki prelegenta do slajdów?']];
  const { stop: stopVoice, single: micFor } = guidedVoice(root, bg, flow.map(([id,q]) => ({
    id, prompt: () => q, separator: id === 'p-det' ? '\n' : ' ',
    accept(said: string) { if (said && !/^(nic|pomin|nie wiem)$/.test(norm(said))) return fillSpoken(id, said); }
  })), fillSpoken, async alive => {
    if (!vals().topic) { toast(root, 'Nie podano tematu.'); return; }
    const ai = loadAiSettings();
    if (ai.consent && (ai.key || ai.provider === 'openai')) {
      await speak('Tworzę prezentację.');
      if (alive()) await goAi();
    } else {
      await speak('Tworzę szkic prezentacji.');
      if (alive()) finishDraft();
    }
  });
  window.addEventListener('paker:leave', close, { once: true });
  g<HTMLInputElement>('p-topic').focus();
}
