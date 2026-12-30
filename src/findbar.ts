// Wspólny pasek „Znajdź i zamień" (Dokumenty, Tabele). Edytor podaje tylko adapter wyszukiwania.
export class FindReplacementLimitError extends RangeError {
  constructor(){super('Zbyt duża zamiana. Ogranicz zakres lub skróć tekst zamiany.');}
}
export interface FindOpts { matchCase: boolean; whole: boolean; regex?: boolean }
export interface FindAdapter {
  /** Ustawia wyszukiwanie i zwraca liczbę trafień. */
  search(q: string, o: FindOpts): number;
  /** Przechodzi do następnego/poprzedniego trafienia; zwraca numer (od 1) i liczbę trafień. */
  step(dir: 1 | -1 | 0): { index: number; total: number };
  replaceCurrent(r: string): { index: number; total: number };
  replaceAll(r: string): number;
  clear(): void;
  /** Co wpisać na starcie (np. zaznaczony tekst). */
  seed?(): string;
}

export function makeRegex(q: string, o: FindOpts): RegExp | null {
  if (!q) return null;
  const esc = o.regex ? `(?:${q})` : q.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  try {
    const re = new RegExp(o.whole ? esc + '(?![\\p{L}\\p{M}\\p{N}_])' : esc, o.matchCase ? 'gu' : 'giu');
    if (!o.whole) return re;
    // WebKit before Safari 16.4 lacks lookbehind. Check the preceding code
    // point without consuming it or changing match offsets and capture groups.
    const word = /[\p{L}\p{M}\p{N}_]$/u;
    re.exec = function (text: string) {
      let m: RegExpExecArray | null;
      while ((m = RegExp.prototype.exec.call(this, text))) {
        if (!word.test(text.slice(Math.max(0, m.index - 2), m.index))) return m;
        this.lastIndex = m.index + ((text.codePointAt(m.index) ?? 0) > 0xffff ? 2 : 1);
      }
      return null;
    };
    return re;
  } catch { return null; }
}

/** Tekst zamiany dla jednego trafienia; w trybie wyrażeń regularnych obsługuje $1, $2, $&. */
export function expandRepl(q: string, o: FindOpts, matched: string, rep: string): string {
  if (!o.regex) return rep;
  const re = makeRegex(q, { ...o, whole: false });
  if (!re) return rep;
  const one = new RegExp(re.source, re.flags.replace('g', ''));
  return matched.replace(one, rep);
}


/** Bounded replacement of one string, preserving JS capture and context
 * substitution semantics. Limit before materializing an oversized result. */
export function boundedReplace(raw:string,re:RegExp,rep:string,regex:boolean,limit:number):string {
  if(!Number.isSafeInteger(limit)||limit<0)throw new FindReplacementLimitError();
  const parts:string[]=[];let used=0,last=0;
  const append=(s:string)=>{used+=s.length;if(used>limit)throw new FindReplacementLimitError();parts.push(s);};
  re.lastIndex=0;
  for(let m=re.exec(raw);m;m=re.exec(raw)){
    append(raw.slice(last,m.index));
    if(!regex)append(rep);
    else {
      let at=0;
      const tokens=/\$(\$|&|`|'|\d{1,2}|<[^>]+>)/g;
      for(let t=tokens.exec(rep);t;t=tokens.exec(rep)){
        append(rep.slice(at,t.index));const k=t[1];
        if(k==='$')append('$');
        else if(k==='&')append(m[0]);
        else if(k==="`")append(raw.slice(0,m.index));
        else if(k==="'")append(raw.slice(m.index+m[0].length));
        else if(k.startsWith('<'))append(m.groups?m.groups[k.slice(1,-1)]??'':t[0]);
        else {
          const n=Number(k),first=Number(k[0]);
          if(n>0&&n<m.length)append(m[n]??'');
          else if(k.length===2&&first>0&&first<m.length){append(m[first]??'');append(k[1]);}
          else append(t[0]);
        }
        at=t.index+t[0].length;
      }
      append(rep.slice(at));
    }
    last=m.index+m[0].length;
    if(!re.global)break;
    if(!m[0].length)re.lastIndex=m.index+((raw.codePointAt(m.index)??0)>0xffff?2:1);
  }
  append(raw.slice(last));return parts.join('');
}

export function mountFindBar(root: HTMLElement, ad: FindAdapter) {
  const el = document.createElement('div');
  el.className = 'findbar';
  el.hidden = true;
  el.innerHTML = `
    <div class="fb-row"><input class="fb-q" placeholder="Znajdź" spellcheck="false" aria-label="Znajdź">
      <span class="fb-count" aria-live="polite"></span>
      <button class="tb" data-a="prev" title="Poprzednie (Shift+Enter)">↑</button><button class="tb" data-a="next" title="Następne (Enter)">↓</button>
      <button class="tb fb-tg" data-a="case" aria-pressed="false" title="Rozróżniaj wielkość liter">Aa</button><button class="tb fb-tg" data-a="whole" aria-pressed="false" title="Tylko całe wyrazy">„ab”</button><button class="tb fb-tg" data-a="regex" aria-pressed="false" title="Wyrażenia regularne (w zamianie: $1, $2…)">.*</button>
      <button class="tb" data-a="close" title="Zamknij (Esc)">✕</button></div>
    <div class="fb-row fb-rep"><input class="fb-r" placeholder="Zamień na" spellcheck="false" aria-label="Zamień na">
      <button class="btn small" data-a="rep">Zamień</button><button class="btn small" data-a="repall">Zamień wszystko</button></div>`;
  root.appendChild(el);
  const q = el.querySelector<HTMLInputElement>('.fb-q')!, r = el.querySelector<HTMLInputElement>('.fb-r')!;
  const cnt = el.querySelector<HTMLElement>('.fb-count')!;
  const o: FindOpts = { matchCase: false, whole: false };
  let alive=true, queryComposing=false, replacementComposing=false, validatedQuery:string|undefined;
  const canAct = () => alive&&!el.hidden&&!queryComposing&&validatedQuery===q.value&&!!q.value&&q.getAttribute('aria-invalid')!=='true';
  const canReplace=()=>canAct()&&!replacementComposing&&el.classList.contains('with-rep');
  const syncControls=()=>{
    el.querySelectorAll<HTMLButtonElement>('[data-a=prev],[data-a=next]').forEach(b=>b.disabled=!canAct());
    el.querySelectorAll<HTMLButtonElement>('[data-a=rep],[data-a=repall]').forEach(b=>b.disabled=!canReplace());
  };
  const show = (x: { index: number; total: number }) => { cnt.textContent = !q.value ? '' : x.total ? `${x.index}/${x.total}` : 'brak'; };
  const run = () => {
    if(!alive||el.hidden||queryComposing){validatedQuery=undefined;syncControls();return;}
    validatedQuery=undefined;
    const invalid = !!(q.value && o.regex && !makeRegex(q.value, o));
    q.setAttribute('aria-invalid', String(invalid));
    const n = ad.search(invalid ? '' : q.value, {...o});
    validatedQuery=q.value;syncControls();
    if (invalid) { cnt.textContent = 'Błędny wzorzec'; return; }
    show(n ? ad.step(0) : {index:0,total:0});
  };
  q.addEventListener('compositionstart',()=>{queryComposing=true;validatedQuery=undefined;syncControls();});
  q.addEventListener('input', e => { if ((e as InputEvent).isComposing){queryComposing=true;validatedQuery=undefined;syncControls();}else run(); });
  q.addEventListener('compositionend',()=>{queryComposing=false;run();});
  r.addEventListener('compositionstart',()=>{replacementComposing=true;syncControls();});
  r.addEventListener('input',e=>{if((e as InputEvent).isComposing){replacementComposing=true;syncControls();}});
  r.addEventListener('compositionend',()=>{replacementComposing=false;syncControls();});
  el.addEventListener('keydown', e => {
    if(!alive||el.hidden)return;
    if (e.isComposing || e.keyCode === 229) { e.stopPropagation(); return; }
    const key = e.key.toLowerCase(), mod = e.ctrlKey || e.metaKey;
    if (key === 'escape') { e.preventDefault(); e.stopPropagation(); close(); return; }
    if (mod && (key === 'f' || key === 'h')) {
      e.preventDefault(); e.stopPropagation();
      if (key === 'h'){el.classList.add('with-rep');syncControls();}
      const target = key === 'h' && q.value ? r : q;
      target.focus(); target.select(); return;
    }
    if (key === 'f3' || (mod && key === 'g')) {
      e.preventDefault(); e.stopPropagation();
      if (canAct()) show(ad.step(e.shiftKey ? -1 : 1));
    }
  },true);
  q.addEventListener('keydown', (e) => { e.stopPropagation(); if (e.key === 'Enter') { e.preventDefault(); if (canAct()) show(ad.step(e.shiftKey ? -1 : 1)); } if (e.key === 'Escape') close(); });
  const replaceSafe=(all:boolean)=>{
    if (!canReplace()) return;
    try{
      if(all){const n=ad.replaceAll(r.value);cnt.textContent=n?`zamieniono: ${n}`:'brak';}
      else show(ad.replaceCurrent(r.value));
    }catch(error){
      if(!(error instanceof FindReplacementLimitError))throw error;
      cnt.textContent=error.message;
    }
  };
  r.addEventListener('keydown', (e) => { e.stopPropagation(); if (e.key === 'Enter') { e.preventDefault(); if (canAct()) replaceSafe(false); } if (e.key === 'Escape') close(); });
  el.addEventListener('click', (e) => {
    const b = (e.target as HTMLElement).closest<HTMLElement>('[data-a]'); if (!b || !alive || el.hidden) return;
    const a = b.dataset.a;
    if ((a === 'next' || a === 'prev' || a === 'rep' || a === 'repall') && !canAct()) return;
    if (a === 'next') show(ad.step(1)); else if (a === 'prev') show(ad.step(-1));
    else if (a === 'close') close();
    else if (a === 'case') { o.matchCase = !o.matchCase; b.classList.toggle('on', o.matchCase); b.setAttribute('aria-pressed',String(!!o.matchCase)); run(); }
    else if (a === 'whole') { o.whole = !o.whole; b.classList.toggle('on', o.whole); b.setAttribute('aria-pressed',String(!!o.whole)); run(); }
    else if (a === 'regex') { o.regex = !o.regex; b.classList.toggle('on', !!o.regex); b.setAttribute('aria-pressed',String(!!o.regex)); run(); }
    else if (a === 'rep') replaceSafe(false);
    else if (a === 'repall') replaceSafe(true);
  });
  let previous: HTMLElement | null = null;
  function close() {
    if (el.hidden) return;
    el.hidden = true;validatedQuery=undefined;queryComposing=replacementComposing=false;syncControls();ad.clear();
    if (previous?.isConnected){
      const touchEditor=previous.matches('input,textarea,[contenteditable="true"]')&&(navigator.maxTouchPoints>0||/Android/i.test(navigator.userAgent));
      if(!touchEditor)previous.focus({preventScroll:true});
    }
    previous = null;
  }
  window.addEventListener('paker:leave',()=>{
    if(!alive)return;
    const wasOpen=el.isConnected&&!el.hidden;alive=false;el.hidden=true;validatedQuery=undefined;previous=null;syncControls();
    if(wasOpen)ad.clear();
  },{once:true});
  return {
    open(withReplace = false) {
      if(!alive)return;
      const opening = el.hidden;
      if (opening && document.activeElement instanceof HTMLElement && root.contains(document.activeElement))
        previous = document.activeElement;
      el.hidden = false;
      el.classList.toggle('with-rep', withReplace);
      const s = opening && !o.regex ? ad.seed?.() ?? '' : '';
      if (s && !s.includes('\n')) q.value = s;
      run();
      const active = withReplace && q.value ? r : q;
      active.focus(); active.select();
    },
    close,
  };
}
