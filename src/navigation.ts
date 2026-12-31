// Jedna polityka wyjścia dla przycisku systemowego, gestu i nawigacji w aplikacji.
export type LeaveGuard = () => Promise<boolean>;

/** Zablokuj ponowne żądania, również podczas wyświetlania dialogu i zapisu. */
export function exclusive<T extends unknown[]>(action: (...args: T) => Promise<void>) {
  let busy = false;
  return async (...args: T): Promise<void> => {
    if (busy) return;
    busy = true;
    try { await action(...args); } finally { busy = false; }
  };
}

const KEPT_DRAFT = 'obp.przed-aktualizacja.v1';
/** Po otwarciu dokumentu sprzed aktualizacji oddaj na miejsce szkic, który był tam wcześniej. */
export function returnKeptDraft() {
  try {
    const kept = JSON.parse(localStorage.getItem(KEPT_DRAFT) ?? 'null');
    if (!Array.isArray(kept)) return;
    localStorage.setItem(kept[0], kept[1]);
    localStorage.removeItem(KEPT_DRAFT);
  } catch { /* zostaje na następny raz */ }
}

export function documentGuard(root: HTMLElement, options: {
  prepare?: () => void;
  dirty: () => boolean;
  discardFile?: () => void;
  saveFile?: () => Promise<unknown>;
  saveDraft: () => void;
  discard: () => void;
  draftKey?: string;
}): LeaveGuard {
  // Aktualizacja otwartego programu (desktop/wznowienie.js): zachowaj dokument, także niezmieniony, i powiedz, co potem otworzyć.
  const host = window as Window & {pakerZapiszPrace?: () => string | null};
  const keepWork = () => {
    try {
      options.prepare?.();
      const key = options.draftKey, old = key ? localStorage.getItem(key) : null;
      // Otwarty bez zmian plik nie może zastąpić na stałe wcześniejszego szkicu innego dokumentu.
      if (key && old !== null && !options.dirty()) localStorage.setItem(KEPT_DRAFT, JSON.stringify([key, old]));
      options.saveDraft();
      return location.hash;
    } catch { return null; }
  };
  host.pakerZapiszPrace = keepWork;
  window.addEventListener('paker:leave', () => { if (host.pakerZapiszPrace === keepWork) delete host.pakerZapiszPrace; }, {once:true});
  const desktop = (window as Window & {paker?: {onSaveBeforeClose?(cb: ((discard?: boolean) => Promise<boolean>) | null): void}}).paker;
  if (desktop?.onSaveBeforeClose && options.saveFile) {
    let active = true, closing = false;
    desktop.onSaveBeforeClose(async discard => {
      if (!active || closing) return false;
      closing = true;
      try {
        if (discard) {
          if (!active || !options.discardFile) return false;
          options.prepare?.();
          options.discard();
          options.discardFile();
          return !options.dirty();
        }
        const saved = await options.saveFile!();
        return active && saved === true && !options.dirty();
      } catch { return false; }
      finally { closing = false; }
    });
    window.addEventListener('paker:leave', () => {
      active = false;
      desktop.onSaveBeforeClose?.(null);
    }, {once:true});
  }
  let pending: Promise<boolean> | undefined;
  let activeGuard = true;
  let cancelPending: (() => void) | undefined;
  window.addEventListener('paker:leave', () => {
    activeGuard = false;
    cancelPending?.();
  }, {once:true});
  return async () => {
    if (!activeGuard) return false;
    if (pending) return pending;
    const previous = document.activeElement;
    try{
      options.prepare?.();
      if (!options.dirty()) return true;
    }catch{
      // Do not navigate when the editor cannot commit its pending input or
      // determine whether the document is dirty.
      const notice=document.createElement('div');notice.className='toast';notice.setAttribute('role','alert');
      notice.textContent='Nie udało się sprawdzić niezapisanych zmian. Dokument pozostaje otwarty.';
      root.appendChild(notice);window.setTimeout(()=>notice.remove(),3500);return false;
    }
    pending = new Promise<boolean>((resolve) => {
      const bg = document.createElement('div');
      bg.className = 'modal-bg leave-dialog';
      bg.innerHTML = '<div class="modal" role="dialog" aria-modal="true" aria-label="Niezapisane zmiany"><h3>Niezapisane zmiany</h3><p>Zachować dokument jako szkic roboczy? Możesz go później otworzyć w tym samym edytorze.</p><p role="alert"></p><div class="row"><button type="button" class="btn" data-action="cancel">Anuluj</button><button type="button" class="btn" data-action="discard">Odrzuć zmiany</button><button type="button" class="btn primary" data-action="save">Zachowaj szkic</button></div></div>';
      root.append(bg);
      let finished = false;
      const finish = (ok: boolean) => {
        if (finished) return;
        finished = true;
        pending = undefined;
        cancelPending = undefined;
        bg.remove();
        if (!ok && activeGuard && previous instanceof HTMLElement && previous.isConnected) {
          // Re-focusing an editor on a phone opens the IME and consumes the next Back.
          const touchEditor = previous.matches('input, textarea, [contenteditable="true"]') &&
            (navigator.maxTouchPoints > 0 || /Android/i.test(navigator.userAgent));
          if (!touchEditor) previous.focus();
        }
        resolve(ok);
      };
      cancelPending = () => finish(false);
      bg.addEventListener('keydown', e => {
        e.stopPropagation();
        if(e.isComposing || e.keyCode===229)return;
        if (e.key === 'Escape') { e.preventDefault(); finish(false); }
        if (e.key === 'Tab') {
          const buttons = Array.from(bg.querySelectorAll<HTMLButtonElement>('button:not(:disabled)'));
          if(!buttons.length)return;
          const current = buttons.findIndex(b => b === document.activeElement);
          e.preventDefault();
          const target=current<0?(e.shiftKey?buttons.length-1:0):(current+(e.shiftKey?-1:1)+buttons.length)%buttons.length;
          buttons[target].focus();
        }
      });
      bg.querySelector<HTMLElement>('[data-action=cancel]')!.focus();
      bg.addEventListener('click', (e) => {
        if (finished || !activeGuard) return;
        const action = (e.target as HTMLElement).closest<HTMLElement>('[data-action]')?.dataset.action;
        if (action === 'cancel' || e.target === bg) { finish(false); return; }
        if (action !== 'save' && action !== 'discard') return;
        try {
          if (action === 'save') options.saveDraft(); else options.discard();
          finish(true);
        } catch {
          bg.querySelector('[role=alert]')!.textContent = 'Nie udało się zachować lub usunąć szkicu. Dokument pozostaje otwarty. Zapisz plik ręcznie.';
        }
      });
    });
    return pending;
  };
}

/** Save the latest pending edits even when typing never pauses or the tab is hidden. */
export function draftQueue(write: () => void, delay: number | (() => number), warn: () => void) {
  let timer: number | undefined, deadline: number | undefined;
  let queued = false, active = true, warned = false;
  let failures = 0;
  function clearPending() {
    clearTimeout(timer); clearTimeout(deadline);
    deadline = timer = undefined; queued = false;
  }
  function cancel() {
    clearPending();
    failures = 0;
    warned = false;
  }
  function flush() {
    if (!active || !queued) return;
    clearPending();
    try { write(); warned = false; failures = 0; }
    catch {
      queued = true;
      // Bounded retries for transient storage errors. Keep the latest state queued.
      failures++;
      if (failures <= 3) timer = window.setTimeout(flush, 5000 * 2 ** (failures - 1));
      if (!warned) { warned = true; warn(); }
    }
  }
  function schedule() {
    if (!active) return;
    queued = true;
    clearTimeout(timer);
    timer = window.setTimeout(flush, typeof delay === 'number' ? delay : delay());
    deadline ??= window.setTimeout(flush, 10000);
  }
  const visibility = () => { if (document.hidden || warned) flush(); };
  const retry = () => { if (warned) flush(); };
  window.addEventListener('pageshow', retry);
  window.addEventListener('beforeunload', flush);
  document.addEventListener('freeze', flush);
  document.addEventListener('visibilitychange', visibility);
  window.addEventListener('pagehide', flush);
  window.addEventListener('paker:leave', () => {
    active = false; cancel();
    document.removeEventListener('visibilitychange', visibility);
    window.removeEventListener('pageshow', retry);
    window.removeEventListener('beforeunload', flush);
    document.removeEventListener('freeze', flush);
    window.removeEventListener('pagehide', flush);
  }, {once:true});
  return {schedule, flush, cancel};
}

/** Android Back closes the shared appearance dialog before leaving the editor. */
export function closeSdkSettings(root: ParentNode): boolean {
  const close=root.querySelector<HTMLElement>('#paker-set .ps-x');
  if(!close)return false;
  close.click();
  return true;
}

/** Dismiss editor popups through their own Escape handlers before Android Back navigates. */
export function closeEditorPopup(root: ParentNode): boolean {
  const escape = (target: EventTarget) => target.dispatchEvent(new KeyboardEvent('keydown',{key:'Escape',bubbles:true,cancelable:true}));
  // Context and command menus are appended to body; they may sit above
  // a toolbar or the search bar. Always dismiss the most recent of them first.
  const popup = Array.from(root.querySelectorAll<HTMLElement>('.ctxmenu, .menupop')).pop();
  if(popup){
    const target=popup.classList.contains('menu-hits')?root.querySelector<HTMLElement>('.menusearch'):
      popup.contains(document.activeElement)?document.activeElement:popup;
    if(target){escape(target);if(!popup.isConnected)return true;}
  }
  const save = root.querySelector<HTMLElement>('#savemenu.open');
  if(save){
    const target=save.contains(document.activeElement)?document.activeElement:root.querySelector<HTMLElement>('#save');
    if(target){escape(target);if(!save.classList.contains('open'))return true;}
  }
  const find = root.querySelector<HTMLElement>('.findbar:not([hidden])');
  if(find){
    const target=find.contains(document.activeElement)?document.activeElement:find.querySelector<HTMLElement>('.fb-q');
    if(target){escape(target);if(find.hidden)return true;}
  }
  return false;
}
