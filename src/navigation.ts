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

export function documentGuard(root: HTMLElement, options: {
  prepare?: () => void;
  dirty: () => boolean;
  saveDraft: () => void;
  discard: () => void;
}): LeaveGuard {
  return async () => {
    options.prepare?.();
    if (!options.dirty()) return true;
    return new Promise<boolean>((resolve) => {
      const bg = document.createElement('div');
      bg.className = 'modal-bg leave-dialog';
      bg.innerHTML = '<div class="modal" role="dialog" aria-modal="true" aria-label="Niezapisane zmiany"><h3>Niezapisane zmiany</h3><p>Zachować dokument jako szkic roboczy? Możesz go później otworzyć w tym samym edytorze.</p><p role="alert"></p><div class="row"><button type="button" class="btn" data-action="cancel">Anuluj</button><button type="button" class="btn" data-action="discard">Odrzuć zmiany</button><button type="button" class="btn primary" data-action="save">Zachowaj szkic</button></div></div>';
      root.append(bg);
      const finish = (ok: boolean) => { bg.remove(); resolve(ok); };
      bg.querySelector<HTMLElement>('[data-action=cancel]')!.focus();
      bg.addEventListener('click', (e) => {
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
  };
}

/** System Back closes the top-level shared settings without invoking the document guard. */
export function closeSdkSettings(root: ParentNode): boolean {
  const close = root.querySelector<HTMLElement>('#paker-set .ps-x');
  if (!close) return false;
  close.click();
  return true;
}
