// „Udostępnij”: WhatsApp, Messenger, e-mail… Na Androidzie systemowe okno udostępniania, na komputerze plik trafia do schowka.
import { esc } from './io/util';
import { captureDownload, isNative, shareNative, download } from './ui';
import { desktop, pdfOf, type PrintJob } from './printing';

const TARGETS: [string, string, string][] = [
  ['whatsapp', '🟢 WhatsApp', 'https://web.whatsapp.com/'],
  ['messenger', '🔵 Messenger', 'https://www.messenger.com/'],
  ['gmail', '✉️ Gmail', 'https://mail.google.com/mail/?view=cm&fs=1'],
  ['mail', '📧 Program pocztowy', 'mailto:'],
];

type ShareExport = (format: string, deliver: typeof download) => Promise<unknown>;
let dismissShare: (() => void) | undefined;

export function mountShare(root: HTMLElement, job: () => PrintJob, prepare: ShareExport) {
  const save = root.querySelector('#save'); if (!save) return;
  const b = document.createElement('button'); b.type = 'button'; b.className = 'btn'; b.id = 'share';
  b.textContent = '📤 Udostępnij'; b.title = 'Wyślij plik przez WhatsApp, Messenger lub e-mail';
  const wrap = save.parentElement!; wrap.parentElement!.insertBefore(b, wrap);
  b.addEventListener('click', () => openShare(root, job, prepare));
}

function openShare(root: HTMLElement, job: () => PrintJob, prepare: ShareExport) {
  const d = desktop(), native = isNative();
  const formats = Array.from(root.querySelectorAll<HTMLButtonElement>('#savemenu button'))
    .filter((x) => !x.disabled && !x.hidden && !!x.dataset.fmt && !/^(print|pdf)$/.test(x.dataset.fmt)).map((x) => [x.dataset.fmt!, x.textContent!]);
  if (d) formats.splice(1, 0, ['pdf', 'PDF (.pdf)']);
  dismissShare?.();
  const previous = document.activeElement;
  const bg = document.createElement('div'); bg.className = 'modal-bg sharedlg';
  bg.innerHTML = `<div class="modal wide" role="dialog" aria-modal="true" aria-label="Udostępnij plik"><h3>📤 Udostępnij plik</h3>
    <label>Wyślij jako<select>${formats.map(([v, l]) => `<option value="${esc(v)}">${esc(l)}</option>`).join('')}</select></label>
    <div class="share-to">${native ? '<button type="button" class="btn primary" data-t="system">Wybierz aplikację (WhatsApp, Messenger, e-mail…)</button>'
      : TARGETS.map(([id, l]) => `<button type="button" class="btn" data-t="${id}">${l}</button>`).join('') + (d ? '<button type="button" class="btn" data-t="folder">📁 Pokaż plik w folderze</button>' : '')}</div>
    <p class="share-note" role="status" aria-live="polite" aria-atomic="true">${native ? 'PDF: wybierz „Drukuj”, a w oknie systemowym „Zapisz jako PDF”.' : ''}</p>
    <div class="row"><button type="button" class="btn" data-t="close">Zamknij</button></div></div>`;
  document.body.appendChild(bg);
  const sel = bg.querySelector('select')!, note = bg.querySelector<HTMLElement>('.share-note')!;
  const sendButtons=Array.from(bg.querySelectorAll<HTMLButtonElement>('.share-to button'));
  const closeButton=bg.querySelector<HTMLButtonElement>('[data-t=close]')!;
  if(!formats.length){
    sel.disabled=true;
    sendButtons.forEach(button=>button.disabled=true);
    note.textContent='Brak dostępnego formatu do udostępnienia.';
  }
  const close = (restore = true) => {
    if (dismissShare !== close) return;
    dismissShare = undefined;
    bg.remove();
    window.removeEventListener('paker:leave', leave);
    if (restore && previous instanceof HTMLElement && previous.isConnected) previous.focus({preventScroll:true});
  };
  const leave = () => close(false);
  dismissShare = close;
  window.addEventListener('paker:leave', leave);
  bg.addEventListener('keydown', e => {
    if(e.isComposing || e.keyCode===229){e.stopPropagation();return;}
    if (e.key === 'Escape') { e.preventDefault(); e.stopPropagation(); close(); }
    else if (e.key === 'Tab') {
      const controls = Array.from(bg.querySelectorAll<HTMLElement>('button:not(:disabled):not([hidden]), select:not(:disabled):not([hidden]), a[href]:not([hidden])'));
      if (!controls.length) return;
      const i = controls.indexOf(document.activeElement as HTMLElement);
      e.preventDefault(); e.stopPropagation();
      controls[(i < 0 ? (e.shiftKey ? controls.length - 1 : 0) : (i + (e.shiftKey ? -1 : 1) + controls.length) % controls.length)].focus();
    }
  });
  (formats.length?sel:closeButton).focus();

  const file = async (): Promise<{ name: string; blob: Blob }> => {
    const fmt = sel.value;
    if (fmt === 'pdf' && d) { const j = job(); return { name: /\.pdf$/i.test(j.name) ? j.name : `${j.name}.pdf`, blob: new Blob([(await pdfOf(j)) as BlobPart], { type: 'application/pdf' }) }; }
    const source=Array.from(root.querySelectorAll<HTMLButtonElement>('#savemenu button')).find(b=>b.dataset.fmt===fmt);
    if(!fmt || !source || source.disabled || source.hidden)throw Error('Wybrany format nie jest obecnie dostępny.');
    return captureDownload(async deliver => { await prepare(fmt, deliver); });
  };
  let busy = false;
  bg.addEventListener('click', async (e) => {
    const t = (e.target as HTMLElement).closest<HTMLElement>('[data-t]')?.dataset.t;
    if (e.target === bg || t === 'close') { close(); return; }
    if (!t || busy || !bg.isConnected || !formats.length) return;
    busy = true;
    const initiating = sendButtons.find(button=>button.contains(e.target as Node));
    sel.disabled = true;
    sendButtons.forEach(button=>button.disabled=true);
    if(initiating && document.activeElement===initiating)closeButton.focus({preventScroll:true});
    note.textContent = 'Przygotowuję plik…';
    try {
      const { name, blob } = await file();
      if (!bg.isConnected) return;
      if (native) { await shareNative(name, blob, () => bg.isConnected); close(); return; }
      if (d) {
        const data = new Uint8Array(await blob.arrayBuffer());
        if (!bg.isConnected) return;
        const r = await d.share({ name, data, target: t });
        note.textContent = t === 'folder' ? 'Plik jest zaznaczony w folderze. Możesz go przeciągnąć do dowolnej aplikacji.'
          : r.copied ? `„${name}” jest skopiowany. W otwartym oknie wybierz rozmowę lub napisz wiadomość i naciśnij Ctrl+V.`
            : `Otworzyłem też folder z plikiem „${name}”. Przeciągnij go do wiadomości.`;
        return;
      }
      const f = new File([blob], name, { type: blob.type });
      let nativeWebShare=false;
      if(typeof navigator.share==='function' && typeof navigator.canShare==='function'){
        try { nativeWebShare=navigator.canShare({files:[f]}); } catch { /* use explicit download fallback */ }
      }
      if(nativeWebShare){
        try { await navigator.share({ files: [f], title: name });close();return; }
        catch(error) {
          // Generating a document may outlive transient browser activation.
          // A denied/unavailable system share is not proof of a send. Offer
          // the existing download-and-attach path instead, never after user
          // cancellation or an ambiguous delivery error (possible duplicate).
          if(!['NotAllowedError','NotSupportedError'].includes((error as Error)?.name))throw error;
          if(!bg.isConnected)return;
        }
      }
      if (!await download(name, blob, blob.type) || !bg.isConnected) return;
      const destination=TARGETS.find(x=>x[0]===t);
      if(!destination)return;
      try{window.open(destination[2], '_blank', 'noopener');}catch{/* explicit fallback link below */}
      note.textContent=`Pobrałem „${name}”. Dołącz plik z folderu Pobrane. Jeśli okno się nie otworzyło: `;
      const link=document.createElement('a');link.href=destination[2];link.target='_blank';link.rel='noopener noreferrer';
      link.textContent=destination[1];note.append(link);
    } catch (err) {
      if ((err as Error).name === 'AbortError') note.textContent = '';
      else note.textContent = `Nie udało się udostępnić: ${(err as Error).message}`;
    } finally {
      busy=false;sel.disabled=false;sendButtons.forEach(button=>button.disabled=false);
      if(bg.isConnected && initiating?.isConnected && document.activeElement===closeButton)initiating.focus({preventScroll:true});
    }
  });
}

