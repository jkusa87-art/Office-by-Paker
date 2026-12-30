import { getRecent, listRecent, removeRecent } from './recent';
import { hasZipSignature, NativeFileError, resolveNativeFile } from './native';
// Ekran startowy pakietu: wybór edytora albo otwarcie pliku (edytor dobierany po rozszerzeniu).
const APPS = [
  { id: 'dokumenty', name: 'Dokumenty', tag: 'pisz i formatuj', color: '#2b6cb0', icon: 'writer', ready: true, exts: ['docx', 'docm', 'dotx', 'dotm', 'odt', 'ott', 'txt', 'html', 'htm', 'md'], desc: 'Edytor tekstu: DOCX, ODT, TXT, HTML' },
  { id: 'tabele', name: 'Tabele', tag: 'policzy wszystko', color: '#2f855a', icon: 'calc', ready: true, exts: ['xlsx', 'xlsm', 'xltx', 'xltm', 'ods', 'ots', 'csv', 'tsv'], desc: 'Arkusze: XLSX, ODS, CSV, TSV' },
  { id: 'prezentacje', name: 'Prezentacje', tag: 'pokaże wszystko', color: '#dd6b20', icon: 'impress', ready: true, exts: ['pptx', 'pptm', 'potx', 'ppsx', 'ppsm', 'odp', 'otp'], desc: 'Slajdy: PPTX, ODP' },
];

const REL = 'https://github.com/jkusa87-art/Office-by-Paker/releases/latest';
/** Sekcję „Pobierz” pokazujemy tylko na stronie WWW, nie w aplikacji na komputer ani telefon. */
const isWeb = () => {
  const w = window as unknown as { paker?: unknown; Capacitor?: { isNativePlatform?: () => boolean } };
  return !w.paker && !w.Capacitor?.isNativePlatform?.();
};
const getSection = () => `
    <section class="getapp">
      <img src="icons/qr-android.svg" alt="Kod QR do pobrania aplikacji na Androida" width="148" height="148">
      <div>
        <h2>Pobierz na telefon</h2>
        <p class="qrhint">Zeskanuj kod aparatem telefonu z Androidem.</p>
        <p><a class="btn primary" href="${REL}/download/Office-Android.apk">Pobierz APK (Android)</a></p>
        <p><small>Na komputer: <a href="${REL}/download/Office-Windows.exe">Windows</a> · <a href="${REL}/download/Office-Linux.AppImage">Linux</a></small></p>
      </div>
    </section>`;

export function mountLauncher(root: HTMLElement, open: (file: File | null, target: string) => void) {
  root.innerHTML = `
  <div class="launcher">
    <header>
      <h1>Office by Paker</h1>
      <p>Pakiet biurowy zgodny z Microsoft Office i LibreOffice</p>
      <select id="lang" class="langsel" aria-label="Language" data-notr></select>
    </header>
    <div class="tiles">
      ${APPS.map((a) => `
        <button class="tile ${a.ready ? '' : 'soon'}" data-app="${a.id}" style="--c:${a.color}">
          <img class="ico" src="icons/office_${a.icon}_128x128.png" alt="" width="72" height="72">
          <strong>${a.name} by Paker</strong>
          <em>${a.tag}</em>
          <small>${a.desc}</small>
          ${a.ready ? '' : '<span class="badge">wkrótce</span>'}
        </button>`).join('')}
    </div>
    <div class="openrow">
      <button id="openfile" class="btn primary">Otwórz plik…</button>
      <span class="hint">albo przeciągnij tu plik (DOCX, ODT, XLSX, ODS, PPTX, ODP) – otwiera się lokalnie, nic nie jest wysyłane</span>
    </div>
    <section class="recent" id="recent" hidden><div class="rhead"><h2>Ostatnie pliki</h2><button class="btn small" id="rclear">Wyczyść listę</button></div><div class="rfilters"><label class="rsearch">Szukaj ostatnich plików <input type="search" id="rsearch" placeholder="Nazwa pliku…" autocomplete="off"></label><label>Rodzaj <select id="rtype"><option value="">Wszystkie</option><option value="dokumenty">Dokumenty</option><option value="tabele">Tabele</option><option value="prezentacje">Prezentacje</option></select></label><label>Sortuj <select id="rsort"><option value="recent">Ostatnio otwarte</option><option value="name">Nazwa A–Z</option><option value="reverse">Nazwa Z–A</option></select></label></div><p id="rresult" role="status" aria-live="polite" hidden></p><div class="rlist"></div></section>
    <p class="msg" id="msg" role="status" aria-live="polite" aria-atomic="true"></p>
    ${isWeb() ? getSection() : ''}
    <input type="file" id="fileinput" hidden accept=".docx,.docm,.dotx,.dotm,.odt,.ott,.txt,.html,.htm,.md,.xlsx,.xlsm,.xltx,.xltm,.ods,.ots,.csv,.tsv,.pptx,.pptm,.potx,.ppsx,.ppsm,.odp,.otp">
  </div>`;

  (window as unknown as { PakerI18n?: { initSelect: (e: Element | null) => void } }).PakerI18n?.initSelect(root.querySelector('#lang'));
  const msg = root.querySelector<HTMLElement>('#msg')!;
  const input = root.querySelector<HTMLInputElement>('#fileinput')!;
  let active=true, requested=0, recentEpoch=0;
  const openKey=(e:KeyboardEvent)=>{
    if(!active || e.isComposing || e.keyCode===229 || e.altKey || e.shiftKey || !(e.ctrlKey||e.metaKey) || e.key.toLowerCase()!=='o' || document.querySelector('.modal-bg,.m-sheet-bg'))return;
    e.preventDefault();e.stopPropagation();input.click();
  };
  document.addEventListener('keydown',openKey);
  window.addEventListener('paker:leave',()=>{active=false;document.removeEventListener('keydown',openKey);},{once:true});
  const handle = (file: File) => {
    if(!active)return;
    const ask=++requested;
    msg.textContent='Odczytuję plik…';
    const dot=file.name.lastIndexOf('.');
    const ext = dot>0 ? file.name.slice(dot+1).toLowerCase() : '';
    const app = APPS.find((a) => a.exts.includes(ext));
    // Examine only the signature for a known suffix; an ordinary text/CSV
    // file need not be copied into memory. For ZIP packages use the same
    // resolver as OS opens, including incorrectly labeled office files.
    void (async()=>{
      try {
        const prefix=await file.slice(0,4).arrayBuffer();
        const zipped=hasZipSignature(prefix);
        if(!active || ask!==requested)return;
        if(zipped || /^(ott|ots|otp)$/.test(ext)){
          const resolved=await resolveNativeFile(file.name,await file.arrayBuffer());
          if(!active || ask!==requested)return;
          if(resolved){msg.textContent='';open(resolved.file.name===file.name?file:resolved.file,resolved.target);return;}
        }
        if(!app){msg.textContent=ext?`Nieobsługiwany format: .${ext}`:'Nie rozpoznano formatu pliku.';return;}
        if(!app.ready){msg.textContent=`${app.name} będą dostępne wkrótce – plik .${ext} otworzy się tam.`;return;}
        msg.textContent='';open(file,app.id);
      } catch(e) {
        if(active && ask===requested)msg.textContent=e instanceof NativeFileError?e.message:'Nie udało się odczytać pliku.';
      }
    })();
  };
  root.querySelectorAll<HTMLButtonElement>('.tile').forEach((t) =>
    t.addEventListener('click', () => {
      if(!active)return;
      ++requested;
      const app = APPS.find((a) => a.id === t.dataset.app)!;
      if (!app.ready) { msg.textContent = `${app.name} będą dostępne wkrótce.`; return; }
      msg.textContent='';open(null, app.id);
    }),
  );
  root.querySelector('#openfile')!.addEventListener('click', () => input.click());
  input.addEventListener('change', () => { const f=input.files?.[0]; input.value=''; if (f) handle(f); });
  root.addEventListener('dragover', (e) => e.preventDefault());
  root.addEventListener('drop', (e) => {
    e.preventDefault();
    const dropped=(e as DragEvent).dataTransfer?.files;
    if(!active)return;
    if(dropped && dropped.length>1){++requested;msg.textContent='Przeciągnij jeden plik, aby go otworzyć.';return;}
    const f=dropped?.[0];if(f)handle(f);
  });

  // ostatnie pliki
  const sec = root.querySelector<HTMLElement>('#recent')!, list = sec.querySelector<HTMLElement>('.rlist')!;
  const clearButton=sec.querySelector<HTMLButtonElement>('#rclear')!;
  const search=sec.querySelector<HTMLInputElement>('#rsearch')!, result=sec.querySelector<HTMLElement>('#rresult')!;
  const typeFilter=sec.querySelector<HTMLSelectElement>('#rtype')!, sort=sec.querySelector<HTMLSelectElement>('#rsort')!;
  const sortRecent=()=>{
    const rows=Array.from(list.querySelectorAll<HTMLElement>('.rrow'));
    const name=(row:HTMLElement)=>row.querySelector<HTMLElement>('.ritem')?.title??'';
    rows.sort((a,b)=>{const rank=Number(a.dataset.order)-Number(b.dataset.order);if(sort.value==='recent')return rank;const cmp=name(a).localeCompare(name(b),'pl',{numeric:true,sensitivity:'base'});return (sort.value==='reverse'?-cmp:cmp)||rank;});
    for(const row of rows)list.append(row);
  };
  const fold=(value:string)=>value.toLocaleLowerCase('pl-PL').normalize('NFD').replace(/[\u0300-\u036f]/g,'').replace(/ł/g,'l');
  const filterRecent=()=>{
    const query=fold(search.value.trim());
    const rows=Array.from(list.querySelectorAll<HTMLElement>('.rrow'));
    let shown=0;for(const row of rows){const name=row.querySelector<HTMLElement>('.ritem')?.title??'';row.hidden=(!!query&&!fold(name).includes(query))||(!!typeFilter.value&&typeFilter.value!==row.dataset.target);row.style.display=row.hidden?'none':'';if(!row.hidden)shown++;}
    result.hidden=!query&&!typeFilter.value;result.textContent=shown?('Znaleziono: '+shown):'Nie znaleziono plików.';
  };
  search.addEventListener('input',filterRecent);typeFilter.addEventListener('change',filterRecent);sort.addEventListener('change',()=>{sortRecent();filterRecent();});
  const ICON: Record<string, string> = { dokumenty: 'writer', tabele: 'calc', prezentacje: 'impress' };
  const fmtDate = (t: number) => new Date(t).toLocaleString('pl-PL', { day: 'numeric', month: 'short', hour: '2-digit', minute: '2-digit' });
  const esc = (x: string) => x.replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]!);
  void listRecent().then((items) => {
    if (!active || recentEpoch !== 0 || !items.length) return;
    sec.hidden = false;
    list.innerHTML = items.map((i,order) => `<div class="rrow" data-order="${order}" data-target="${esc(i.target)}"><button class="ritem" data-id="${esc(i.id)}" title="${esc(i.name)}"><img src="icons/office_${ICON[i.target] ?? 'writer'}_64x64.png" alt="" width="32" height="32"><span><strong>${esc(i.name)}</strong><small>${fmtDate(i.ts)} · ${Math.max(1, Math.round(i.size / 1024))} KB</small></span></button><button type="button" class="rremove btn small" data-id="${esc(i.id)}" aria-label="Usuń z listy: ${esc(i.name)}" title="Usuń z listy">×</button></div>`).join('');
    sortRecent();filterRecent();
  });
  list.addEventListener('click', async (e) => {
    const remove=(e.target as HTMLElement).closest<HTMLButtonElement>('.rremove');
    if(remove){
      if(!active || remove.disabled || clearButton.disabled)return;
      const row=remove.closest<HTMLElement>('.rrow')!,id=remove.dataset.id!;
      const ask=++requested;const hadFocus=document.activeElement===remove;
      remove.disabled=true;clearButton.disabled=true;
      const ok=await removeRecent(id);
      if(!active)return;
      clearButton.disabled=false;remove.disabled=false;
      if(ok===false){if(ask===requested)msg.textContent='Nie udało się usunąć pliku z listy. Spróbuj ponownie.';return;}
      row.remove();sec.hidden=!list.childElementCount;filterRecent();
      if(ask===requested)msg.textContent='';
      if(hadFocus && document.activeElement===document.body)(list.querySelector<HTMLElement>('.rrow:not([hidden]) .rremove')??(!sec.hidden?search:root.querySelector<HTMLElement>('#openfile')))?.focus();
      return;
    }
    const b = (e.target as HTMLElement).closest<HTMLElement>('.ritem'); if (!b) return;
    const epoch=recentEpoch, ask=++requested;
    const f = await getRecent(b.dataset.id!);
    if (!active || epoch!==recentEpoch || ask!==requested) return;
    if (f) handle(f); else msg.textContent = 'Nie udało się odczytać pliku z listy.';
  });
  clearButton.addEventListener('click', async () => {
    if(!active || clearButton.disabled)return;
    const hadFocus=document.activeElement===clearButton||sec.contains(document.activeElement);
    const epoch=++recentEpoch, ask=++requested; sec.hidden = true;clearButton.disabled=true;
    const ok=await removeRecent();
    if(!active || epoch!==recentEpoch)return;
    clearButton.disabled=false;
    if(ok===false){sec.hidden=!list.childElementCount; if(ask===requested) msg.textContent='Nie udało się wyczyścić listy ostatnich plików. Spróbuj ponownie.';}
    else { list.replaceChildren(); search.value='';typeFilter.value='';sort.value='recent';filterRecent();if(ask===requested){msg.textContent='';if(hadFocus && (document.activeElement===document.body||sec.contains(document.activeElement)))root.querySelector<HTMLElement>('#openfile')?.focus();} }
  });
}
