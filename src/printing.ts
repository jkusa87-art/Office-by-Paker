// Drukowanie. Aplikacja na komputer: własne okno z wyborem drukarki i ustawień. Android: systemowe okno drukowania.
// Przeglądarka: okno drukowania przeglądarki.
import { registerPlugin } from '@capacitor/core';
import { esc } from './io/util';
import { isNative } from './ui';

export interface PrintJob {
  name: string;
  paper: { width: number; height: number }; // mm, pionowo
  landscape: boolean;
  html?: string; css?: string;       // osobny arkusz wydruku (tabele, slajdy); bez tego drukowany jest widok dokumentu
  pdfHtml?: string; pdfCss?: string; // inny układ dla pliku PDF niż dla papieru
}
export interface PrintOptions {
  deviceName: string; copies: number; collate: boolean; color: boolean; duplexMode: 'simplex' | 'longEdge' | 'shortEdge';
  pagesPerSheet: number; printBackground: boolean; pageRanges?: { from: number; to: number }[];
  landscape: boolean; pageSize: { width: number; height: number };
}
export interface DesktopBridge {
  printers(): Promise<{ list: { name: string; displayName: string }[]; def: string; props: boolean }>;
  printerProps(name: string): Promise<boolean>;
  print(o: PrintOptions | null): Promise<{ ok: boolean; reason: string }>;
  pdf(o: { printBackground: boolean }): Promise<Uint8Array>;
  savePdf(name: string, background?: boolean): Promise<boolean>;
  share(f: { name: string; data: Uint8Array; target: string }): Promise<{ copied: boolean }>;
}
export const desktop = (): DesktopBridge | null => { const p = (window as unknown as { paker?: DesktopBridge }).paker; return p?.printers ? p : null; };

const PakerPrint = registerPlugin<{ print(o: { name: string; landscape: boolean }): Promise<void> }>('PakerPrint');

let current: (() => void) | null = null;
/** Wstawia arkusz wydruku do strony; zwraca funkcję sprzątającą. */
function setup(job: PrintJob, forPdf: boolean): () => void {
  current?.();
  const html = (forPdf ? job.pdfHtml : undefined) ?? job.html, css = (forPdf && job.pdfCss) || job.css;
  if (html === '') throw new Error('Brak widocznej treści do wydrukowania.');
  // Writer prints its existing page instead of building a separate sheet.
  // It still owns a print job, and must release that ownership on navigation.
  let root: HTMLElement | undefined, st: HTMLStyleElement | undefined;
  if (html) {
    root = document.createElement('div'); root.id = 'print-root'; root.innerHTML = html;
    st = document.createElement('style'); st.id = 'print-style';
    st.textContent = `@page { ${css} } @media print { body > *:not(#print-root):not(#print-style) { display:none !important; } #print-root { display:block !important; } html,body { height:auto !important; overflow:visible !important; background:#fff !important; } }`;
    document.head.appendChild(st); document.body.appendChild(root);
  }
  const clean = () => { root?.remove(); st?.remove(); window.removeEventListener('paker:leave', clean); if (current === clean) current = null; };
  window.addEventListener('paker:leave', clean);
  return (current = clean);
}

// Wait for printable resources before Chromium snapshots the layout.
export async function readyForPrint() {
  const root = document.getElementById('print-root') ?? document.getElementById('sheet');
  const images = Array.from(root?.querySelectorAll('img') ?? []);
  const ready = Promise.all([document.fonts?.ready, ...images.map(img => img.decode?.().catch(() => undefined))]);
  let timer: number | undefined;
  try {
    await Promise.race([ready, new Promise(resolve => { timer = window.setTimeout(resolve, 3000); })]);
  } finally { window.clearTimeout(timer); }
}

export async function pdfOf(job: PrintJob): Promise<Uint8Array> {
  const d = desktop(); if (!d) throw new Error('PDF jako plik można utworzyć tylko w aplikacji na komputer.');
  if (current) throw new Error('Inny wydruk jest już przygotowywany.');
  const done = setup(job, true);
  try {
    await readyForPrint();
    if (current !== done) throw new Error('Przerwano przygotowanie pliku PDF.');
    const data = await d.pdf({ printBackground: true });
    if (current !== done) throw new Error('Przerwano przygotowanie pliku PDF.');
    return data;
  } finally { done(); }
}

export async function printJob(job: PrintJob) {
  if (desktop()) { await printDialog(job); return; }
  if (isNative()) {
    // Android rysuje wydruk dopiero po wybraniu drukarki, więc arkusz zostaje do następnego wydruku lub wyjścia z pliku.
    const cleanup = setup(job, false);
    try {
      await readyForPrint();
      if (current !== cleanup) return;
      await PakerPrint.print({ name: job.name, landscape: job.landscape });
    } catch (error) { cleanup(); throw error; }
    return;
  }
  const done = setup(job, false);
  try {
    await readyForPrint();
    if (current !== done) return;
    window.print();
    await new Promise((r) => setTimeout(r, 300));
  } finally { done(); }
}

/** „1-3, 5” → zakresy liczone od zera; null = błędny zapis. */
export function parseRanges(t: string, pages: number): { from: number; to: number }[] | null {
  const out: { from: number; to: number }[] = [];
  for (const part of t.split(/[,;]/).map((x) => x.trim())) {
    const m = /^(\d+)(?:\s*[-–—]\s*(\d+))?$/.exec(part); if (!m) return null;
    const a = +m[1], b = +(m[2] ?? m[1]);
    if (!Number.isSafeInteger(a) || !Number.isSafeInteger(b) || a < 1 || b < a || (pages > 0 && a > pages)) return null;
    out.push({ from: a - 1, to: (pages > 0 ? Math.min(b, pages) : b) - 1 });
  }
  const merged: typeof out = [];
  for (const range of out.sort((a,b) => a.from - b.from)) {
    const prev = merged[merged.length - 1];
    if (prev && range.from <= prev.to + 1) prev.to = Math.max(prev.to, range.to);
    else merged.push(range);
  }
  return merged.length ? merged : null;
}
/** Apply odd/even filtering only when PDF metadata gives a reliable page count.
 * Each resulting interval is a single printed page; bound allocation and IPC size. */
export function filterPageRanges(ranges: {from:number;to:number}[]|undefined, pages:number, parity:'odd'|'even'): {from:number;to:number}[]|null {
  if(!Number.isSafeInteger(pages)||pages<1||!['odd','even'].includes(parity))return null;
  const want=parity==='odd'?0:1, out:{from:number;to:number}[]=[];
  for(const range of ranges??[{from:0,to:pages-1}]){
    if(!Number.isSafeInteger(range.from)||!Number.isSafeInteger(range.to)||range.from<0||range.to<range.from)return null;
    const first=range.from+(range.from%2===want?0:1), last=Math.min(pages-1,range.to);
    if(first>last)continue;
    if(out.length+Math.floor((last-first)/2)+1>10000)return null;
    for(let i=first;i<=last;i+=2)out.push({from:i,to:i});
  }
  return out.length?out:null;
}
export const countPdfPages = (data: Uint8Array): number => (new TextDecoder('latin1').decode(data).match(/\/Type\s*\/Page(?![A-Za-z])/g) ?? []).length;

/** Rysuje strony PDF w polu podglądu (do 30 pierwszych). */
async function drawPages(data: Uint8Array, box: HTMLElement, active: () => boolean, onCount: (n: number) => void, selectPage: (n:number)=>void) {
  const pdfjs = await import('pdfjs-dist');
  pdfjs.GlobalWorkerOptions.workerSrc = (await import('pdfjs-dist/build/pdf.worker.min.mjs?url')).default;
  if (!active()) return;
  const task = pdfjs.getDocument({ data: new Uint8Array(data) });
  try {
    const doc = await task.promise;
    if (!active()) return;
    onCount(doc.numPages);
    const out: HTMLElement[] = [];
    for (let i = 1; i <= Math.min(doc.numPages, 30); i++) {
      if (!active()) return;
      const page = await doc.getPage(i); const view = page.getViewport({ scale: 1 });
      const viewport = page.getViewport({ scale: 640 / Math.max(view.width, view.height) });
      const c = document.createElement('canvas'); c.width = viewport.width; c.height = viewport.height;
      c.dataset.page=String(i);c.tabIndex=0;c.setAttribute('role','button');c.setAttribute('aria-label','Wybierz stronę '+i+' do wydruku');c.title='Wybierz stronę '+i+' do wydruku';
      c.addEventListener('click',()=>{if(c.isConnected&&box.contains(c))selectPage(i);});
      c.addEventListener('keydown',e=>{if(!e.isComposing&&(e.key==='Enter'||e.key===' ')){e.preventDefault();e.stopPropagation();if(c.isConnected&&box.contains(c))selectPage(i);}});
      await page.render({ canvasContext: c.getContext('2d')!, viewport }).promise;
      out.push(c);
    }
    if (!active()) return;
    box.replaceChildren(...out);
    if (doc.numPages > out.length) box.append(`…dalsze strony: ${doc.numPages - out.length}`);
  } finally { await task.destroy(); }
}

let dialogId = 0;
let dismiss: (() => void) | undefined;
const KEY = 'obp.print.v1';
async function printDialog(job: PrintJob) {
  const d = desktop()!;
  let saved: Partial<{ device: string; duplex: string; color: string; pps:number; collate:boolean; bgr:boolean }> = {};
  try { saved = JSON.parse(localStorage.getItem(KEY) ?? '{}'); } catch { /* nic */ }
  if (!saved || typeof saved !== 'object') saved = {};
  const id = ++dialogId;
  const invalidate = () => { ++dialogId; };
  window.addEventListener('paker:leave', invalidate);
  const { list, def, props } = await d.printers()
    .catch(() => ({list: [], def: '', props: false}))
    .finally(() => window.removeEventListener('paker:leave', invalidate));
  if (id !== dialogId) return;
  const pickDevice=(printers:{name:string}[],preferred:string|undefined,defaultName:string)=>printers.some(p=>p.name===preferred)?preferred!:printers.some(p=>p.name===defaultName)?defaultName:printers[0]?.name??'';
  const chosen = pickDevice(list,saved.device,def);
  let printerList=list,hasProps=props;
  dismiss?.();
  const previous = document.activeElement;
  let done = setup(job, false);
  const bg = document.createElement('div'); bg.className = 'modal-bg printdlg';
  const opt = (v: string, l: string, sel?: string) => `<option value="${esc(v)}"${v === sel ? ' selected' : ''}>${esc(l)}</option>`;
  bg.innerHTML = `<form class="modal pd"><h3>🖨 Drukuj</h3><div class="pd-main">
    <div class="pd-prev"><div class="pd-pages" title="Podgląd wydruku"></div><div class="pd-count" role="status" aria-live="polite" aria-atomic="true">Przygotowuję podgląd…</div></div>
    <div class="pd-opts">
      <label>Drukarka<select name="device">${list.length ? list.map((p) => opt(p.name, (p.displayName || p.name) + (p.name === def ? ' (domyślna)' : ''), chosen)).join('') : opt('', 'Nie znaleziono drukarek')}</select></label>
      <button type="button" class="btn" data-x="refresh">Odśwież listę drukarek</button>
      <button type="button" class="btn" data-x="props"${props?'':' hidden'}>Właściwości drukarki… (jakość, papier, podajnik)</button>
      <label>Strony<select name="what">${opt('all', 'Wszystkie strony')}${opt('range', 'Wybrane strony')}</select></label>
      <input name="range" aria-label="Zakres stron do wydruku" placeholder="np. 1-3, 5" hidden disabled>
      <label>Drukuj<select name="parity">${opt('all','Wszystkie wybrane strony')}${opt('odd','Tylko nieparzyste')}${opt('even','Tylko parzyste')}</select></label>
      <div class="grid2"><label>Liczba kopii<input name="copies" type="number" min="1" max="99" value="1"></label>
      <label>Stron na arkuszu<select name="pps">${[1, 2, 4, 6, 9].map((n) => opt(String(n), String(n),String([1,2,4,6,9].includes(saved.pps??1)?saved.pps??1:1))).join('')}</select></label></div>
      <label class="chk"><input type="checkbox" name="collate"${saved.collate===false?'':' checked'}> Zestawiaj kopie (1-2-3, 1-2-3)</label>
      <label>Strony papieru<select name="duplex">${opt('simplex', 'Jednostronnie', saved.duplex)}${opt('longEdge', 'Dwustronnie – obracaj wzdłuż długiej krawędzi', saved.duplex)}${opt('shortEdge', 'Dwustronnie – obracaj wzdłuż krótkiej krawędzi', saved.duplex)}</select></label>
      <label>Kolor<select name="color">${opt('color', 'Kolorowo', saved.color)}${opt('bw', 'Czarno-biało', saved.color)}</select></label>
      <label class="chk"><input type="checkbox" name="bgr"${saved.bgr===false?'':' checked'}> Drukuj tła i kolory komórek</label>
    </div></div>
    <div class="row"><button type="button" class="btn" data-x="system">Okno systemowe…</button><button type="button" class="btn" data-x="pdf">Zapisz jako PDF</button><span class="spacer"></span><button type="button" class="btn" data-x="cancel">Anuluj</button><button type="submit" class="btn primary" data-x="print">Drukuj</button></div></form>`;
  document.body.appendChild(bg);
  const form = bg.querySelector('form')!;
  form.setAttribute('role','dialog');
  form.setAttribute('aria-modal','true');
  form.setAttribute('aria-label','Drukuj');
  const f = <T extends HTMLElement = HTMLInputElement>(n: string) => form.querySelector<T>(`[name=${n}]`)!;
  const btn = (x: string) => bg.querySelector<HTMLButtonElement>(`[data-x=${x}]`);
  const count = bg.querySelector<HTMLElement>('.pd-count')!, box = bg.querySelector<HTMLElement>('.pd-pages')!;
  let confirmedPages=0;
  let busy = false, refreshing=false;
  const validPrinter=()=>printerList.some(p=>p.name===f('device').value);
  const syncPrinterControls=()=>{
    f('device').disabled=busy||refreshing||!printerList.length;
    btn('print')!.disabled=busy||refreshing||!validPrinter();
    btn('refresh')!.disabled=busy||refreshing;
    btn('props')!.hidden=!hasProps;
    btn('props')!.disabled=busy||refreshing||!hasProps||!validPrinter();
  };
  const syncRange=()=>{
    const range=f('range');range.hidden=f('what').value!=='range';range.disabled=busy||range.hidden;
    range.removeAttribute('aria-invalid');
  };
  const close = (restore = true) => {
    if (dismiss !== close) return;
    dismiss = undefined; done(); bg.remove(); window.removeEventListener('paker:leave', leave);
    if (restore && previous instanceof HTMLElement && previous.isConnected) previous.focus();
  };
  const leave = () => close(false);
  dismiss = close;
  window.addEventListener('paker:leave', leave);
  const say = (t: string) => { count.textContent = t; };
  let revision = 0;
  let previewTail: Promise<void> = Promise.resolve();
  const preview = () => {
    const request = ++revision;
    const active = () => bg.isConnected && request === revision;
    confirmedPages=0;box.replaceChildren();
    say('Przygotowuję podgląd…');
    const task = previewTail.then(async () => {
      if (!active()) return;
      try {
        await readyForPrint();
        if (!active()) return;
        const data = await d.pdf({ printBackground: f('bgr').checked });
        if (!active()) return;
        const estimatedPages = countPdfPages(data); say(estimatedPages ? `Szacunkowa liczba stron: ${estimatedPages}` : '');
        await drawPages(data, box, active, n => { confirmedPages=n; say('Stron: ' + n); },n=>{
          if(busy||!bg.isConnected)return;
          f('what').value='range';f('range').value=String(n);f('parity').value='all';syncRange();
          f('range').focus({preventScroll:true});
        });
      } catch { if (active()) say('Nie udało się przygotować podglądu.'); }
    });
    previewTail = task.catch(() => {});
    return task;
  };
  f('what').addEventListener('change', () => { syncRange(); if(!f('range').hidden)f('range').focus({preventScroll:true}); });
  f('range').addEventListener('input',()=>f('range').removeAttribute('aria-invalid'));
  f('device').addEventListener('change',syncPrinterControls);
  btn('refresh')!.addEventListener('click',async()=>{
    if(busy||refreshing||!bg.isConnected)return;
    const previous=f('device').value;refreshing=true;syncPrinterControls();
    try{
      const latest=await d.printers();
      if(!bg.isConnected)return;
      printerList=latest.list;hasProps=latest.props;
      const chosen=pickDevice(printerList,previous,latest.def);
      const select=f<HTMLSelectElement>('device');
      select.replaceChildren(...(printerList.length?printerList.map(p=>{
        const option=document.createElement('option');option.value=p.name;option.textContent=(p.displayName||p.name)+(p.name===latest.def?' (domyślna)':'');return option;
      }):[new Option('Nie znaleziono drukarek','')]));
      select.value=chosen;say(printerList.length?'Odświeżono listę drukarek.':'Nie znaleziono drukarek. Nadal można zapisać jako PDF.');
    }catch{if(bg.isConnected)say('Nie udało się odświeżyć drukarek. Dotychczasowa lista pozostała bez zmian.');}
    finally{refreshing=false;if(bg.isConnected){syncPrinterControls();if(document.activeElement===document.body)btn('refresh')!.focus({preventScroll:true});}}
  });
  f('bgr').addEventListener('change', () => void preview());
  btn('cancel')!.addEventListener('click', () => close());
  bg.addEventListener('keydown', (e) => {
    if (e.isComposing || e.keyCode === 229) { e.stopPropagation(); return; }
    if (e.key === 'Escape') {
      e.preventDefault(); e.stopPropagation(); if (!busy) close();
    } else if (e.key === 'Tab') {
      const items = Array.from(form.querySelectorAll<HTMLElement>('button:not(:disabled),input:not(:disabled),select:not(:disabled),canvas[data-page][tabindex="0"]')).filter(el => !el.closest('[hidden]'));
      const i = items.indexOf(document.activeElement as HTMLElement);
      if (!items.length || i < 0 || (e.shiftKey ? i === 0 : i === items.length - 1)) {
        e.preventDefault(); e.stopPropagation(); items[e.shiftKey ? items.length - 1 : 0]?.focus();
      }
    }
  });
  const run = async (action: () => Promise<void>, error: string) => {
    if (busy) return;
    busy = true;
    ++revision;
    const controls = Array.from(form.querySelectorAll<HTMLInputElement>('button,input,select'));
    const disabledBefore=controls.map(el=>el.disabled);
    controls.forEach(el => el.disabled = true);
    const previews=Array.from(box.querySelectorAll<HTMLElement>('canvas[data-page]'));
    previews.forEach(el=>{el.tabIndex=-1;el.setAttribute('aria-disabled','true');});
    try {
      await previewTail;
      if (!bg.isConnected) return;
      await readyForPrint();
      if (bg.isConnected) await action();
    } catch { say(error); }
    finally {
      busy = false;
      controls.forEach((el,i) => el.disabled = disabledBefore[i]);
      previews.forEach(el=>{el.tabIndex=0;el.removeAttribute('aria-disabled');});
      if(bg.isConnected){syncPrinterControls();syncRange();}
    }
  };
  btn('props')?.addEventListener('click', async () => {
    if(busy||refreshing||!hasProps||!validPrinter())return;
    const device = f('device').value;
    let opened=false;
    await run(async()=>{opened=await d.printerProps(device);if(!opened)say('Nie można otworzyć właściwości drukarki.');},'Nie można otworzyć właściwości drukarki.');
    if(opened&&bg.isConnected)void preview();
  });
  btn('system')!.addEventListener('click', () => void run(async () => {
    const result = await d.print(null);
    if (result.ok) close();
    else say(result.reason || 'Anulowano drukowanie.');
  }, 'Nie udało się otworzyć okna drukowania.'));
  btn('pdf')!.addEventListener('click', () => void run(async () => {
    try {
      done = setup(job, true);
      await readyForPrint();
      if (!bg.isConnected) return;
      const name = /\.pdf$/i.test(job.name) ? job.name : job.name + '.pdf';
      if (await d.savePdf(name, f('bgr').checked)) close();
      else say('Anulowano zapis PDF.');
    } finally { if (bg.isConnected) done = setup(job, false); }
  }, 'Nie udało się zapisać pliku PDF.'));
  form.addEventListener('submit', async (e) => {
    e.preventDefault();
    if (busy||refreshing) return;
    const device = f('device').value;
    if (refreshing||!validPrinter()) { say('Brak dostępnej drukarki. Odśwież listę albo zapisz jako PDF.'); return; }
    const copies=Number(f('copies').value);
    if(!Number.isInteger(copies)||copies<1||copies>99){say('Liczba kopii musi być liczbą całkowitą od 1 do 99.');f('copies').focus();return;}
    let ranges = f('what').value === 'range' ? parseRanges(f('range').value, confirmedPages) : undefined;
    if (ranges === null) { say(`Błędny zakres stron${confirmedPages ? ` (dokument ma ${confirmedPages})` : ''}. Wpisz np. 1-3, 5.`); f('range').setAttribute('aria-invalid','true');f('range').focus();return; }
    const parity=f('parity').value;
    if(parity==='odd'||parity==='even'){
      if(!confirmedPages){say('Aby drukować strony parzyste lub nieparzyste, wymagany jest poprawny podgląd liczby stron.');return;}
      ranges=filterPageRanges(ranges,confirmedPages,parity);
      if(!ranges){say('Brak stron o wybranej parzystości lub zbyt duży zakres.');return;}
    }
    const duplex=f('duplex').value, color=f('color').value, pps=Number(f('pps').value);
    if(!['simplex','longEdge','shortEdge'].includes(duplex)||!['color','bw'].includes(color)||![1,2,4,6,9].includes(pps)){say('Nieprawidłowe ustawienia drukowania.');return;}
    try { localStorage.setItem(KEY, JSON.stringify({ device, duplex, color, pps, collate:f('collate').checked,bgr:f('bgr').checked })); } catch { /* nic */ }
    await run(async () => {
      say('Wysyłam do drukarki…');
      const r = await d.print({
        deviceName: device, copies, collate: f('collate').checked,
        color: f('color').value === 'color', duplexMode: f('duplex').value as PrintOptions['duplexMode'], pagesPerSheet: Number(f('pps').value),
        printBackground: f('bgr').checked, pageRanges: ranges, landscape: job.landscape,
        pageSize: { width: Math.round(job.paper.width * 1000), height: Math.round(job.paper.height * 1000) },
      });
      if (r.ok) close(); else { say(`Nie udało się wydrukować${r.reason ? `: ${r.reason}` : '.'}`); }
    }, 'Nie udało się wysłać wydruku.');
  });
  syncPrinterControls();syncRange();
  (f('device').disabled?btn('refresh')!:f('device')).focus();
  await preview();
}

