// Otwieranie plików przekazanych przez system: Electron (argument wiersza poleceń / "Otwórz za pomocą") i Android (intent VIEW).
export type Target = 'dokumenty' | 'tabele' | 'prezentacje';
const MAP: Record<string, Target> = {
  docx: 'dokumenty', docm: 'dokumenty', dotx: 'dokumenty', dotm: 'dokumenty', odt: 'dokumenty', txt: 'dokumenty', html: 'dokumenty', htm: 'dokumenty', md: 'dokumenty',
  xlsx: 'tabele', xlsm: 'tabele', xltx: 'tabele', xltm: 'tabele', ods: 'tabele', csv: 'tabele', tsv: 'tabele',
  pptx: 'prezentacje', pptm: 'prezentacje', potx: 'prezentacje', ppsx: 'prezentacje', ppsm: 'prezentacje', odp: 'prezentacje',
};
export const targetForExt = (ext: string): Target | null => MAP[ext.toLowerCase()] ?? null;

/** Rozpoznaje typ po zawartości, gdy system nie podał nazwy pliku (np. content:// na Androidzie). */
export async function sniffExt(data: ArrayBuffer): Promise<string | null> {
  try {
    const JSZip = (await import('jszip')).default;
    const z = await JSZip.loadAsync(data);
    if (z.file('word/document.xml')) return 'docx';
    if (z.file('xl/workbook.xml')) return 'xlsx';
    if (z.file('ppt/presentation.xml')) return 'pptx';
    const m = await z.file('mimetype')?.async('string');
    if (m?.includes('text')) return 'odt';
    if (m?.includes('spreadsheet')) return 'ods';
    if (m?.includes('presentation')) return 'odp';
  } catch { /* nie jest archiwum */ }
  return null;
}

type Cap = { isNativePlatform?: () => boolean };
declare const __WERSJA__: string;
/** Android: wersja dla wspólnego pytania „Aktualizuj / Pomiń” (paker-ads.js); na komputerze podaje ją Electron, a strona aktualizuje się sama. */
export function tellVersion() {
  const w = window as unknown as { Capacitor?: Cap; PakerVersion?: string };
  if (w.Capacitor?.isNativePlatform?.()) w.PakerVersion = __WERSJA__;
}
export async function initNativeOpen(open: (file: File, target: Target) => void) {
  const accept = async (name: string, data: ArrayBuffer) => {
    let ext = name.includes('.') ? name.split('.').pop()!.toLowerCase() : '';
    if (!targetForExt(ext)) ext = (await sniffExt(data)) ?? '';
    const t = targetForExt(ext);
    if (!t) return;
    const fname = name.includes('.') && targetForExt(ext) ? name : `dokument.${ext}`;
    open(new File([data], fname), t);
  };
  const w = window as unknown as { paker?: { initialFile(): Promise<{ name: string; data: Uint8Array } | null>; onOpen(cb: (f: { name: string; data: Uint8Array }) => void): void }; Capacitor?: Cap };
  if (w.paker) {
    const toBuf = (u: Uint8Array) => u.buffer.slice(u.byteOffset, u.byteOffset + u.byteLength) as ArrayBuffer;
    const f = await w.paker.initialFile();
    if (f) await accept(f.name, toBuf(f.data));
    w.paker.onOpen((x) => { void accept(x.name, toBuf(x.data)); });
  }
  if (w.Capacitor?.isNativePlatform?.()) {
    const [{ App }, { Filesystem }] = await Promise.all([import('@capacitor/app'), import('@capacitor/filesystem')]);
    const handle = async (url: string) => {
      try {
        const r = await Filesystem.readFile({ path: url });
        const bin = atob(typeof r.data === 'string' ? r.data : await r.data.text().then((t) => btoa(t)));
        const buf = new Uint8Array(bin.length);
        for (let i = 0; i < bin.length; i++) buf[i] = bin.charCodeAt(i);
        const name = decodeURIComponent(url.split('?')[0].split('/').pop() ?? '');
        await accept(name, buf.buffer);
      } catch (e) { console.error('Nie udało się otworzyć pliku z systemu', e); }
    };
    const launch = await App.getLaunchUrl();
    if (launch?.url) await handle(launch.url);
    void App.addListener('appUrlOpen', (e) => { void handle(e.url); });
  }
}
