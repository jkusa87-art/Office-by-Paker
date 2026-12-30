// Otwieranie plików przekazanych przez system: Electron (argument wiersza poleceń / "Otwórz za pomocą") i Android (intent VIEW).
export type Target = 'dokumenty' | 'tabele' | 'prezentacje';
const MAP: Record<string, Target> = {
  docx: 'dokumenty', docm: 'dokumenty', dotx: 'dokumenty', dotm: 'dokumenty', odt: 'dokumenty', txt: 'dokumenty', html: 'dokumenty', htm: 'dokumenty', md: 'dokumenty',
  xlsx: 'tabele', xlsm: 'tabele', xltx: 'tabele', xltm: 'tabele', ods: 'tabele', csv: 'tabele', tsv: 'tabele',
  pptx: 'prezentacje', pptm: 'prezentacje', potx: 'prezentacje', ppsx: 'prezentacje', ppsm: 'prezentacje', odp: 'prezentacje',
};
export const targetForExt = (ext: string): Target | null => {
  const key=ext.toLowerCase();
  return Object.prototype.hasOwnProperty.call(MAP,key) ? MAP[key] : null;
};

// ODF's mimetype is a short ASCII token. Consume only a bounded stream,
// rather than accumulating arbitrary decompressed metadata. JSZip 3.10.x
// exposes this stream helper at runtime but omits it from JSZipObject typings.
interface MimeStream {
  on(event:'data',handler:(chunk:Uint8Array)=>void):MimeStream;
  on(event:'end',handler:()=>void):MimeStream;
  on(event:'error',handler:()=>void):MimeStream;
  pause():MimeStream;
  resume():MimeStream;
}
function smallMime(entry:unknown):Promise<string|null>{
  const source=entry as {internalStream?:(kind:'uint8array')=>MimeStream}|null;
  if(!source?.internalStream)return Promise.resolve(null);
  return new Promise(resolve=>{
    let stream:MimeStream;try{stream=source.internalStream!('uint8array');}catch{resolve(null);return;}
    const bytes=new Uint8Array(256);let used=0,finished=false;
    const finish=(v:string|null)=>{if(finished)return;finished=true;resolve(v);};
    stream.on('data',chunk=>{
      if(finished)return;
      if(used+chunk.length>bytes.length){stream.pause();finish(null);return;}
      bytes.set(chunk,used);used+=chunk.length;
    }).on('end',()=>finish(new TextDecoder().decode(bytes.subarray(0,used)))).on('error',()=>finish(null)).resume();
  });
}

/** Rozpoznaje typ po zawartości, gdy system nie podał nazwy pliku (np. content:// na Androidzie). */
export async function sniffExt(data: ArrayBuffer): Promise<string | null> {
  try {
    const JSZip = (await import('jszip')).default;
    const z = await JSZip.loadAsync(data);
    if (z.file('word/document.xml')) return 'docx';
    if (z.file('xl/workbook.xml')) return 'xlsx';
    if (z.file('ppt/presentation.xml')) return 'pptx';
    const m = await smallMime(z.file('mimetype'));
    const kind = /^application\/vnd\.oasis\.opendocument\.(text|spreadsheet|presentation)(?:-template)?$/.exec(m?.trim() ?? '')?.[1];
    if (kind === 'text') return 'odt';
    if (kind === 'spreadsheet') return 'ods';
    if (kind === 'presentation') return 'odp';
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
/** Use the sniffed extension when the source provided no usable suffix.
 * Editors dispatch by the resulting File.name, not just by Target. */
export async function resolveNativeFile(name:string,data:ArrayBuffer):Promise<{file:File;target:Target}|null> {
  // Content-provider display paths may contain encoded directory segments.
  // Keep only the actual leaf and never carry control characters into a save name.
  name=(name.split(/[\\/]/).pop()??'').replace(/[\x00-\x1f\x7f]/g,'_').trim();
  const dot=name.lastIndexOf('.');
  const givenExt=dot>0?name.slice(dot+1).toLowerCase():'';
  const originalTarget=targetForExt(givenExt);
  const zipped=data.byteLength>=4 && new DataView(data).getUint32(0)===0x504b0304;
  const detected=(!originalTarget || zipped) ? await sniffExt(data) : null;
  // Preserve known macro/template suffixes only when they belong to the
  // detected package family. A file mislabeled XLSX may actually be DOCX/ODT.
  const family= /^(docx|docm|dotx|dotm)$/.test(givenExt) ? 'docx'
    : /^(xlsx|xlsm|xltx|xltm)$/.test(givenExt) ? 'xlsx'
    : /^(pptx|pptm|potx|ppsx|ppsm)$/.test(givenExt) ? 'pptx' : givenExt;
  const keep=!!originalTarget && (!detected || detected===family);
  const ext=keep ? givenExt : detected??'';
  const target=targetForExt(ext);
  if(!target)return null;
  const stem=(dot>0?name.slice(0,dot):name).trim() || 'dokument';
  const fname=keep?name:`${stem}.${ext}`;
  const mime:Record<string,string>={
    docx:'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    docm:'application/vnd.ms-word.document.macroEnabled.12',dotx:'application/vnd.openxmlformats-officedocument.wordprocessingml.template',dotm:'application/vnd.ms-word.template.macroEnabled.12',
    xlsx:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',xlsm:'application/vnd.ms-excel.sheet.macroEnabled.12',xltx:'application/vnd.openxmlformats-officedocument.spreadsheetml.template',xltm:'application/vnd.ms-excel.template.macroEnabled.12',
    pptx:'application/vnd.openxmlformats-officedocument.presentationml.presentation',pptm:'application/vnd.ms-powerpoint.presentation.macroEnabled.12',potx:'application/vnd.openxmlformats-officedocument.presentationml.template',ppsx:'application/vnd.openxmlformats-officedocument.presentationml.slideshow',ppsm:'application/vnd.ms-powerpoint.slideshow.macroEnabled.12',
    odt:'application/vnd.oasis.opendocument.text',ods:'application/vnd.oasis.opendocument.spreadsheet',odp:'application/vnd.oasis.opendocument.presentation',txt:'text/plain',html:'text/html',htm:'text/html',md:'text/markdown',csv:'text/csv',tsv:'text/tab-separated-values'
  };
  return {file:new File([data],fname,{type:mime[ext]??'application/octet-stream'}),target};
}

export async function nativeDataBuffer(data:string|Blob):Promise<ArrayBuffer> {
  // Native Filesystem can return a Blob on some platforms. Decoding it as
  // UTF-8 would destroy binary document bytes (ZIP archives in particular).
  if(typeof data!=='string') return data.arrayBuffer();
  const bin=atob(data),buf=new Uint8Array(bin.length);
  for(let i=0;i<bin.length;i++)buf[i]=bin.charCodeAt(i);
  return buf.buffer;
}

export async function initNativeOpen(open: (file: File, target: Target) => void | Promise<void>) {
  const accept = async (name: string, data: ArrayBuffer) => {
    const resolved=await resolveNativeFile(name,data);
    if(resolved)await open(resolved.file,resolved.target);
  };
  const w = window as unknown as { paker?: { initialFile(): Promise<{ name: string; data: Uint8Array } | null>; onOpen(cb: (f: { name: string; data: Uint8Array }) => void): void }; Capacitor?: Cap };
  if (w.paker) {
    const toBuf = (u: Uint8Array) => u.buffer.slice(u.byteOffset, u.byteOffset + u.byteLength) as ArrayBuffer;
    // Register the listener before waiting for initialization; otherwise a
    // second OS open can disappear. Serialize with the navigation guard.
    const initial = Promise.resolve().then(()=>w.paker!.initialFile());
    let pending = initial.then(f=>f ? accept(f.name,toBuf(f.data)) : undefined).catch(e=>{console.error('Nie udało się otworzyć pliku z systemu',e);});
    w.paker.onOpen(x=>{pending=pending.then(()=>accept(x.name,toBuf(x.data))).catch(e=>{console.error('Nie udało się otworzyć pliku z systemu',e);});});
    await pending;
  }
  if (w.Capacitor?.isNativePlatform?.()) {
    const [{ App }, { Filesystem }] = await Promise.all([import('@capacitor/app'), import('@capacitor/filesystem')]);
    const handle = async (url: string) => {
      try {
        // Only OS-provided local document URIs; do not make a filesystem call
        // for web links or unrelated app navigation intents.
        if(typeof url!=='string'||! /^(?:content|file):\/\//i.test(url))return;
        const r = await Filesystem.readFile({ path: url });
        const buf=await nativeDataBuffer(r.data);
        const segment=url.split('?')[0].split('/').pop() ?? '';
        let name=segment;
        try { name=decodeURIComponent(segment); } catch { /* malformed URI: sniff content instead */ }
        await accept(name,buf);
      } catch (e) { console.error('Nie udało się otworzyć pliku z systemu', e); }
    };
    const initial=App.getLaunchUrl().then(launch=>launch?.url ? handle(launch.url) : undefined).catch(e=>{console.error('Nie udało się odczytać adresu startowego',e);});
    let pending=initial;
    await App.addListener('appUrlOpen',e=>{pending=pending.then(()=>handle(e.url));});
    await pending;
  }
}
