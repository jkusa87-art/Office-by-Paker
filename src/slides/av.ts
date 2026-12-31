// Film i dźwięk na slajdzie: rodzaje plików, odtwarzacz i klatka podglądu.
import { bytesToDataUri } from '../io/util';
import type { Deck, El } from './model';

const TYPES: [string, string, 'video' | 'audio'][] = [
  ['mp4', 'video/mp4', 'video'], ['m4v', 'video/mp4', 'video'], ['webm', 'video/webm', 'video'], ['mov', 'video/quicktime', 'video'], ['avi', 'video/x-msvideo', 'video'],
  ['wmv', 'video/x-ms-wmv', 'video'], ['mpg', 'video/mpeg', 'video'], ['mpeg', 'video/mpeg', 'video'], ['mkv', 'video/x-matroska', 'video'], ['ogv', 'video/ogg', 'video'],
  ['mp3', 'audio/mpeg', 'audio'], ['m4a', 'audio/mp4', 'audio'], ['wav', 'audio/wav', 'audio'], ['ogg', 'audio/ogg', 'audio'], ['oga', 'audio/ogg', 'audio'], ['aac', 'audio/aac', 'audio'],
  ['wma', 'audio/x-ms-wma', 'audio'], ['flac', 'audio/flac', 'audio'], ['opus', 'audio/ogg', 'audio'],
];
export const MAX_AV = 80 * 1024 * 1024;
export const AV_ACCEPT = 'video/*,audio/*,' + TYPES.map((t) => '.' + t[0]).join(',');
export const avType = (name: string, mime = ''): { ext: string; mime: string; kind: 'video' | 'audio' } | null => {
  const ext = name.split('.').pop()?.toLowerCase() ?? '', m = mime.split(';')[0].toLowerCase();
  const hit = TYPES.find((t) => t[0] === ext) ?? TYPES.find((t) => t[1] === m) ?? (m === 'audio/x-wav' || m === 'audio/wave' ? TYPES.find((t) => t[0] === 'wav') : m === 'audio/mp3' ? TYPES.find((t) => t[0] === 'mp3') : undefined);
  return hit ? { ext: hit[0], mime: hit[1], kind: hit[2] } : null;
};
export const avUri = (bytes: Uint8Array, mime: string) => bytesToDataUri(bytes, mime);
export const safeAvUrl = (v: unknown): string | undefined => { try { const u = new URL(String(v)); return /^https?:$/.test(u.protocol) && !u.username ? u.href : undefined; } catch { return undefined; } };
/** Jednopikselowy przezroczysty PNG – PowerPoint wymaga obrazu podglądu. */
export const NO_POSTER = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';

const blobs = new WeakMap<Deck['media'], Map<string, string>>();
/** Adres pliku dla odtwarzacza. Duże pliki data: ładują się wolno, więc raz zamieniamy je na blob:. */
export function avSource(deck: Deck, el: El): string {
  const av = el.av; if (!av) return '';
  const uri = av.media ? deck.media[av.media] : undefined; if (!uri) return av.url ?? '';
  if (typeof URL.createObjectURL !== 'function') return uri;
  let m = blobs.get(deck.media); if (!m) blobs.set(deck.media, m = new Map());
  let url = m.get(av.media!);
  if (!url) {
    const [head, body] = uri.split(',', 2), raw = atob(body), bytes = new Uint8Array(raw.length);
    for (let i = 0; i < raw.length; i++) bytes[i] = raw.charCodeAt(i);
    m.set(av.media!, url = URL.createObjectURL(new Blob([bytes], { type: /^data:([^;,]+)/.exec(head)?.[1] ?? '' })));
  }
  return url;
}
/** Tabliczka z ikoną dla dźwięku i filmów, których klatki nie da się odczytać. */
export function plate(kind: 'video' | 'audio', w: number, h: number): string {
  const c = document.createElement('canvas'); c.width = w; c.height = h;
  const g = c.getContext('2d'); if (!g) return NO_POSTER;
  g.fillStyle = kind === 'video' ? '#1a202c' : '#2b6cb0'; g.fillRect(0, 0, w, h);
  g.fillStyle = '#ffffff'; g.beginPath();
  const s = Math.min(w, h) * 0.2, x = w / 2, y = h / 2;
  if (kind === 'video') { g.moveTo(x - s * 0.7, y - s); g.lineTo(x + s, y); g.lineTo(x - s * 0.7, y + s); g.closePath(); g.fill(); }
  else { g.moveTo(x - s, y - s * 0.4); g.lineTo(x - s * 0.4, y - s * 0.4); g.lineTo(x + s * 0.2, y - s); g.lineTo(x + s * 0.2, y + s); g.lineTo(x - s * 0.4, y + s * 0.4); g.lineTo(x - s, y + s * 0.4); g.closePath(); g.fill(); g.strokeStyle = '#ffffff'; g.lineWidth = Math.max(2, s * 0.15); for (const r of [0.5, 0.9]) { g.beginPath(); g.arc(x + s * 0.2, y, s * r, -0.9, 0.9); g.stroke(); } }
  const png = c.toDataURL('image/png'); return png.startsWith('data:image/png') ? png : NO_POSTER;
}
/** Wczytuje film i robi klatkę podglądu; zwraca też naturalny rozmiar. */
export function videoPoster(file: Blob): Promise<{ w: number; h: number; png: string }> {
  return new Promise((resolve) => {
    const url = URL.createObjectURL(file), v = document.createElement('video'); let done = false;
    const end = (frame: boolean) => {
      if (done) return; done = true; clearTimeout(timer);
      const w = v.videoWidth || 640, h = v.videoHeight || 360; let png = '';
      if (frame) try { const k = Math.min(1, 1280 / w), c = document.createElement('canvas'); c.width = Math.round(w * k); c.height = Math.round(h * k); c.getContext('2d')!.drawImage(v, 0, 0, c.width, c.height); png = c.toDataURL('image/jpeg', 0.85); } catch { /* tabliczka niżej */ }
      v.removeAttribute('src'); v.load(); URL.revokeObjectURL(url);
      resolve({ w, h, png: png.startsWith('data:image/jpeg') ? png : plate('video', 640, Math.round(640 * h / w)) });
    };
    const timer = setTimeout(() => end(false), 8000);
    v.muted = true; v.preload = 'auto'; v.playsInline = true;
    v.onloadeddata = () => { try { v.currentTime = Math.min(1, (v.duration || 0) / 4); } catch { end(true); } };
    v.onseeked = () => end(true); v.onerror = () => end(false); v.src = url;
  });
}
