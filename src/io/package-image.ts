import type JSZip from 'jszip';
import { bytesToDataUri, mimeFromName } from './util';

/** Resolve an image within the document archive without following external links. */
export async function packageImage(zip: JSZip, target: string, base = ''): Promise<string | null> {
  if (/^(?:[a-z][a-z0-9+.-]*:|\/\/)/i.test(target)) return null;
  const path = target.split(/[?#]/, 1)[0];
  const parts: string[] = [];
  for (const part of (path.startsWith('/') ? path : base + path).split('/')) {
    if (!part || part === '.') continue;
    if (part === '..') {
      if (!parts.length) return null;
      parts.pop();
    } else parts.push(part);
  }
  const raw = parts.join('/');
  let decoded = raw;
  try {
    const names = parts.map(decodeURIComponent);
    if (names.every(n => !/[\\/]/.test(n) && n !== '.' && n !== '..')) decoded = names.join('/');
  } catch { /* literal percent sign in a package entry */ }
  for (const name of new Set([raw, decoded])) {
    const file = zip.file(name);
    const mime = mimeFromName(name);
    if (file && typeof mime === 'string') {
      const bytes = await file.async('uint8array');
      if (bytes.length) return bytesToDataUri(bytes, mime);
    }
  }
  return null;
}
